import json
import os
import re
from collections import defaultdict
from datetime import datetime
from io import BytesIO

import requests
from flask import Flask, Response, flash, redirect, render_template, request, send_file, url_for
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook
from sqlalchemy import or_, text
from werkzeug.utils import secure_filename

from parser_creditos import build_source_key, clean_cell, process_workbook

app = Flask(__name__, static_folder="static", static_url_path="/static")
app.secret_key = os.environ.get("SECRET_KEY", "troque-esta-chave")
app.config["MAX_CONTENT_LENGTH"] = 80 * 1024 * 1024


db_url = os.environ.get("DATABASE_URL", "sqlite:///creditos.db")
if db_url.startswith("postgres://"):
    db_url = db_url.replace("postgres://", "postgresql://", 1)

app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False

db = SQLAlchemy(app)
ALLOWED_EXTENSIONS = {".xlsx", ".xlsm"}
ALLOWED_ATTACHMENT_EXTENSIONS = {".pdf", ".jpg", ".jpeg", ".png"}


class BaseMetadata(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    original_filename = db.Column(db.String(255), nullable=False)
    updated_at = db.Column(db.String(30), nullable=False)
    months_count = db.Column(db.Integer, nullable=False, default=0)
    total_creditos = db.Column(db.Integer, nullable=False, default=0)
    import_report = db.Column(db.Text, nullable=True)


class Credito(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    source_key = db.Column(db.String(64), nullable=True, unique=True, index=True)
    mes_index = db.Column(db.Integer, nullable=False)
    mes_nome = db.Column(db.String(120), nullable=False, index=True)
    ano = db.Column(db.Integer, nullable=True, index=True)
    mes_num = db.Column(db.Integer, nullable=True)
    recibo = db.Column(db.String(120), nullable=True, index=True)
    empresa = db.Column(db.String(255), nullable=True, index=True)
    documento = db.Column(db.String(80), nullable=True)
    pix_id = db.Column(db.String(255), nullable=True, index=True)
    pagamento_info = db.Column(db.Text, nullable=True)
    # Quantidade original encontrada na planilha. Ajustes e usos ficam em MovimentacaoCredito.
    credito_count = db.Column(db.Integer, nullable=False, default=1)
    ativo = db.Column(db.Boolean, nullable=False, default=True, index=True)


class Comprovante(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    credito_id = db.Column(db.Integer, db.ForeignKey("credito.id"), nullable=True, index=True)
    # Mantidos para compatibilidade com bancos criados pela versão anterior.
    recibo = db.Column(db.String(120), nullable=False, index=True)
    pix_id = db.Column(db.String(255), nullable=False, index=True)
    slot = db.Column(db.Integer, nullable=False)
    original_filename = db.Column(db.String(255), nullable=False)
    cloudinary_url = db.Column(db.Text, nullable=False)
    cloudinary_public_id = db.Column(db.String(255), nullable=False)
    resource_type = db.Column(db.String(50), nullable=False, default="auto")
    created_at = db.Column(db.String(30), nullable=True)


class MovimentacaoCredito(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    credito_id = db.Column(db.Integer, db.ForeignKey("credito.id"), nullable=False, index=True)
    tipo = db.Column(db.String(20), nullable=False, index=True)  # uso, adicao, retirada
    quantidade = db.Column(db.Integer, nullable=False, default=1)
    pessoa = db.Column(db.String(255), nullable=True, index=True)
    aso = db.Column(db.String(255), nullable=True, index=True)
    observacao = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.String(30), nullable=False)

    credito = db.relationship("Credito", backref=db.backref("movimentacoes_rel", lazy=True))


def _run_migration(sql):
    try:
        db.session.execute(text(sql))
        db.session.commit()
    except Exception:
        db.session.rollback()


def _initialize_database():
    db.create_all()

    # Migrações simples para permitir que um banco já criado pela versão anterior continue funcionando.
    migrations = [
        "ALTER TABLE base_metadata ADD COLUMN import_report TEXT",
        "ALTER TABLE credito ADD COLUMN source_key VARCHAR(64)",
        "ALTER TABLE credito ADD COLUMN ano INTEGER",
        "ALTER TABLE credito ADD COLUMN mes_num INTEGER",
        "ALTER TABLE credito ADD COLUMN ativo BOOLEAN DEFAULT TRUE",
        "ALTER TABLE comprovante ADD COLUMN credito_id INTEGER",
        "ALTER TABLE comprovante ADD COLUMN created_at VARCHAR(30)",
    ]
    for sql in migrations:
        _run_migration(sql)

    _run_migration("CREATE INDEX IF NOT EXISTS idx_credito_source_key ON credito (source_key)")
    _run_migration("CREATE INDEX IF NOT EXISTS idx_credito_ativo ON credito (ativo)")
    _run_migration("CREATE INDEX IF NOT EXISTS idx_comprovante_credito ON comprovante (credito_id)")
    _run_migration("CREATE INDEX IF NOT EXISTS idx_movimentacao_credito ON movimentacao_credito (credito_id)")

    # Backfill de identificadores estáveis para registros legados.
    changed = False
    for credito in Credito.query.all():
        if credito.ativo is None:
            credito.ativo = True
            changed = True
        if not credito.source_key:
            credito.source_key = build_source_key(
                credito.mes_nome, credito.recibo, credito.pix_id, credito.empresa
            )
            changed = True
    if changed:
        try:
            db.session.commit()
        except Exception:
            db.session.rollback()

    _backfill_comprovante_credit_ids()


def _backfill_comprovante_credit_ids():
    changed = False
    for comp in Comprovante.query.filter(Comprovante.credito_id.is_(None)).all():
        q = Credito.query.filter_by(recibo=comp.recibo, pix_id=comp.pix_id)
        credito = q.filter(Credito.ativo.is_(True)).order_by(Credito.id.desc()).first() or q.order_by(Credito.id.desc()).first()
        if credito:
            comp.credito_id = credito.id
            changed = True
    if changed:
        try:
            db.session.commit()
        except Exception:
            db.session.rollback()


with app.app_context():
    _initialize_database()


try:
    import cloudinary
    import cloudinary.uploader

    cloudinary.config(
        cloud_name=os.environ.get("CLOUDINARY_CLOUD_NAME"),
        api_key=os.environ.get("CLOUDINARY_API_KEY"),
        api_secret=os.environ.get("CLOUDINARY_API_SECRET"),
        secure=True,
    )
except Exception:
    cloudinary = None


@app.after_request
def add_no_cache_headers(response):
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    return response


@app.route("/favicon.ico")
def favicon():
    return Response(status=204)


def cloudinary_ready():
    return all(
        [
            os.environ.get("CLOUDINARY_CLOUD_NAME"),
            os.environ.get("CLOUDINARY_API_KEY"),
            os.environ.get("CLOUDINARY_API_SECRET"),
            cloudinary is not None,
        ]
    )


def allowed_file(filename):
    return os.path.splitext(filename.lower())[1] in ALLOWED_EXTENSIONS


def attachment_allowed(filename):
    return os.path.splitext(filename.lower())[1] in ALLOWED_ATTACHMENT_EXTENSIONS


def credito_key(recibo, pix_id):
    return clean_cell(recibo), clean_cell(pix_id)


def movement_delta(mov):
    if mov.tipo == "adicao":
        return mov.quantidade
    if mov.tipo in ("uso", "retirada"):
        return -mov.quantidade
    return 0


def saldo_credito(credito):
    total = int(credito.credito_count or 0)
    for mov in MovimentacaoCredito.query.filter_by(credito_id=credito.id).all():
        total += movement_delta(mov)
    return total


def parse_import_report(meta):
    if not meta or not meta.import_report:
        return {}
    try:
        return json.loads(meta.import_report)
    except Exception:
        return {}


def replace_database_with_planilha(filepath, original_filename):
    months, total_creditos, report = process_workbook(filepath)
    if not months:
        raise ValueError("Nenhuma aba mensal válida foi encontrada. Use nomes como JANEIRO.2026.")

    # Registros que sumirem da planilha ficam inativos, não apagados. Assim histórico e anexos são preservados.
    Credito.query.update({Credito.ativo: False}, synchronize_session=False)

    existing_by_key = {}
    for credito in Credito.query.filter(Credito.source_key.isnot(None)).order_by(Credito.id.asc()).all():
        existing_by_key.setdefault(credito.source_key, credito)

    imported_records = 0
    updated_records = 0
    created_records = 0

    for month in months:
        for item in month["creditos"]:
            key = item["source_key"]
            credito = existing_by_key.get(key)
            if credito is None:
                credito = Credito(source_key=key)
                db.session.add(credito)
                existing_by_key[key] = credito
                created_records += 1
            else:
                updated_records += 1

            credito.mes_index = month["mes_index"]
            credito.mes_nome = month["mes_nome"]
            credito.ano = month["ano"]
            credito.mes_num = month["mes_num"]
            credito.recibo = item["recibo"]
            credito.empresa = item["empresa"]
            credito.documento = item["documento"]
            credito.pix_id = item["pix_id"]
            credito.pagamento_info = item["pagamento_info"]
            credito.credito_count = item["credito_count"]
            credito.ativo = True
            imported_records += 1

    report["created_records"] = created_records
    report["updated_records"] = updated_records
    report["grouped_records"] = imported_records

    db.session.query(BaseMetadata).delete()
    db.session.add(
        BaseMetadata(
            original_filename=original_filename,
            updated_at=datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            months_count=len(months),
            total_creditos=total_creditos,
            import_report=json.dumps(report, ensure_ascii=False),
        )
    )
    db.session.commit()
    _backfill_comprovante_credit_ids()
    return report


def _movement_maps(credit_ids):
    deltas = defaultdict(int)
    usados = defaultdict(int)
    adicoes = defaultdict(int)
    retiradas = defaultdict(int)
    history = defaultdict(list)
    if not credit_ids:
        return deltas, usados, adicoes, retiradas, history

    movimentos = (
        MovimentacaoCredito.query.filter(MovimentacaoCredito.credito_id.in_(credit_ids))
        .order_by(MovimentacaoCredito.id.desc())
        .all()
    )
    for mov in movimentos:
        deltas[mov.credito_id] += movement_delta(mov)
        if mov.tipo == "uso":
            usados[mov.credito_id] += mov.quantidade
        elif mov.tipo == "adicao":
            adicoes[mov.credito_id] += mov.quantidade
        elif mov.tipo == "retirada":
            retiradas[mov.credito_id] += mov.quantidade
        history[mov.credito_id].append(mov)
    return deltas, usados, adicoes, retiradas, history


def _attach_credit_runtime_data(credits):
    ids = [c.id for c in credits]
    deltas, usados, adicoes, retiradas, history = _movement_maps(ids)

    comp_by_credit = defaultdict(dict)
    legacy_comp = defaultdict(dict)
    for comp in Comprovante.query.all():
        if comp.credito_id:
            comp_by_credit[comp.credito_id][comp.slot] = comp
        else:
            legacy_comp[credito_key(comp.recibo, comp.pix_id)][comp.slot] = comp

    for credito in credits:
        credito.saldo = int(credito.credito_count or 0) + deltas[credito.id]
        credito.usados = usados[credito.id]
        credito.adicoes = adicoes[credito.id]
        credito.retiradas = retiradas[credito.id]
        credito.movimentacoes = history[credito.id]
        credito.comprovantes = comp_by_credit.get(credito.id) or legacy_comp.get(
            credito_key(credito.recibo, credito.pix_id), {}
        )
        credito.comprovante_count = len(credito.comprovantes)
        credito.status_comprovante = "completo" if credito.comprovante_count else "sem"
        credito.status_label = "Com comprovante" if credito.comprovante_count else "Sem comprovante"
        if credito.saldo <= 0:
            credito.status_saldo = "esgotado"
        elif credito.saldo < int(credito.credito_count or 0):
            credito.status_saldo = "parcial"
        else:
            credito.status_saldo = "disponivel"
    return credits


def get_dashboard_data(busca="", mes_nome="", empresa_filtro="", status_filtro="todos", saldo_filtro="todos"):
    meta = BaseMetadata.query.order_by(BaseMetadata.id.desc()).first()
    all_active = Credito.query.filter(Credito.ativo.is_(True)).order_by(Credito.mes_index.asc(), Credito.id.asc()).all()
    _attach_credit_runtime_data(all_active)

    months_map = {}
    for credito in all_active:
        month = months_map.setdefault(
            credito.mes_index,
            {
                "mes_index": credito.mes_index,
                "mes_nome": credito.mes_nome,
                "ano": credito.ano,
                "mes_num": credito.mes_num,
                "credito_receipts_count": 0,
                "credito_total_count": 0,
                "saldo_total": 0,
                "usados_total": 0,
                "creditos": [],
            },
        )
        month["credito_receipts_count"] += 1
        month["credito_total_count"] += int(credito.credito_count or 0)
        month["saldo_total"] += credito.saldo
        month["usados_total"] += credito.usados

    months_summary = [months_map[idx] for idx in sorted(months_map)]

    q = Credito.query.filter(Credito.ativo.is_(True))
    mes_nome = (mes_nome or "").strip()
    if mes_nome:
        q = q.filter(Credito.mes_nome == mes_nome)

    empresa_filtro = (empresa_filtro or "").strip()
    if empresa_filtro:
        q = q.filter(Credito.empresa.ilike(f"%{empresa_filtro}%"))

    busca = (busca or "").strip()
    if busca:
        term = f"%{busca}%"
        movement_subquery = db.session.query(MovimentacaoCredito.credito_id).filter(
            or_(
                MovimentacaoCredito.pessoa.ilike(term),
                MovimentacaoCredito.aso.ilike(term),
                MovimentacaoCredito.observacao.ilike(term),
            )
        )
        q = q.filter(
            or_(
                Credito.mes_nome.ilike(term),
                Credito.recibo.ilike(term),
                Credito.empresa.ilike(term),
                Credito.documento.ilike(term),
                Credito.pix_id.ilike(term),
                Credito.pagamento_info.ilike(term),
                Credito.id.in_(movement_subquery),
            )
        )

    filtered = q.order_by(Credito.mes_index.asc(), Credito.empresa.asc(), Credito.recibo.asc()).all()
    _attach_credit_runtime_data(filtered)

    visible = []
    total_com_comprovante = 0
    total_sem_comprovante = 0
    for credito in filtered:
        if credito.comprovante_count:
            total_com_comprovante += 1
        else:
            total_sem_comprovante += 1

        if status_filtro == "completo" and not credito.comprovante_count:
            continue
        if status_filtro == "sem" and credito.comprovante_count:
            continue
        if saldo_filtro == "disponivel" and credito.saldo <= 0:
            continue
        if saldo_filtro == "esgotado" and credito.saldo > 0:
            continue
        visible.append(credito)

    filtered_months_map = {}
    summary_by_idx = {m["mes_index"]: m for m in months_summary}
    for credito in visible:
        if credito.mes_index not in filtered_months_map:
            base = summary_by_idx.get(credito.mes_index, {})
            filtered_months_map[credito.mes_index] = {
                "mes_index": credito.mes_index,
                "mes_nome": credito.mes_nome,
                "credito_receipts_count": base.get("credito_receipts_count", 0),
                "credito_total_count": base.get("credito_total_count", 0),
                "saldo_total": base.get("saldo_total", 0),
                "creditos": [],
            }
        filtered_months_map[credito.mes_index]["creditos"].append(credito)

    months_filtered = [filtered_months_map[idx] for idx in sorted(filtered_months_map)]
    resumo_base = sum(int(c.credito_count or 0) for c in visible)
    resumo_saldo = sum(c.saldo for c in visible)
    resumo_recibos = len(visible)

    empresas = [
        row[0]
        for row in db.session.query(Credito.empresa)
        .filter(Credito.ativo.is_(True), Credito.empresa.isnot(None), Credito.empresa != "")
        .distinct()
        .order_by(Credito.empresa.asc())
        .all()
    ]

    total_base = sum(int(c.credito_count or 0) for c in all_active)
    total_saldo = sum(c.saldo for c in all_active)
    total_usados = sum(c.usados for c in all_active)
    total_empresas = len(set(c.empresa for c in all_active if c.empresa))

    recent_movements = (
        MovimentacaoCredito.query.join(Credito, MovimentacaoCredito.credito_id == Credito.id)
        .filter(Credito.ativo.is_(True))
        .order_by(MovimentacaoCredito.id.desc())
        .limit(8)
        .all()
    )

    logs = []
    if meta:
        logs.append({"titulo": "Base ativa", "descricao": meta.original_filename, "data": meta.updated_at})
    if recent_movements:
        mov = recent_movements[0]
        labels = {"uso": "Uso de crédito", "adicao": "Crédito adicionado", "retirada": "Crédito retirado"}
        logs.append(
            {
                "titulo": "Última movimentação",
                "descricao": f"{labels.get(mov.tipo, mov.tipo)} • Recibo {mov.credito.recibo}",
                "data": mov.created_at,
            }
        )
    ultimo_comprovante = Comprovante.query.order_by(Comprovante.id.desc()).first()
    if ultimo_comprovante:
        logs.append(
            {
                "titulo": "Último comprovante",
                "descricao": f"Recibo {ultimo_comprovante.recibo} • Slot {ultimo_comprovante.slot}",
                "data": ultimo_comprovante.created_at or ultimo_comprovante.original_filename,
            }
        )

    return {
        "meta": meta,
        "import_report": parse_import_report(meta),
        "months_summary": months_summary,
        "months_filtered": months_filtered,
        "resumo_base": resumo_base,
        "resumo_saldo": resumo_saldo,
        "resumo_recibos": resumo_recibos,
        "busca": busca,
        "mes_nome": mes_nome,
        "empresa_filtro": empresa_filtro,
        "status_filtro": status_filtro,
        "saldo_filtro": saldo_filtro,
        "empresas": empresas,
        "logs": logs,
        "total_com_comprovante": total_com_comprovante,
        "total_sem_comprovante": total_sem_comprovante,
        "total_base": total_base,
        "total_saldo": total_saldo,
        "total_usados": total_usados,
        "total_empresas": total_empresas,
        "recent_movements": recent_movements,
    }


def _filter_args(source):
    return {
        "busca": source.get("busca", ""),
        "mes": source.get("mes", ""),
        "empresa": source.get("empresa", ""),
        "status": source.get("status", "todos"),
        "saldo": source.get("saldo", "todos"),
    }


def _redirect_filtered(source):
    return redirect(url_for("index", **_filter_args(source)))


@app.route("/")
def index():
    css_path = os.path.join(app.static_folder, "styles.css")
    with open(css_path, encoding="utf-8") as f:
        inline_css = f.read()

    data = get_dashboard_data(
        busca=request.args.get("busca", ""),
        mes_nome=request.args.get("mes", ""),
        empresa_filtro=request.args.get("empresa", ""),
        status_filtro=request.args.get("status", "todos"),
        saldo_filtro=request.args.get("saldo", "todos"),
    )
    data["inline_css"] = inline_css
    return render_template("index.html", **data)


@app.route("/upload-base", methods=["POST"])
def upload_base():
    file = request.files.get("base_file")
    if not file or not file.filename:
        flash("Selecione uma planilha .xlsx ou .xlsm.")
        return redirect(url_for("index"))
    if not allowed_file(file.filename):
        flash("Formato inválido. Envie apenas .xlsx ou .xlsm.")
        return redirect(url_for("index"))

    filename = secure_filename(file.filename) or "base.xlsx"
    temp_dir = os.environ.get("TMPDIR", "/tmp")
    os.makedirs(temp_dir, exist_ok=True)
    temp_path = os.path.join(temp_dir, filename)
    file.save(temp_path)
    try:
        if os.path.getsize(temp_path) > 70_000_000:
            flash("Planilha acima de 70 MB. Reduza o arquivo antes de importar.")
            return redirect(url_for("index"))
        report = replace_database_with_planilha(temp_path, file.filename)
        ignored = len(report.get("ignored_sheets", []))
        flash(
            f"Base atualizada: {len(report.get('accepted_sheets', []))} mês(es), "
            f"{report.get('credit_rows', 0)} crédito(s) e {ignored} aba(s) ignorada(s)."
        )
    except Exception as exc:
        db.session.rollback()
        flash(f"Não foi possível ler a planilha: {exc}")
    finally:
        try:
            os.remove(temp_path)
        except OSError:
            pass
    return redirect(url_for("index"))


@app.route("/credito/<int:credito_id>/movimentacao", methods=["POST"])
def movimentar_credito(credito_id):
    credito = Credito.query.get_or_404(credito_id)
    tipo = request.form.get("tipo", "").strip().lower()
    try:
        quantidade = int(request.form.get("quantidade", "1"))
    except ValueError:
        quantidade = 0

    if tipo not in {"uso", "adicao", "retirada"} or quantidade < 1 or quantidade > 1000:
        flash("Movimentação inválida.")
        return _redirect_filtered(request.form)

    pessoa = request.form.get("pessoa", "").strip()
    aso = request.form.get("aso", "").strip()
    observacao = request.form.get("observacao", "").strip()

    if tipo == "uso" and not pessoa:
        flash("Informe o nome da pessoa/funcionário que utilizou o crédito.")
        return _redirect_filtered(request.form)

    saldo_atual = saldo_credito(credito)
    if tipo in {"uso", "retirada"} and quantidade > saldo_atual:
        flash(f"Saldo insuficiente. Este crédito possui {saldo_atual} disponível(is).")
        return _redirect_filtered(request.form)

    mov = MovimentacaoCredito(
        credito_id=credito.id,
        tipo=tipo,
        quantidade=quantidade,
        pessoa=pessoa or None,
        aso=aso or None,
        observacao=observacao or None,
        created_at=datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
    )
    db.session.add(mov)
    db.session.commit()

    novo_saldo = saldo_atual + movement_delta(mov)
    if tipo == "uso":
        flash(f"Uso registrado para {pessoa}. Novo saldo: {novo_saldo} crédito(s).")
    elif tipo == "adicao":
        flash(f"{quantidade} crédito(s) adicionado(s). Novo saldo: {novo_saldo}.")
    else:
        flash(f"{quantidade} crédito(s) retirado(s). Novo saldo: {novo_saldo}.")
    return _redirect_filtered(request.form)


@app.route("/movimentacao/<int:mov_id>/apagar", methods=["POST"])
def apagar_movimentacao(mov_id):
    mov = MovimentacaoCredito.query.get_or_404(mov_id)
    credito = Credito.query.get(mov.credito_id)
    db.session.delete(mov)
    db.session.commit()
    flash(f"Movimentação desfeita. Saldo atual: {saldo_credito(credito) if credito else '-'}.")
    return _redirect_filtered(request.form)


@app.route("/credito/<int:credito_id>/comprovante/<int:slot>", methods=["POST"])
def upload_comprovante(credito_id, slot):
    credito = Credito.query.get_or_404(credito_id)
    file = request.files.get("arquivo")

    if slot not in (1, 2):
        flash("Slot inválido.")
        return _redirect_filtered(request.form)
    if not file or not file.filename:
        flash("Selecione um comprovante.")
        return _redirect_filtered(request.form)
    if not attachment_allowed(file.filename):
        flash("Envie PDF, JPG, JPEG ou PNG.")
        return _redirect_filtered(request.form)
    if not cloudinary_ready():
        flash("Cloudinary não configurado no Render.")
        return _redirect_filtered(request.form)

    existing = Comprovante.query.filter_by(credito_id=credito.id, slot=slot).first()
    if existing is None:
        existing = Comprovante.query.filter_by(
            credito_id=None, recibo=credito.recibo or "", pix_id=credito.pix_id or "", slot=slot
        ).first()

    old_public_id = existing.cloudinary_public_id if existing else None
    old_resource_type = existing.resource_type if existing else None

    try:
        ext = os.path.splitext(file.filename.lower())[1]
        is_pdf = ext == ".pdf"
        resource_type = "raw" if is_pdf else "image"
        safe_public_base = re.sub(r"[^A-Za-z0-9_\-]", "_", f"credito_{credito.id}__slot{slot}")
        public_id = f"{safe_public_base}.pdf" if is_pdf else safe_public_base

        # Só altera o banco depois que o novo upload terminar. Se falhar, o comprovante antigo continua registrado.
        result = cloudinary.uploader.upload(
            file,
            folder="creditos_comprovantes",
            resource_type=resource_type,
            public_id=public_id,
            overwrite=True,
            use_filename=False,
            unique_filename=False,
        )

        if existing is None:
            existing = Comprovante(slot=slot, recibo=credito.recibo or "", pix_id=credito.pix_id or "")
            db.session.add(existing)

        existing.credito_id = credito.id
        existing.recibo = credito.recibo or ""
        existing.pix_id = credito.pix_id or ""
        existing.original_filename = file.filename
        existing.cloudinary_url = result.get("secure_url") or result.get("url")
        existing.cloudinary_public_id = result["public_id"]
        existing.resource_type = result.get("resource_type", resource_type)
        existing.created_at = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        db.session.commit()

        if old_public_id and old_public_id != existing.cloudinary_public_id:
            try:
                cloudinary.uploader.destroy(old_public_id, resource_type=old_resource_type, invalidate=True)
            except Exception:
                pass
        flash("Comprovante enviado com sucesso.")
    except Exception as exc:
        db.session.rollback()
        flash(f"Falha ao enviar comprovante: {exc}")
    return _redirect_filtered(request.form)


@app.route("/credito/<int:credito_id>/comprovante/<int:slot>/apagar", methods=["POST"])
def delete_comprovante(credito_id, slot):
    credito = Credito.query.get_or_404(credito_id)
    comp = Comprovante.query.filter_by(credito_id=credito.id, slot=slot).first()
    if comp is None:
        comp = Comprovante.query.filter_by(
            credito_id=None, recibo=credito.recibo or "", pix_id=credito.pix_id or "", slot=slot
        ).first()
    if comp:
        if cloudinary_ready():
            try:
                cloudinary.uploader.destroy(comp.cloudinary_public_id, resource_type=comp.resource_type, invalidate=True)
            except Exception:
                pass
        db.session.delete(comp)
        db.session.commit()
        flash("Comprovante apagado.")
    return _redirect_filtered(request.form)


@app.route("/download-comprovante/<int:comp_id>")
def download_comprovante(comp_id):
    comp = Comprovante.query.get_or_404(comp_id)
    try:
        response = requests.get(comp.cloudinary_url, timeout=30)
        response.raise_for_status()
        data = BytesIO(response.content)
        data.seek(0)
        filename = comp.original_filename or f"comprovante_{comp.id}"
        mimetype = "application/pdf" if filename.lower().endswith(".pdf") else None
        return send_file(data, mimetype=mimetype, as_attachment=True, download_name=filename)
    except Exception as exc:
        flash(f"Não foi possível baixar o comprovante: {exc}")
        return redirect(url_for("index"))


@app.route("/abrir-comprovante/<int:comp_id>")
def abrir_comprovante(comp_id):
    comp = Comprovante.query.get_or_404(comp_id)
    return redirect(comp.cloudinary_url)


@app.route("/exportar.xlsx")
def exportar_excel():
    data = get_dashboard_data(
        busca=request.args.get("busca", ""),
        mes_nome=request.args.get("mes", ""),
        empresa_filtro=request.args.get("empresa", ""),
        status_filtro=request.args.get("status", "todos"),
        saldo_filtro=request.args.get("saldo", "todos"),
    )
    wb = Workbook()
    ws = wb.active
    ws.title = "Créditos"
    ws.append(
        [
            "Mês",
            "Recibo",
            "Empresa",
            "CPF/CNPJ",
            "ID PIX",
            "Pagamento",
            "Créditos da planilha",
            "Usados",
            "Adicionados",
            "Retirados",
            "Saldo",
            "Comprovante",
        ]
    )
    for month in data["months_filtered"]:
        for credito in month["creditos"]:
            ws.append(
                [
                    credito.mes_nome,
                    credito.recibo,
                    credito.empresa,
                    credito.documento,
                    credito.pix_id,
                    credito.pagamento_info,
                    credito.credito_count,
                    credito.usados,
                    credito.adicoes,
                    credito.retiradas,
                    credito.saldo,
                    "Sim" if credito.comprovante_count else "Não",
                ]
            )
    for column in ws.columns:
        letter = column[0].column_letter
        width = min(max(len(str(cell.value or "")) for cell in column) + 2, 45)
        ws.column_dimensions[letter].width = max(width, 12)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(
        output,
        as_attachment=True,
        download_name=f"creditos_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/healthz")
def healthz():
    return {"status": "ok"}


@app.errorhandler(404)
def not_found(_):
    return redirect(url_for("index"))
