import hashlib
import re
import unicodedata
from collections import defaultdict
from itertools import chain, islice

from openpyxl import load_workbook

MESES = {
    "JANEIRO": 1,
    "FEVEREIRO": 2,
    "MARCO": 3,
    "ABRIL": 4,
    "MAIO": 5,
    "JUNHO": 6,
    "JULHO": 7,
    "AGOSTO": 8,
    "SETEMBRO": 9,
    "OUTUBRO": 10,
    "NOVEMBRO": 11,
    "DEZEMBRO": 12,
}


def clean_cell(value):
    if value is None:
        return ""
    return str(value).strip()


def normalize_text(value):
    text = clean_cell(value).upper()
    text = unicodedata.normalize("NFKD", text)
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = text.replace("Nº", "N ").replace("N°", "N ")
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def normalize_header_name(value):
    return normalize_text(value)


def normalize_identifier(value):
    return normalize_text(value).replace(" ", "")


def month_info(sheet_title):
    normalized = normalize_text(sheet_title)
    # Aceita JANEIRO.2026, Janeiro 2026, JANEIRO-2026 etc.
    match = re.fullmatch(
        r"(JANEIRO|FEVEREIRO|MARCO|ABRIL|MAIO|JUNHO|JULHO|AGOSTO|SETEMBRO|OUTUBRO|NOVEMBRO|DEZEMBRO)\s*(20\d{2})",
        normalized,
    )
    if not match:
        return None
    month_name, year = match.groups()
    return {
        "month": MESES[month_name],
        "year": int(year),
        "sort_key": int(year) * 100 + MESES[month_name],
    }


def detect_header(prefix_rows):
    best_idx = None
    best_score = -1
    for idx, row in enumerate(prefix_rows):
        normalized = [normalize_header_name(c) for c in row]
        score = 0
        for col in normalized:
            if "RECIBO" in col:
                score += 12
            if "SETOR" in col or "EMPRESA" in col:
                score += 10
            if "ID TRANSACAO" in col or "ID PIX" in col or "CHAVE PIX" in col:
                score += 8
            if "STATUS" in col:
                score += 4
            if "FUNCIONARIO" in col:
                score += 4
            if "DEPOSITANTE" in col:
                score += 4
        score += min(sum(1 for c in row if clean_cell(c)), 12)
        if score > best_score:
            best_score = score
            best_idx = idx
    if best_idx is None or best_score < 12:
        return None
    return best_idx, list(prefix_rows[best_idx])


def find_column_index(header, aliases):
    normalized = [normalize_header_name(c) for c in header]
    alias_norms = [normalize_header_name(a) for a in aliases]

    # Primeiro tenta igualdade para evitar colisões entre cabeçalhos parecidos.
    for alias in alias_norms:
        for idx, col in enumerate(normalized):
            if col == alias:
                return idx

    # Depois permite que o alias esteja contido no cabeçalho.
    for alias in alias_norms:
        for idx, col in enumerate(normalized):
            if alias and alias in col:
                return idx
    return None


def format_document(doc):
    digits = re.sub(r"\D", "", doc or "")
    if len(digits) == 14:
        return f"{digits[:2]}.{digits[2:5]}.{digits[5:8]}/{digits[8:12]}-{digits[12:]}"
    if len(digits) == 11:
        return f"{digits[:3]}.{digits[3:6]}.{digits[6:9]}-{digits[9:]}"
    return clean_cell(doc)


def parse_setor(setor_text):
    raw = clean_cell(setor_text)
    if not raw:
        return "", ""
    doc_match = re.search(
        r"(\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}|\d{3}\.?\d{3}\.?\d{3}-?\d{2})",
        raw,
    )
    doc = format_document(doc_match.group(1)) if doc_match else ""
    empresa = raw
    if doc_match:
        empresa = (raw[: doc_match.start()] + raw[doc_match.end() :]).strip(" -–•|")
    empresa = re.sub(r"\s+", " ", empresa).strip(" -–•|")
    return empresa, doc


def is_credit_row(row):
    # Na base real o marcador NÃO REALIZADO muda de coluna entre os anos.
    # Procurar pelo conteúdo elimina a dependência de D/H/F/G etc.
    return any("NAO REALIZADO" in normalize_text(value) for value in row if clean_cell(value))


def build_source_key(mes_nome, recibo, pix_id, empresa=""):
    month = normalize_text(mes_nome)
    receipt = normalize_identifier(recibo)
    pix = normalize_identifier(pix_id)
    company = normalize_text(empresa)
    raw = f"{month}|{receipt}|{pix}"
    if not receipt and not pix:
        raw += f"|{company}"
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()


def _cell(row, idx):
    if idx is None or idx >= len(row):
        return ""
    return clean_cell(row[idx])


def process_workbook(filepath):
    wb = load_workbook(filepath, data_only=True, read_only=True, keep_links=False)
    parsed_months = []
    report = {
        "ignored_sheets": [],
        "warnings": [],
        "accepted_sheets": [],
        "credit_rows": 0,
    }

    try:
        candidate_sheets = []
        for ws in wb.worksheets:
            info = month_info(ws.title)
            if not info:
                report["ignored_sheets"].append(ws.title)
                continue
            candidate_sheets.append((info["sort_key"], info, ws))

        candidate_sheets.sort(key=lambda item: item[0])

        for mes_index, (_, info, ws) in enumerate(candidate_sheets, start=1):
            iterator = ws.iter_rows(values_only=True)
            prefix = list(islice(iterator, 25))
            detected = detect_header(prefix)
            if not detected:
                report["warnings"].append(f"{ws.title}: cabeçalho não identificado; aba ignorada.")
                continue

            header_idx, header = detected
            recibo_idx = find_column_index(header, ["RECIBO", "N RECIBO", "NUMERO RECIBO", "NO RECIBO"])
            # Algumas abas reais têm o título da coluna de recibo apagado (ex.: JULHO.2025).
            # Nesses casos, inferimos a coluna imediatamente anterior a VALOR, sem depender de uma letra fixa.
            if recibo_idx is None:
                valor_idx = find_column_index(header, ["VALOR", "VALOR ASO", "VALOR DO EXAME"])
                if valor_idx is not None and valor_idx > 0:
                    recibo_idx = valor_idx - 1
            setor_idx = find_column_index(header, ["SETOR", "EMPRESA", "CLIENTE"])
            pix_idx = find_column_index(
                header,
                ["ID TRANSACAO", "ID DA TRANSACAO", "ID PIX", "PIX ID", "CHAVE PIX", "TRANSACAO"],
            )
            pagamento_info_idx = find_column_index(
                header,
                ["DEPOSITANTE", "INFORMACAO PAGAMENTO", "INFO PAGAMENTO", "PAGAMENTO"],
            )

            missing = []
            if recibo_idx is None:
                missing.append("RECIBO")
            if setor_idx is None:
                missing.append("SETOR/EMPRESA")
            if missing:
                report["warnings"].append(
                    f"{ws.title}: coluna(s) obrigatória(s) não encontrada(s): {', '.join(missing)}; aba ignorada."
                )
                continue

            if pix_idx is None:
                report["warnings"].append(f"{ws.title}: ID TRANSAÇÃO/PIX não encontrado; PIX ficará vazio.")
            if pagamento_info_idx is None:
                report["warnings"].append(f"{ws.title}: DEPOSITANTE/PAGAMENTO não encontrado.")

            data_rows = chain(prefix[header_idx + 1 :], iterator)
            grouped = defaultdict(
                lambda: {
                    "credito_count": 0,
                    "recibo": "",
                    "empresa": "",
                    "documento": "",
                    "pix_id": "",
                    "pagamento_info": "",
                    "source_key": "",
                }
            )

            skipped_no_identity = 0
            for raw_row in data_rows:
                if not raw_row or not any(clean_cell(v) for v in raw_row):
                    continue
                if not is_credit_row(raw_row):
                    continue

                recibo = _cell(raw_row, recibo_idx)
                setor = _cell(raw_row, setor_idx)
                pix_id = _cell(raw_row, pix_idx)
                pagamento_info = _cell(raw_row, pagamento_info_idx)
                empresa, documento = parse_setor(setor)

                if not recibo and not empresa:
                    skipped_no_identity += 1
                    continue

                key = (normalize_identifier(recibo), normalize_identifier(pix_id))
                grouped[key]["credito_count"] += 1
                grouped[key]["recibo"] = recibo
                grouped[key]["empresa"] = empresa
                grouped[key]["documento"] = documento
                grouped[key]["pix_id"] = pix_id
                grouped[key]["pagamento_info"] = pagamento_info
                grouped[key]["source_key"] = build_source_key(ws.title, recibo, pix_id, empresa)
                report["credit_rows"] += 1

            if skipped_no_identity:
                report["warnings"].append(
                    f"{ws.title}: {skipped_no_identity} linha(s) de crédito sem recibo/empresa foram ignoradas."
                )

            creditos = list(grouped.values())
            creditos.sort(key=lambda x: (normalize_text(x["empresa"]), normalize_identifier(x["recibo"])))
            mes_total = sum(item["credito_count"] for item in creditos)

            parsed_months.append(
                {
                    "mes_index": mes_index,
                    "mes_nome": ws.title,
                    "ano": info["year"],
                    "mes_num": info["month"],
                    "credito_receipts_count": len(creditos),
                    "credito_total_count": mes_total,
                    "creditos": creditos,
                }
            )
            report["accepted_sheets"].append(ws.title)

        total_creditos = sum(month["credito_total_count"] for month in parsed_months)
        return parsed_months, total_creditos, report
    finally:
        wb.close()
