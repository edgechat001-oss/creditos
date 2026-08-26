# Dashboard de Créditos

Aplicação Flask para importar a planilha de ASOs/créditos, acompanhar saldo por recibo/empresa, registrar utilização de créditos e anexar comprovantes.

## O que esta versão faz

- Lê somente abas mensais (`JANEIRO.2026`, `JUNHO 2023`, etc.) e ignora automaticamente abas como `RASCUNHO` e `CRÉDITOS`.
- Localiza `RECIBO`, `SETOR/EMPRESA`, `ID TRANSAÇÃO/PIX` e `DEPOSITANTE/PAGAMENTO` pelos nomes dos cabeçalhos, sem depender de letras fixas de colunas.
- Identifica o marcador `NÃO REALIZADO` independentemente da coluna em que ele esteja.
- Reimporta a planilha sem duplicar os mesmos créditos e preserva movimentações e comprovantes já vinculados.
- Mostra base importada, créditos utilizados e saldo disponível.
- Permite registrar uso de crédito com funcionário/pessoa, identificação do ASO e observação. Cada uso reduz automaticamente o saldo.
- Permite adicionar ou retirar créditos manualmente.
- Mantém histórico de movimentações e permite desfazer um lançamento, recalculando o saldo.
- Filtros por mês, empresa, comprovante, saldo e busca geral (inclui pessoa/ASO).
- Exporta o resultado filtrado para Excel.
- Mantém até 2 comprovantes por crédito no Cloudinary.

## Regra de saldo

`saldo = créditos encontrados na planilha + adições manuais - retiradas manuais - usos registrados`

Exemplo: um recibo possui 4 créditos. Ao registrar 1 ASO utilizado, o saldo passa para 3. Ao desfazer essa movimentação, volta para 4.

## Deploy no Render

O projeto inclui `render.yaml`. Crie um Blueprint apontando para este repositório e informe:

- `CLOUDINARY_CLOUD_NAME`
- `CLOUDINARY_API_KEY`
- `CLOUDINARY_API_SECRET`

O PostgreSQL, `DATABASE_URL` e `SECRET_KEY` são definidos pelo Blueprint.

O serviço inicia com:

```bash
gunicorn app:app --timeout 120
```

Teste de saúde:

```text
/healthz
```
