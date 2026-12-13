#!/usr/bin/env python3
"""Scraper e extrator de NFC-e da SEFAZ RS a partir do CSV da Nota Fiscal Gaúcha."""

from __future__ import annotations

import argparse
import csv
import re
import time
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl
from bs4 import BeautifulSoup
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
import requests

URL_NFC_FORM = "https://www.sefaz.rs.gov.br/ASP/AAE_ROOT/NFE/SAT-WEB-NFE-NFC_1.asp"
URL_NFC_POST = "https://www.sefaz.rs.gov.br/ASP/AAE_ROOT/NFE/SAT-WEB-NFE-NFC_2.asp"
URL_PUBLIC_NFCE = "https://www.sefaz.rs.gov.br/NFE/NFE-NFC.aspx?chaveNFe={chave}"
URL_SVRS_NFE = "https://dfe-portal.svrs.rs.gov.br/Nfe/Consulta?chDfe={chave}"

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)

CURRENCY_FMT = 'R$ #,##0.00'
QTY_FMT = '#,##0.###'

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
SUBHEADER_FONT = Font(bold=True, size=10)
LINK_FONT = Font(color="0563C1", underline="single", size=10)


def parse_br_number(value: str | None) -> float:
    """Converte número ou moeda no formato brasileiro ('R$ 1.031,64') para float."""
    if not value:
        return 0.0
    cleaned = re.sub(r"[R$\s]", "", value.strip())
    if not cleaned:
        return 0.0
    if "," in cleaned:
        cleaned = cleaned.replace(".", "").replace(",", ".")
    return float(cleaned)


def normalize_spaces(text: str | None) -> str:
    """Normaliza quebras de linha e espaços múltiplos."""
    if not text:
        return ""
    return re.sub(r"\s+", " ", text).strip()


def decode_html_bytes(raw: bytes) -> str:
    """Decodifica bytes HTML da SEFAZ RS (ISO-8859-1 com fallback UTF-8)."""
    try:
        return raw.decode("iso-8859-1")
    except UnicodeDecodeError:
        return raw.decode("utf-8", errors="replace")


def is_valid_nfce_html(raw: bytes) -> bool:
    """Verifica se o HTML contém o bloco principal #nfce e ao menos um item ou resumo."""
    if not raw:
        return False
    text = decode_html_bytes(raw)
    return 'id="nfce"' in text and ("Valor total R$" in text or 'id="Item' in text)


def load_csv_notes(csv_path: Path) -> list[dict[str, Any]]:
    """Lê e normaliza o arquivo Nota Fiscal Gaúcha.csv."""
    notes: list[dict[str, Any]] = []
    with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        for row in reader:
            chave = re.sub(r"\D", "", row.get("Chave de Acesso", ""))
            if len(chave) != 44:
                continue
            modelo = chave[20:22]
            emissao_csv = normalize_spaces(row.get("Emissão", ""))
            data_iso = ""
            mes = ""
            if emissao_csv:
                for fmt in ("%d/%m/%y", "%d/%m/%Y"):
                    try:
                        dt = datetime.strptime(emissao_csv, fmt)
                        data_iso = dt.strftime("%Y-%m-%d")
                        mes = dt.strftime("%Y-%m")
                        break
                    except ValueError:
                        continue
            notes.append(
                {
                    "municipio": normalize_spaces(row.get("Munic.", "")),
                    "razao_social_csv": normalize_spaces(row.get("Razão Social", "")),
                    "emissao_csv": emissao_csv,
                    "data_csv": data_iso,
                    "mes_csv": mes,
                    "numero_csv": normalize_spaces(row.get("Número", "")),
                    "tipo_doc": normalize_spaces(row.get("TipoDoc.", "")),
                    "chave_acesso": chave,
                    "modelo": modelo,
                    "valor_csv": round(parse_br_number(row.get("Valor", "")), 2),
                    "data_registro": normalize_spaces(row.get("Data Registro", "")),
                    "tipo_operacao": normalize_spaces(row.get("Tipo Operação", "")),
                    "situacao": normalize_spaces(row.get("Situação Docto", "")),
                }
            )
    return notes


def create_session() -> requests.Session:
    """Cria uma sessão HTTP configurada para consultas na SEFAZ RS."""
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})
    return session


def fetch_nfce_html(
    session: requests.Session, chave: str
) -> tuple[bytes | None, requests.Session, str]:
    """Baixa o HTML da NFC-e com até 3 tentativas e backoff exponencial."""
    backoffs = [2, 4, 8]
    last_error = "erro_desconhecido"
    get_url = f"{URL_NFC_FORM}?chaveNFe={chave}"

    for attempt in range(3):
        try:
            r1 = session.get(get_url, timeout=30)
            r1.raise_for_status()
            r2 = session.post(
                URL_NFC_POST,
                data={"HML": "false", "chaveNFe": chave, "Action": "Avançar"},
                headers={"Referer": r1.url},
                timeout=30,
            )
            r2.raise_for_status()
            if is_valid_nfce_html(r2.content):
                return r2.content, session, "ok"

            soup = BeautifulSoup(decode_html_bytes(r2.content), "lxml")
            msg = normalize_spaces(soup.get_text(" ", strip=True))[:240]
            last_error = f"sem_bloco_nfce: {msg}"
        except Exception as exc:  # noqa: BLE001
            last_error = f"erro_http: {exc}"

        session = create_session()
        if attempt < len(backoffs):
            time.sleep(backoffs[attempt])

    return None, session, last_error


def parse_nfce_html(raw: bytes, note_meta: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Extrai metadados, totais, pagamentos e itens de um HTML de NFC-e da SEFAZ RS."""
    html = decode_html_bytes(raw)
    soup = BeautifulSoup(html, "lxml")
    nfce = soup.find(id="nfce")
    if nfce is None:
        raise ValueError("Elemento #nfce não encontrado no HTML")

    full_text = normalize_spaces(nfce.get_text(" ", strip=True))
    leaf_tables = [t for t in nfce.find_all("table") if not t.find("table")]

    emitente_sefaz = note_meta["razao_social_csv"]
    if leaf_tables:
        first_sub = leaf_tables[0].find("td", class_="NFCCabecalho_SubTitulo")
        if first_sub and normalize_spaces(first_sub.get_text(" ", strip=True)):
            emitente_sefaz = normalize_spaces(first_sub.get_text(" ", strip=True))

    cnpj_m = re.search(r"CNPJ:\s*([\d./-]+)", full_text)
    cnpj = cnpj_m.group(1) if cnpj_m else ""

    ie_m = re.search(r"Inscri[çc][ãa]o Estadual:\s*(\S+)", full_text)
    ie = ie_m.group(1) if ie_m else ""

    endereco = ""
    if len(leaf_tables) > 1:
        endereco = normalize_spaces(leaf_tables[1].get_text(" ", strip=True))

    num_m = re.search(r"NFC-e\s*n[º°]:\s*(\d+)", full_text)
    numero_nota = num_m.group(1) if num_m else note_meta["numero_csv"]

    serie_m = re.search(r"S[ée]rie:\s*(\d+)", full_text)
    serie = serie_m.group(1) if serie_m else note_meta["chave_acesso"][22:25].lstrip("0") or "0"

    dt_m = re.search(
        r"Data de Emiss[ãa]o:\s*(\d{2}/\d{2}/\d{4})\s+(\d{2}:\d{2}:\d{2})",
        full_text,
    )
    if dt_m:
        dt_obj = datetime.strptime(dt_m.group(1), "%d/%m/%Y")
        data_iso = dt_obj.strftime("%Y-%m-%d")
        hora = dt_m.group(2)
        mes = dt_obj.strftime("%Y-%m")
    else:
        data_iso = note_meta["data_csv"]
        hora = ""
        mes = note_meta["mes_csv"]

    prot_m = re.search(r"Protocolo de Autoriza[çc][ãa]o:\s*(\d+)", full_text)
    protocolo = prot_m.group(1) if prot_m else ""

    # Resumo financeiro e formas de pagamento
    valor_total_sefaz = 0.0
    valor_descontos = 0.0
    valor_acrescimos = 0.0
    valor_troco = 0.0
    payments: list[tuple[str, float]] = []

    summary_table = None
    for tbl in leaf_tables:
        if "Valor total R$" in tbl.get_text(" ", strip=True):
            summary_table = tbl
            break

    if summary_table is not None:
        in_payments = False
        for tr in summary_table.find_all("tr"):
            cells = [normalize_spaces(td.get_text(" ", strip=True)) for td in tr.find_all("td")]
            cells = [c for c in cells if c != ""]
            if len(cells) < 2:
                continue
            label = cells[0]
            label_low = label.lower()

            if "forma pagamento" in label_low:
                in_payments = True
                continue

            val = parse_br_number(cells[-1])
            if in_payments:
                if "troco" in label_low:
                    valor_troco = val
                else:
                    payments.append((label, val))
            else:
                if "valor total" in label_low:
                    valor_total_sefaz = val
                elif "desconto" in label_low:
                    valor_descontos = val
                elif "acréscimo" in label_low or "acrescimo" in label_low:
                    valor_acrescimos = val
                elif "troco" in label_low:
                    valor_troco = val

    formas_pagamento = " + ".join(p[0] for p in payments) if payments else ""
    pagamentos_detalhe = "; ".join(f"{p[0]}: {p[1]:.2f}" for p in payments)

    # Itens comprados
    items: list[dict[str, Any]] = []
    item_rows = nfce.find_all("tr", id=re.compile(r"^Item"))
    for idx, tr in enumerate(item_rows, start=1):
        tds = tr.find_all("td")
        if len(tds) < 6:
            continue
        cols = [normalize_spaces(td.get_text(" ", strip=True)) for td in tds[:6]]
        codigo, descricao, qtde_s, unidade, vl_unit_s, vl_total_s = cols
        items.append(
            {
                "data": data_iso,
                "hora": hora,
                "mes": mes,
                "emitente_csv": note_meta["razao_social_csv"],
                "emitente_sefaz": emitente_sefaz,
                "cnpj": cnpj,
                "municipio": note_meta["municipio"],
                "numero_nota": numero_nota,
                "serie": serie,
                "chave_acesso": note_meta["chave_acesso"],
                "item_num": idx,
                "codigo_produto": codigo,
                "descricao": descricao,
                "quantidade": parse_br_number(qtde_s),
                "unidade": unidade,
                "valor_unitario": parse_br_number(vl_unit_s),
                "valor_total_item": round(parse_br_number(vl_total_s), 2),
                "formas_pagamento": formas_pagamento,
            }
        )

    soma_itens = round(sum(it["valor_total_item"] for it in items), 2)
    esperado_liquido = round(soma_itens - valor_descontos + valor_acrescimos, 2)
    diferenca_conferencia = round(esperado_liquido - note_meta["valor_csv"], 2)

    note_summary = {
        "data": data_iso,
        "hora": hora,
        "mes": mes,
        "emissao_csv": note_meta["emissao_csv"],
        "emitente_csv": note_meta["razao_social_csv"],
        "emitente_sefaz": emitente_sefaz,
        "cnpj": cnpj,
        "ie": ie,
        "endereco": endereco,
        "municipio": note_meta["municipio"],
        "tipo_doc": note_meta["tipo_doc"],
        "modelo": note_meta["modelo"],
        "numero_nota": numero_nota,
        "serie": serie,
        "chave_acesso": note_meta["chave_acesso"],
        "status": "ok" if items else "sem_itens",
        "qtd_itens": len(items),
        "soma_itens": soma_itens,
        "valor_total_sefaz": valor_total_sefaz,
        "valor_descontos": valor_descontos,
        "valor_acrescimos": valor_acrescimos,
        "valor_troco": valor_troco,
        "valor_csv": note_meta["valor_csv"],
        "diferenca_conferencia": diferenca_conferencia,
        "formas_pagamento": formas_pagamento,
        "pagamentos_detalhe": pagamentos_detalhe,
        "protocolo": protocolo,
        "url_consulta": URL_PUBLIC_NFCE.format(chave=note_meta["chave_acesso"]),
    }
    return note_summary, items


def build_pending_summary(note_meta: dict[str, Any], status: str) -> dict[str, Any]:
    """Cria linha de resumo para NF-e modelo 55 ou falhas de coleta."""
    chave = note_meta["chave_acesso"]
    url = (
        URL_SVRS_NFE.format(chave=chave)
        if note_meta["modelo"] == "55"
        else URL_PUBLIC_NFCE.format(chave=chave)
    )
    return {
        "data": note_meta["data_csv"],
        "hora": "",
        "mes": note_meta["mes_csv"],
        "emissao_csv": note_meta["emissao_csv"],
        "emitente_csv": note_meta["razao_social_csv"],
        "emitente_sefaz": "",
        "cnpj": "",
        "ie": "",
        "endereco": "",
        "municipio": note_meta["municipio"],
        "tipo_doc": note_meta["tipo_doc"],
        "modelo": note_meta["modelo"],
        "numero_nota": note_meta["numero_csv"],
        "serie": chave[22:25].lstrip("0") or "0",
        "chave_acesso": chave,
        "status": status,
        "qtd_itens": 0,
        "soma_itens": 0.0,
        "valor_total_sefaz": 0.0,
        "valor_descontos": 0.0,
        "valor_acrescimos": 0.0,
        "valor_troco": 0.0,
        "valor_csv": note_meta["valor_csv"],
        "diferenca_conferencia": 0.0,
        "formas_pagamento": "",
        "pagamentos_detalhe": "",
        "protocolo": "",
        "url_consulta": url,
    }


def write_csv(path: Path, fieldnames: list[str], rows: list[dict[str, Any]]) -> None:
    """Exporta lista de dicionários para CSV UTF-8 com BOM."""
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def style_header_row(ws: openpyxl.worksheet.worksheet.Worksheet, row_idx: int = 1) -> None:
    """Aplica estilo padrão de cabeçalho em uma linha da planilha."""
    for cell in ws[row_idx]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center")


def auto_fit_columns(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    max_width: int = 48,
    min_width: int = 10,
) -> None:
    """Ajusta larguras das colunas com base no conteúdo."""
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            longest = max(longest, len(val))
        ws.column_dimensions[col_letter].width = max(min_width, min(longest + 3, max_width))


def export_excel(
    xlsx_path: Path,
    item_rows: list[dict[str, Any]],
    note_rows: list[dict[str, Any]],
) -> None:
    """Gera o arquivo compras_2026.xlsx com 3 abas formatadas."""
    wb = openpyxl.Workbook()

    # Aba 1: Itens Comprados
    ws_items = wb.active
    ws_items.title = "Itens Comprados"
    item_headers = [
        "data",
        "hora",
        "mes",
        "emitente_csv",
        "emitente_sefaz",
        "cnpj",
        "municipio",
        "numero_nota",
        "serie",
        "chave_acesso",
        "item_num",
        "codigo_produto",
        "descricao",
        "quantidade",
        "unidade",
        "valor_unitario",
        "valor_total_item",
        "formas_pagamento",
    ]
    ws_items.append(item_headers)
    for row in item_rows:
        ws_items.append([row[h] for h in item_headers])

    style_header_row(ws_items)
    ws_items.freeze_panes = "A2"
    ws_items.auto_filter.ref = f"A1:{get_column_letter(len(item_headers))}{max(1, len(item_rows) + 1)}"

    for r_idx in range(2, len(item_rows) + 2):
        ws_items.cell(r_idx, 14).number_format = QTY_FMT
        ws_items.cell(r_idx, 16).number_format = CURRENCY_FMT
        ws_items.cell(r_idx, 17).number_format = CURRENCY_FMT
    auto_fit_columns(ws_items)

    # Aba 2: Notas Fiscais
    ws_notes = wb.create_sheet("Notas Fiscais")
    note_headers = [
        "data",
        "hora",
        "mes",
        "emissao_csv",
        "emitente_csv",
        "emitente_sefaz",
        "cnpj",
        "municipio",
        "tipo_doc",
        "modelo",
        "numero_nota",
        "serie",
        "chave_acesso",
        "status",
        "qtd_itens",
        "soma_itens",
        "valor_total_sefaz",
        "valor_descontos",
        "valor_acrescimos",
        "valor_csv",
        "diferenca_conferencia",
        "formas_pagamento",
        "pagamentos_detalhe",
        "protocolo",
        "url_consulta",
    ]
    ws_notes.append(note_headers)
    for row in note_rows:
        ws_notes.append([row[h] for h in note_headers])

    style_header_row(ws_notes)
    ws_notes.freeze_panes = "A2"
    ws_notes.auto_filter.ref = f"A1:{get_column_letter(len(note_headers))}{max(1, len(note_rows) + 1)}"

    url_col_idx = note_headers.index("url_consulta") + 1
    money_cols = [
        note_headers.index(c) + 1
        for c in (
            "soma_itens",
            "valor_total_sefaz",
            "valor_descontos",
            "valor_acrescimos",
            "valor_csv",
            "diferenca_conferencia",
        )
    ]
    for r_idx in range(2, len(note_rows) + 2):
        for c_idx in money_cols:
            ws_notes.cell(r_idx, c_idx).number_format = CURRENCY_FMT
        url_cell = ws_notes.cell(r_idx, url_col_idx)
        if url_cell.value:
            url_cell.hyperlink = str(url_cell.value)
            url_cell.font = LINK_FONT
    auto_fit_columns(ws_notes)

    # Aba 3: Resumo
    ws_res = wb.create_sheet("Resumo")
    ws_res.append(["Indicador", "Valor"])
    style_header_row(ws_res)

    nfce_ok = [n for n in note_rows if n["status"] == "ok"]
    nfe_55 = [n for n in note_rows if n["status"] == "requer_govbr_nfe_mod55"]
    kpis: list[tuple[str, Any, str | None]] = [
        ("Total de notas no CSV", len(note_rows), "#,##0"),
        ("NFC-e (modelo 65) baixadas e extraídas", len(nfce_ok), "#,##0"),
        ("NF-e (modelo 55) pendentes (requer gov.br/hCaptcha)", len(nfe_55), "#,##0"),
        ("Total de itens extraídos", len(item_rows), "#,##0"),
        ("Total gasto nas NFC-e (valor líquido CSV)", round(sum(n["valor_csv"] for n in nfce_ok), 2), CURRENCY_FMT),
        ("Total de descontos nas NFC-e", round(sum(n["valor_descontos"] for n in nfce_ok), 2), CURRENCY_FMT),
        ("Total gasto em todas as 122 notas (CSV)", round(sum(n["valor_csv"] for n in note_rows), 2), CURRENCY_FMT),
    ]
    for label, val, num_fmt in kpis:
        ws_res.append([label, val])
        if num_fmt:
            ws_res.cell(ws_res.max_row, 2).number_format = num_fmt

    ws_res.append([])

    # Gastos por mês
    ws_res.append(["Resumo Mensal", "Qtd Notas", "Qtd Itens", "Valor Total (CSV)", "Descontos (NFC-e)"])
    style_header_row(ws_res, ws_res.max_row)
    monthly: dict[str, dict[str, Any]] = defaultdict(lambda: {"notas": 0, "itens": 0, "valor": 0.0, "desc": 0.0})
    for n in note_rows:
        m = n["mes"] or "Sem data"
        monthly[m]["notas"] += 1
        monthly[m]["itens"] += n["qtd_itens"]
        monthly[m]["valor"] += n["valor_csv"]
        monthly[m]["desc"] += n["valor_descontos"]

    for m in sorted(monthly):
        d = monthly[m]
        ws_res.append([m, d["notas"], d["itens"], round(d["valor"], 2), round(d["desc"], 2)])
        r = ws_res.max_row
        ws_res.cell(r, 4).number_format = CURRENCY_FMT
        ws_res.cell(r, 5).number_format = CURRENCY_FMT

    ws_res.append([])

    # Gastos por estabelecimento
    ws_res.append(["Estabelecimento (CSV)", "Qtd Notas", "Qtd Itens", "Valor Total (CSV)"])
    style_header_row(ws_res, ws_res.max_row)
    by_store: dict[str, dict[str, Any]] = defaultdict(lambda: {"notas": 0, "itens": 0, "valor": 0.0})
    for n in note_rows:
        s = n["emitente_csv"] or "Desconhecido"
        by_store[s]["notas"] += 1
        by_store[s]["itens"] += n["qtd_itens"]
        by_store[s]["valor"] += n["valor_csv"]

    for store, d in sorted(by_store.items(), key=lambda x: x[1]["valor"], reverse=True):
        ws_res.append([store, d["notas"], d["itens"], round(d["valor"], 2)])
        ws_res.cell(ws_res.max_row, 4).number_format = CURRENCY_FMT

    ws_res.append([])

    # Top 30 produtos por valor gasto
    ws_res.append(["Top 30 Produtos (Descrição)", "Vezes Comprado", "Qtd Total", "Valor Total Gasto", "Preço Médio Unit."])
    style_header_row(ws_res, ws_res.max_row)
    by_prod: dict[str, dict[str, Any]] = defaultdict(lambda: {"vezes": 0, "qtd": 0.0, "valor": 0.0})
    for it in item_rows:
        desc = normalize_spaces(it["descricao"]).upper()
        by_prod[desc]["vezes"] += 1
        by_prod[desc]["qtd"] += it["quantidade"]
        by_prod[desc]["valor"] += it["valor_total_item"]

    top_prods = sorted(by_prod.items(), key=lambda x: x[1]["valor"], reverse=True)[:30]
    for desc, d in top_prods:
        avg_unit = round(d["valor"] / d["qtd"], 2) if d["qtd"] > 0 else 0.0
        ws_res.append([desc, d["vezes"], round(d["qtd"], 3), round(d["valor"], 2), avg_unit])
        r = ws_res.max_row
        ws_res.cell(r, 3).number_format = QTY_FMT
        ws_res.cell(r, 4).number_format = CURRENCY_FMT
        ws_res.cell(r, 5).number_format = CURRENCY_FMT

    auto_fit_columns(ws_res, max_width=55)
    wb.save(xlsx_path)


def run_pipeline(csv_path: Path, output_dir: Path, force: bool, delay: float) -> None:
    """Executa o download, parsing e exportação das notas fiscais."""
    html_dir = output_dir / "notas_html"
    html_dir.mkdir(parents=True, exist_ok=True)

    notes = load_csv_notes(csv_path)
    nfce_total = sum(1 for n in notes if n["modelo"] == "65")
    nfe_total = sum(1 for n in notes if n["modelo"] != "65")
    print(f"Notas lidas do CSV: {len(notes)} (NFC-e mod 65: {nfce_total} | NF-e mod 55: {nfe_total})")

    session = create_session()
    note_summaries: list[dict[str, Any]] = []
    all_items: list[dict[str, Any]] = []
    nfce_counter = 0

    for note in notes:
        chave = note["chave_acesso"]
        if note["modelo"] != "65":
            note_summaries.append(build_pending_summary(note, "requer_govbr_nfe_mod55"))
            continue

        nfce_counter += 1
        html_file = html_dir / f"{chave}.html"
        from_cache = False
        raw_bytes: bytes | None = None

        if not force and html_file.exists():
            cached = html_file.read_bytes()
            if is_valid_nfce_html(cached):
                raw_bytes = cached
                from_cache = True

        status_msg = "cache"
        if raw_bytes is None:
            raw_bytes, session, status_msg = fetch_nfce_html(session, chave)
            if raw_bytes is not None:
                html_file.write_bytes(raw_bytes)
            if delay > 0:
                time.sleep(delay)

        if raw_bytes is None:
            print(f"[{nfce_counter}/{nfce_total}] FALHA - {note['razao_social_csv']} ({chave}): {status_msg}")
            note_summaries.append(build_pending_summary(note, f"falha_{status_msg[:40]}"))
            continue

        try:
            summary, items = parse_nfce_html(raw_bytes, note)
            note_summaries.append(summary)
            all_items.extend(items)
            tag = "CACHE" if from_cache else "OK"
            print(
                f"[{nfce_counter}/{nfce_total}] {tag} - {note['razao_social_csv']} "
                f"- {len(items)} itens - R$ {note['valor_csv']:.2f}"
            )
        except Exception as exc:  # noqa: BLE001
            print(f"[{nfce_counter}/{nfce_total}] ERRO PARSE - {chave}: {exc}")
            note_summaries.append(build_pending_summary(note, f"erro_parse: {exc}"))

    item_fields = [
        "data",
        "hora",
        "mes",
        "emitente_csv",
        "emitente_sefaz",
        "cnpj",
        "municipio",
        "numero_nota",
        "serie",
        "chave_acesso",
        "item_num",
        "codigo_produto",
        "descricao",
        "quantidade",
        "unidade",
        "valor_unitario",
        "valor_total_item",
        "formas_pagamento",
    ]
    note_fields = [
        "data",
        "hora",
        "mes",
        "emissao_csv",
        "emitente_csv",
        "emitente_sefaz",
        "cnpj",
        "municipio",
        "tipo_doc",
        "modelo",
        "numero_nota",
        "serie",
        "chave_acesso",
        "status",
        "qtd_itens",
        "soma_itens",
        "valor_total_sefaz",
        "valor_descontos",
        "valor_acrescimos",
        "valor_csv",
        "diferenca_conferencia",
        "formas_pagamento",
        "pagamentos_detalhe",
        "protocolo",
        "url_consulta",
    ]

    write_csv(output_dir / "itens_comprados.csv", item_fields, all_items)
    write_csv(output_dir / "notas_resumo.csv", note_fields, note_summaries)
    export_excel(output_dir / "compras_2026.xlsx", all_items, note_summaries)

    ok_count = sum(1 for n in note_summaries if n["status"] == "ok")
    fail_count = sum(1 for n in note_summaries if n["status"] not in ("ok", "requer_govbr_nfe_mod55"))
    print("\n=== CONCLUÍDO ===")
    print(f"NFC-e extraídas com sucesso: {ok_count}/{nfce_total}")
    print(f"NF-e mod 55 (requer gov.br/hCaptcha): {nfe_total}")
    print(f"Falhas NFC-e: {fail_count}")
    print(f"Total de itens extraídos: {len(all_items)}")
    print(f"Total líquido NFC-e (CSV): R$ {sum(n['valor_csv'] for n in note_summaries if n['status'] == 'ok'):.2f}")


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    parser = argparse.ArgumentParser(description="Baixa e extrai itens das NFC-e da SEFAZ RS.")
    parser.add_argument(
        "--csv",
        type=Path,
        default=base_dir / "Nota Fiscal Gaúcha.csv",
        help="Caminho para o CSV exportado do Nota Fiscal Gaúcha.",
    )
    parser.add_argument(
        "--force",
        action="store_true",
        help="Rebaixa todos os HTMLs ignorando o cache em notas_html/.",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=0.35,
        help="Intervalo em segundos entre requisições HTTP (padrão: 0.35).",
    )
    args = parser.parse_args()
    run_pipeline(args.csv, args.csv.resolve().parent, args.force, args.delay)


if __name__ == "__main__":
    main()
