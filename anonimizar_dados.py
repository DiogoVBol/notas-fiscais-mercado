#!/usr/bin/env python3
"""Gera versões anonimizadas (sem CPF, nome completo, chaves ou protocolos) dos dados extraídos."""

from __future__ import annotations

import shutil
from collections import defaultdict
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

from agrupar_produtos import (
    CURRENCY_FMT,
    PCT_FMT,
    QTY_FMT,
    auto_fit_columns,
    read_csv_rows,
    style_header_row,
    write_csv,
)


def build_anonymized_datasets(base_dir: Path) -> Path:
    """Cria a pasta dados_anonimizados/ com CSVs e Excel sem dados pessoais ou chaves fiscais."""
    out_dir = base_dir / "dados_anonimizados"
    out_dir.mkdir(parents=True, exist_ok=True)

    raw_items = read_csv_rows(base_dir / "itens_agrupados.csv")
    raw_notes = read_csv_rows(base_dir / "notas_resumo.csv")
    prod_rows = read_csv_rows(base_dir / "produtos_agrupados_resumo.csv")

    # Mapeamento determinístico de chave_acesso -> NOTA-001 .. NOTA-N (ordenado por data e chave)
    sorted_keys = sorted(
        {(n.get("data", ""), n["chave_acesso"]) for n in raw_notes if n.get("chave_acesso")}
    )
    key_map = {chave: f"NOTA-{idx:03d}" for idx, (_, chave) in enumerate(sorted_keys, start=1)}

    anon_items: list[dict[str, Any]] = []
    for r in raw_items:
        anon_items.append(
            {
                "nota_id": key_map.get(r["chave_acesso"], "NOTA-000"),
                "data": r["data"],
                "hora": r["hora"],
                "mes": r["mes"],
                "emitente_csv": r["emitente_csv"],
                "categoria": r["categoria"],
                "produto_agrupado": r["produto_agrupado"],
                "descricao": r["descricao"],
                "quantidade": float(r["quantidade"]),
                "unidade": r["unidade"],
                "valor_unitario": float(r["valor_unitario"]),
                "valor_total_item": round(float(r["valor_total_item"]), 2),
                "formas_pagamento": r["formas_pagamento"],
            }
        )

    anon_notes: list[dict[str, Any]] = []
    for n in raw_notes:
        anon_notes.append(
            {
                "nota_id": key_map.get(n["chave_acesso"], "NOTA-000"),
                "data": n["data"],
                "hora": n["hora"],
                "mes": n["mes"],
                "emissao_csv": n["emissao_csv"],
                "emitente_csv": n["emitente_csv"],
                "municipio": n["municipio"],
                "tipo_doc": n["tipo_doc"],
                "modelo": n["modelo"],
                "status": n["status"],
                "qtd_itens": int(n["qtd_itens"] or 0),
                "soma_itens": float(n["soma_itens"] or 0),
                "valor_total_sefaz": float(n["valor_total_sefaz"] or 0),
                "valor_descontos": float(n["valor_descontos"] or 0),
                "valor_acrescimos": float(n["valor_acrescimos"] or 0),
                "valor_csv": float(n["valor_csv"] or 0),
                "diferenca_conferencia": float(n["diferenca_conferencia"] or 0),
                "formas_pagamento": n["formas_pagamento"],
                "pagamentos_detalhe": n["pagamentos_detalhe"],
            }
        )

    item_fields = [
        "nota_id",
        "data",
        "hora",
        "mes",
        "emitente_csv",
        "categoria",
        "produto_agrupado",
        "descricao",
        "quantidade",
        "unidade",
        "valor_unitario",
        "valor_total_item",
        "formas_pagamento",
    ]
    note_fields = [
        "nota_id",
        "data",
        "hora",
        "mes",
        "emissao_csv",
        "emitente_csv",
        "municipio",
        "tipo_doc",
        "modelo",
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
    ]

    write_csv(out_dir / "itens_agrupados_anon.csv", item_fields, anon_items)
    write_csv(out_dir / "notas_resumo_anon.csv", note_fields, anon_notes)
    shutil.copy2(base_dir / "produtos_agrupados_resumo.csv", out_dir / "produtos_agrupados_resumo.csv")

    export_anon_excel(
        out_dir / "compras_2026_anon.xlsx",
        prod_rows,
        anon_items,
        anon_notes,
        item_fields,
        note_fields,
    )
    return out_dir


def export_anon_excel(
    xlsx_path: Path,
    prod_rows: list[dict[str, str]],
    anon_items: list[dict[str, Any]],
    anon_notes: list[dict[str, Any]],
    item_fields: list[str],
    note_fields: list[str],
) -> None:
    """Cria compras_2026_anon.xlsx com 5 abas formatadas e sem dados pessoais."""
    wb = openpyxl.Workbook()

    # Aba 1: Produtos Agrupados
    ws_prod = wb.active
    ws_prod.title = "Produtos Agrupados"
    prod_headers = list(prod_rows[0].keys()) if prod_rows else []
    ws_prod.append(prod_headers)
    for r in prod_rows:
        ws_prod.append(
            [
                r["categoria"],
                r["produto_agrupado"],
                int(r["qtd_compras"]),
                float(r["qtd_total_unidades"]),
                float(r["valor_total_gasto"]),
                float(r["percentual_do_total"]),
                float(r["preco_medio_por_compra"]),
                int(r["qtd_descricoes_unicas"]),
                r["descricoes_agrupadas"],
            ]
        )
    style_header_row(ws_prod)
    ws_prod.freeze_panes = "A2"
    ws_prod.auto_filter.ref = f"A1:{get_column_letter(len(prod_headers))}{max(1, len(prod_rows) + 1)}"
    for r_idx in range(2, len(prod_rows) + 2):
        ws_prod.cell(r_idx, 4).number_format = QTY_FMT
        ws_prod.cell(r_idx, 5).number_format = CURRENCY_FMT
        ws_prod.cell(r_idx, 6).number_format = PCT_FMT
        ws_prod.cell(r_idx, 7).number_format = CURRENCY_FMT
    auto_fit_columns(ws_prod, max_width=65)

    # Aba 2: Categorias
    cat_agg: dict[str, dict[str, Any]] = defaultdict(lambda: {"produtos": 0, "compras": 0, "valor": 0.0})
    total_spend = 0.0
    for r in prod_rows:
        v = float(r["valor_total_gasto"])
        total_spend += v
        cat_agg[r["categoria"]]["produtos"] += 1
        cat_agg[r["categoria"]]["compras"] += int(r["qtd_compras"])
        cat_agg[r["categoria"]]["valor"] += v

    ws_cat = wb.create_sheet("Categorias")
    cat_headers = ["categoria", "qtd_produtos_distintos", "qtd_compras", "valor_total_gasto", "percentual_do_total"]
    ws_cat.append(cat_headers)
    cat_sorted = sorted(cat_agg.items(), key=lambda x: (-x[1]["valor"], x[0]))
    for cat, d in cat_sorted:
        val = round(d["valor"], 2)
        ws_cat.append([cat, d["produtos"], d["compras"], val, round(val / total_spend, 6) if total_spend else 0.0])
    style_header_row(ws_cat)
    ws_cat.freeze_panes = "A2"
    ws_cat.auto_filter.ref = f"A1:E{max(1, len(cat_sorted) + 1)}"
    for r_idx in range(2, len(cat_sorted) + 2):
        ws_cat.cell(r_idx, 4).number_format = CURRENCY_FMT
        ws_cat.cell(r_idx, 5).number_format = PCT_FMT
    auto_fit_columns(ws_cat)

    # Aba 3: Itens Comprados
    ws_items = wb.create_sheet("Itens Comprados")
    ws_items.append(item_fields)
    for row in anon_items:
        ws_items.append([row[h] for h in item_fields])
    style_header_row(ws_items)
    ws_items.freeze_panes = "A2"
    ws_items.auto_filter.ref = f"A1:{get_column_letter(len(item_fields))}{max(1, len(anon_items) + 1)}"
    qty_col = item_fields.index("quantidade") + 1
    unit_col = item_fields.index("valor_unitario") + 1
    tot_col = item_fields.index("valor_total_item") + 1
    for r_idx in range(2, len(anon_items) + 2):
        ws_items.cell(r_idx, qty_col).number_format = QTY_FMT
        ws_items.cell(r_idx, unit_col).number_format = CURRENCY_FMT
        ws_items.cell(r_idx, tot_col).number_format = CURRENCY_FMT
    auto_fit_columns(ws_items)

    # Aba 4: Notas Fiscais
    ws_notes = wb.create_sheet("Notas Fiscais")
    ws_notes.append(note_fields)
    for row in anon_notes:
        ws_notes.append([row[h] for h in note_fields])
    style_header_row(ws_notes)
    ws_notes.freeze_panes = "A2"
    ws_notes.auto_filter.ref = f"A1:{get_column_letter(len(note_fields))}{max(1, len(anon_notes) + 1)}"
    money_cols = [
        note_fields.index(c) + 1
        for c in (
            "soma_itens",
            "valor_total_sefaz",
            "valor_descontos",
            "valor_acrescimos",
            "valor_csv",
            "diferenca_conferencia",
        )
    ]
    for r_idx in range(2, len(anon_notes) + 2):
        for c_idx in money_cols:
            ws_notes.cell(r_idx, c_idx).number_format = CURRENCY_FMT
    auto_fit_columns(ws_notes)

    # Aba 5: Resumo Geral
    ws_res = wb.create_sheet("Resumo Geral")
    ws_res.append(["Indicador", "Valor"])
    style_header_row(ws_res)

    nfce_ok = [n for n in anon_notes if n["status"] == "ok"]
    nfe_55 = [n for n in anon_notes if n["status"] == "requer_govbr_nfe_mod55"]
    kpis: list[tuple[str, Any, str | None]] = [
        ("Total de notas no CSV", len(anon_notes), "#,##0"),
        ("NFC-e (modelo 65) extraídas", len(nfce_ok), "#,##0"),
        ("NF-e (modelo 55) pendentes (gov.br/hCaptcha)", len(nfe_55), "#,##0"),
        ("Total de itens extraídos", len(anon_items), "#,##0"),
        ("Produtos agrupados distintos", len(prod_rows), "#,##0"),
        ("Categorias distintas", len(cat_sorted), "#,##0"),
        ("Total bruto dos itens extraídos", round(sum(i["valor_total_item"] for i in anon_items), 2), CURRENCY_FMT),
        ("Total líquido NFC-e (CSV)", round(sum(n["valor_csv"] for n in nfce_ok), 2), CURRENCY_FMT),
        ("Total de descontos nas NFC-e", round(sum(n["valor_descontos"] for n in nfce_ok), 2), CURRENCY_FMT),
        ("Total geral nas 122 notas (CSV)", round(sum(n["valor_csv"] for n in anon_notes), 2), CURRENCY_FMT),
    ]
    for label, val, fmt in kpis:
        ws_res.append([label, val])
        if fmt:
            ws_res.cell(ws_res.max_row, 2).number_format = fmt

    ws_res.append([])
    ws_res.append(["Resumo Mensal", "Qtd Notas", "Qtd Itens", "Valor Total (CSV)", "Descontos (NFC-e)"])
    style_header_row(ws_res, ws_res.max_row)
    monthly: dict[str, dict[str, Any]] = defaultdict(lambda: {"notas": 0, "itens": 0, "valor": 0.0, "desc": 0.0})
    for n in anon_notes:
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
    ws_res.append(["Top 25 Produtos Agrupados", "Categoria", "Qtd Compras", "Valor Total Gasto", "% do Total"])
    style_header_row(ws_res, ws_res.max_row)
    for r in prod_rows[:25]:
        ws_res.append(
            [
                r["produto_agrupado"],
                r["categoria"],
                int(r["qtd_compras"]),
                float(r["valor_total_gasto"]),
                float(r["percentual_do_total"]),
            ]
        )
        row_i = ws_res.max_row
        ws_res.cell(row_i, 4).number_format = CURRENCY_FMT
        ws_res.cell(row_i, 5).number_format = PCT_FMT

    auto_fit_columns(ws_res, max_width=55)
    wb.save(xlsx_path)


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    out_dir = build_anonymized_datasets(base_dir)
    print(f"Arquivos anonimizados gerados em: {out_dir}")


if __name__ == "__main__":
    main()
