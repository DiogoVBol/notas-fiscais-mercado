#!/usr/bin/env python3
"""Gera o relatório HTML interativo analise_compras_2026.html a partir dos CSVs."""

from __future__ import annotations

import csv
import json
import re
import statistics
from collections import defaultdict
from pathlib import Path
from typing import Any

MONTH_NAMES_PT = {
    "01": "Jan",
    "02": "Fev",
    "03": "Mar",
    "04": "Abr",
    "05": "Mai",
    "06": "Jun",
    "07": "Jul",
    "08": "Ago",
    "09": "Set",
    "10": "Out",
    "11": "Nov",
    "12": "Dez",
}

CATEGORY_COLORS = [
    "#2563eb",  # Carnes, Aves e Peixes
    "#0d9488",  # Mercearia e Despensa
    "#0891b2",  # Bebidas
    "#db2777",  # Doces e Snacks
    "#d97706",  # Frios e Laticínios
    "#7c3aed",  # Padaria e Café da Manhã
    "#059669",  # Higiene e Farmácia
    "#65a30d",  # Hortifrúti e Ovos
    "#e11d48",  # Vestuário
    "#4f46e5",  # Limpeza
    "#ea580c",  # Congelados e Prontos
    "#475569",  # Casa, Cozinha e Ferramentas
    "#9333ea",  # Papelaria e Embalagem
]


def read_csv(path: Path) -> list[dict[str, str]]:
    """Lê um CSV UTF-8 com BOM."""
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def month_label(ym: str) -> str:
    """Converte '2026-11' em 'Nov/26'."""
    parts = ym.split("-")
    if len(parts) == 2:
        return f"{MONTH_NAMES_PT.get(parts[1], parts[1])}/{parts[0][2:]}"
    return ym


def normalize_unit(unit: str) -> str:
    """Normaliza unidades como 'kg9', 'un9', 'un0001' para 'kg' ou 'un'."""
    u = re.sub(r"\d+$", "", (unit or "").strip().lower())
    return u or "un"


def build_analytics_payload(base_dir: Path) -> dict[str, Any]:
    """Computa todos os indicadores temporais, por categoria, destaques e variações."""
    items = read_csv(base_dir / "itens_agrupados.csv")
    prod_rows = read_csv(base_dir / "produtos_agrupados_resumo.csv")
    notas = read_csv(base_dir / "notas_resumo.csv")

    months = sorted({r["mes"] for r in items if r["mes"]})
    m_idx = {m: i for i, m in enumerate(months)}
    month_labels = [month_label(m) for m in months]

    # 1. Série mensal
    m_items_gross = [0.0] * len(months)
    m_items_count = [0] * len(months)
    for r in items:
        i = m_idx[r["mes"]]
        m_items_gross[i] += float(r["valor_total_item"])
        m_items_count[i] += 1

    m_net_csv = [0.0] * len(months)
    m_net_nfce = [0.0] * len(months)
    m_discounts = [0.0] * len(months)
    m_notes_count = [0] * len(months)
    m_nfce_count = [0] * len(months)
    for n in notas:
        if n["mes"] not in m_idx:
            continue
        i = m_idx[n["mes"]]
        val = float(n["valor_csv"] or 0)
        disc = float(n["valor_descontos"] or 0)
        m_net_csv[i] += val
        m_discounts[i] += disc
        m_notes_count[i] += 1
        if n["status"] == "ok":
            m_net_nfce[i] += val
            m_nfce_count[i] += 1

    monthly_series: list[dict[str, Any]] = []
    for i, m in enumerate(months):
        gross = round(m_items_gross[i], 2)
        prev = round(m_items_gross[i - 1], 2) if i > 0 else None
        mom_diff = round(gross - prev, 2) if prev is not None else None
        mom_pct = round((gross - prev) / prev * 100, 1) if prev and prev > 0 else None
        nfce_cnt = m_nfce_count[i]
        monthly_series.append(
            {
                "month": m,
                "label": month_labels[i],
                "gross_items": gross,
                "net_csv": round(m_net_csv[i], 2),
                "net_nfce": round(m_net_nfce[i], 2),
                "discounts": round(m_discounts[i], 2),
                "item_count": m_items_count[i],
                "note_count": m_notes_count[i],
                "nfce_count": nfce_cnt,
                "ticket_medio": round(gross / nfce_cnt, 2) if nfce_cnt else 0.0,
                "mom_diff": mom_diff,
                "mom_pct": mom_pct,
            }
        )

    # 2. Categorias x Meses & Produtos por Categoria
    cat_monthly: dict[str, list[float]] = defaultdict(lambda: [0.0] * len(months))
    cat_counts: dict[str, int] = defaultdict(int)
    cat_prod_monthly: dict[tuple[str, str], list[float]] = defaultdict(lambda: [0.0] * len(months))
    cat_prod_stats: dict[tuple[str, str], dict[str, Any]] = defaultdict(
        lambda: {"spend": 0.0, "purchases": 0, "qty": 0.0}
    )

    for r in items:
        cat = r["categoria"]
        prod = r["produto_agrupado"]
        i = m_idx[r["mes"]]
        val = float(r["valor_total_item"])
        qty = float(r["quantidade"])
        cat_monthly[cat][i] += val
        cat_counts[cat] += 1
        cat_prod_monthly[(cat, prod)][i] += val
        cat_prod_stats[(cat, prod)]["spend"] += val
        cat_prod_stats[(cat, prod)]["purchases"] += 1
        cat_prod_stats[(cat, prod)]["qty"] += qty

    total_gross = round(sum(m_items_gross), 2)
    sorted_cats = sorted(cat_monthly.items(), key=lambda x: -sum(x[1]))

    categories: list[dict[str, Any]] = []
    for idx, (cat, m_vals_raw) in enumerate(sorted_cats):
        m_vals = [round(v, 2) for v in m_vals_raw]
        cat_total = round(sum(m_vals), 2)
        cat_avg = round(cat_total / len(months), 2)
        max_val = max(m_vals)
        max_i = m_vals.index(max_val)
        active_vals = [v for v in m_vals if v > 0]
        min_active = min(active_vals) if active_vals else 0.0
        stdev = statistics.stdev(m_vals) if len(m_vals) > 1 else 0.0
        cv = round((stdev / cat_avg) * 100, 1) if cat_avg > 0 else 0.0

        # Produtos dentro da categoria
        prods_in_cat: list[dict[str, Any]] = []
        for (c, p), st in cat_prod_stats.items():
            if c != cat:
                continue
            spend = round(st["spend"], 2)
            share = round(spend / cat_total, 4) if cat_total > 0 else 0.0
            prods_in_cat.append(
                {
                    "produto": p,
                    "spend": spend,
                    "share_of_cat": share,
                    "purchases": st["purchases"],
                    "qty": round(st["qty"], 3),
                    "monthly": [round(x, 2) for x in cat_prod_monthly[(c, p)]],
                }
            )
        prods_in_cat.sort(key=lambda x: -x["spend"])
        for rank, p_item in enumerate(prods_in_cat):
            second_share = prods_in_cat[1]["share_of_cat"] if len(prods_in_cat) > 1 else 0.0
            p_item["is_standout"] = bool(
                p_item["share_of_cat"] >= 0.30
                or (rank == 0 and p_item["share_of_cat"] - second_share >= 0.12)
            )

        categories.append(
            {
                "name": cat,
                "color": CATEGORY_COLORS[idx % len(CATEGORY_COLORS)],
                "total": cat_total,
                "share": round(cat_total / total_gross, 4) if total_gross else 0.0,
                "purchases": cat_counts[cat],
                "monthly": m_vals,
                "avg_monthly": cat_avg,
                "max_month": months[max_i],
                "max_label": month_labels[max_i],
                "max_val": max_val,
                "min_active": min_active,
                "peak_ratio": round(max_val / cat_avg, 2) if cat_avg > 0 else 0.0,
                "cv_pct": cv,
                "products": prods_in_cat,
                "leader": prods_in_cat[0] if prods_in_cat else None,
            }
        )

    # 3. Picos por Categoria x Mês (vs média mensal da categoria)
    category_spikes: list[dict[str, Any]] = []
    for c_obj in categories:
        cat = c_obj["name"]
        avg = c_obj["avg_monthly"]
        if avg <= 0:
            continue
        for i, v in enumerate(c_obj["monthly"]):
            ratio = v / avg
            if v >= 120 and ratio >= 1.75:
                drivers = [
                    {
                        "produto": p["produto"],
                        "spend": p["monthly"][i],
                    }
                    for p in c_obj["products"]
                    if p["monthly"][i] > 0
                ]
                drivers.sort(key=lambda x: -x["spend"])
                category_spikes.append(
                    {
                        "month": months[i],
                        "month_label": month_labels[i],
                        "category": cat,
                        "color": c_obj["color"],
                        "value": v,
                        "avg": avg,
                        "excess": round(v - avg, 2),
                        "ratio": round(ratio, 2),
                        "top_drivers": drivers[:3],
                    }
                )
    category_spikes.sort(key=lambda x: -x["excess"])
    category_spikes = category_spikes[:12]

    # 4. Maiores saltos e quedas mês contra mês (com categorias motoras)
    mom_swings: list[dict[str, Any]] = []
    for i in range(1, len(months)):
        cur = m_items_gross[i]
        prev = m_items_gross[i - 1]
        diff = round(cur - prev, 2)
        pct = round((cur - prev) / prev * 100, 1) if prev > 0 else 0.0
        cat_deltas = []
        for c_obj in categories:
            cd = round(c_obj["monthly"][i] - c_obj["monthly"][i - 1], 2)
            cat_deltas.append({"category": c_obj["name"], "delta": cd})
        if diff >= 0:
            cat_deltas.sort(key=lambda x: -x["delta"])
        else:
            cat_deltas.sort(key=lambda x: x["delta"])
        mom_swings.append(
            {
                "month": months[i],
                "month_label": month_labels[i],
                "prev_label": month_labels[i - 1],
                "prev_val": round(prev, 2),
                "cur_val": round(cur, 2),
                "diff": diff,
                "pct": pct,
                "drivers": cat_deltas[:2],
            }
        )
    mom_swings.sort(key=lambda x: -abs(x["diff"]))

    # 5. Maiores compras individuais (Top 8 notas)
    items_by_key: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for r in items:
        items_by_key[r["chave_acesso"]].append(
            {"produto": r["produto_agrupado"], "descricao": r["descricao"], "val": float(r["valor_total_item"])}
        )

    top_receipts: list[dict[str, Any]] = []
    ok_notas = [n for n in notas if n["status"] == "ok"]
    for n in sorted(ok_notas, key=lambda x: -float(x["valor_csv"]))[:8]:
        rec_items = sorted(items_by_key.get(n["chave_acesso"], []), key=lambda x: -x["val"])
        top_receipts.append(
            {
                "data": n["data"],
                "emitente": n["emitente_csv"],
                "numero_nota": n["numero_nota"],
                "qtd_itens": int(n["qtd_itens"]),
                "valor_csv": round(float(n["valor_csv"]), 2),
                "valor_descontos": round(float(n["valor_descontos"]), 2),
                "pagamento": n["formas_pagamento"],
                "top_items": rec_items[:3],
            }
        )

    # 6. Maiores variações reais de preço unitário ao longo de 2026
    sku_obs: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for r in items:
        desc_u = re.sub(r"\s+", " ", r["descricao"]).strip().upper()
        unit_b = normalize_unit(r["unidade"])
        sku_obs[(desc_u, unit_b)].append(
            {
                "data": r["data"],
                "mes": r["mes"],
                "price": float(r["valor_unitario"]),
                "produto": r["produto_agrupado"],
                "categoria": r["categoria"],
            }
        )

    price_variations: list[dict[str, Any]] = []
    for (desc_u, unit_b), obs in sku_obs.items():
        if len(obs) < 4:
            continue
        distinct_months = {o["mes"] for o in obs}
        if len(distinct_months) < 2:
            continue
        obs_sorted = sorted(obs, key=lambda x: x["data"])
        prices = [o["price"] for o in obs_sorted]
        mn, mx = min(prices), max(prices)
        if mn <= 0 or mx / mn < 1.25:
            continue
        # Exclui colisões de embalagens diferentes com mesma descrição truncada no Carrefour
        # (ex.: queijo 150g vs 1kg, sabonete 1un vs pack com 6un)
        if unit_b == "un" and (mx / mn) > 3.0:
            continue

        pct_var = round((mx - mn) / mn * 100, 1)
        price_variations.append(
            {
                "descricao": desc_u,
                "unidade": unit_b,
                "produto": obs_sorted[0]["produto"],
                "categoria": obs_sorted[0]["categoria"],
                "count": len(obs_sorted),
                "min_price": round(mn, 2),
                "max_price": round(mx, 2),
                "avg_price": round(statistics.mean(prices), 2),
                "pct_var": pct_var,
                "first_price": round(prices[0], 2),
                "last_price": round(prices[-1], 2),
                "history": [{"data": o["data"], "price": round(o["price"], 2)} for o in obs_sorted],
            }
        )
    price_variations.sort(key=lambda x: -x["pct_var"])
    price_variations = price_variations[:20]

    # 7. Todos os 142 produtos agrupados com série mensal para sparkline
    all_products: list[dict[str, Any]] = []
    for p in prod_rows:
        cat = p["categoria"]
        prod = p["produto_agrupado"]
        all_products.append(
            {
                "categoria": cat,
                "produto": prod,
                "qtd_compras": int(p["qtd_compras"]),
                "qtd_total_unidades": float(p["qtd_total_unidades"]),
                "valor_total_gasto": round(float(p["valor_total_gasto"]), 2),
                "percentual": round(float(p["percentual_do_total"]) * 100, 2),
                "preco_medio": round(float(p["preco_medio_por_compra"]), 2),
                "qtd_descricoes": int(p["qtd_descricoes_unicas"]),
                "descricoes": p["descricoes_agrupadas"],
                "monthly": [round(x, 2) for x in cat_prod_monthly[(cat, prod)]],
            }
        )

    # KPIs gerais
    peak_m = max(monthly_series, key=lambda x: x["gross_items"])
    low_m = min(monthly_series, key=lambda x: x["gross_items"])
    total_net_csv = round(sum(float(n["valor_csv"]) for n in notas), 2)
    total_net_nfce = round(sum(float(n["valor_csv"]) for n in ok_notas), 2)
    total_discounts = round(sum(float(n["valor_descontos"]) for n in ok_notas), 2)
    pending_mod55 = [n for n in notas if n["status"] == "requer_govbr_nfe_mod55"]
    pending_mod55_val = round(sum(float(n["valor_csv"]) for n in pending_mod55), 2)
    failed_nfce = [n for n in notas if n["status"] not in ("ok", "requer_govbr_nfe_mod55")]
    failed_nfce_val = round(sum(float(n["valor_csv"]) for n in failed_nfce), 2)

    return {
        "kpis": {
            "total_gross_items": total_gross,
            "total_net_nfce": total_net_nfce,
            "total_net_csv": total_net_csv,
            "total_discounts": total_discounts,
            "avg_monthly_gross": round(total_gross / len(months), 2),
            "avg_monthly_net_csv": round(total_net_csv / len(months), 2),
            "total_items": len(items),
            "total_notes_csv": len(notas),
            "nfce_extracted": len(ok_notas),
            "pending_mod55_count": len(pending_mod55),
            "pending_mod55_val": pending_mod55_val,
            "failed_nfce_count": len(failed_nfce),
            "failed_nfce_val": failed_nfce_val,
            "peak_month": peak_m,
            "low_month": low_m,
            "total_categories": len(categories),
            "total_grouped_products": len(all_products),
        },
        "months": months,
        "month_labels": month_labels,
        "monthly_series": monthly_series,
        "categories": categories,
        "category_spikes": category_spikes,
        "mom_swings": mom_swings,
        "top_receipts": top_receipts,
        "price_variations": price_variations,
        "all_products": all_products,
    }


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Análise Temporal de Compras 2026 — Notas Fiscais RS</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.7/dist/chart.umd.min.js"></script>
  <style>
    :root {
      --bg: #f8fafc;
      --surface: #ffffff;
      --surface-alt: #f1f5f9;
      --border: #e2e8f0;
      --text: #0f172a;
      --muted: #64748b;
      --accent: #2563eb;
      --accent-soft: #dbeafe;
      --green: #059669;
      --green-soft: #d1fae5;
      --red: #dc2626;
      --red-soft: #fee2e2;
      --amber: #d97706;
      --amber-soft: #fef3c7;
      --radius: 12px;
      --shadow: 0 1px 3px rgba(15, 23, 42, 0.06), 0 1px 2px rgba(15, 23, 42, 0.04);
    }
    * { box-sizing: border-box; }
    html { scroll-behavior: smooth; }
    body {
      margin: 0;
      font-family: 'Inter', 'Segoe UI', system-ui, -apple-system, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
      font-size: 14px;
    }
    .topbar {
      position: sticky;
      top: 0;
      z-index: 50;
      background: rgba(255, 255, 255, 0.94);
      backdrop-filter: blur(8px);
      border-bottom: 1px solid var(--border);
      padding: 12px 24px;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
    }
    .brand { display: flex; align-items: center; gap: 10px; }
    .brand-dot {
      width: 12px; height: 12px; border-radius: 50%;
      background: linear-gradient(135deg, #2563eb, #0d9488);
    }
    .brand h1 { font-size: 16px; margin: 0; font-weight: 700; }
    .brand span { font-size: 12px; color: var(--muted); }
    .nav { display: flex; flex-wrap: wrap; gap: 6px; }
    .nav a {
      text-decoration: none;
      color: var(--muted);
      font-weight: 500;
      font-size: 12.5px;
      padding: 6px 10px;
      border-radius: 8px;
      transition: all 0.15s;
    }
    .nav a:hover { background: var(--surface-alt); color: var(--text); }

    .container { max-width: 1380px; margin: 0 auto; padding: 24px; }
    section { margin-bottom: 36px; scroll-margin-top: 72px; }
    .section-head {
      display: flex;
      flex-wrap: wrap;
      align-items: flex-end;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 16px;
    }
    .section-head h2 { margin: 0; font-size: 20px; font-weight: 700; }
    .section-head p { margin: 4px 0 0; color: var(--muted); font-size: 13px; }

    .info-banner {
      background: #eff6ff;
      border: 1px solid #bfdbfe;
      color: #1e3a8a;
      border-radius: var(--radius);
      padding: 11px 16px;
      font-size: 13px;
      margin-bottom: 20px;
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      align-items: center;
      justify-content: space-between;
    }

    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(200px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }
    .kpi-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 16px;
      box-shadow: var(--shadow);
    }
    .kpi-label { font-size: 12px; color: var(--muted); font-weight: 500; }
    .kpi-value { font-size: 22px; font-weight: 700; margin: 6px 0 2px; font-variant-numeric: tabular-nums; }
    .kpi-sub { font-size: 12px; color: var(--muted); }

    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 18px;
      box-shadow: var(--shadow);
    }
    .card-title { font-size: 15px; font-weight: 700; margin: 0 0 4px; }
    .card-sub { font-size: 12.5px; color: var(--muted); margin: 0 0 14px; }

    .btn-group { display: flex; flex-wrap: wrap; gap: 6px; }
    .btn {
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--text);
      padding: 6px 12px;
      border-radius: 8px;
      font-size: 12.5px;
      font-weight: 500;
      cursor: pointer;
      transition: all 0.15s;
    }
    .btn:hover { background: var(--surface-alt); }
    .btn.active {
      background: var(--accent);
      color: #ffffff;
      border-color: var(--accent);
    }

    .chart-box { position: relative; height: 340px; width: 100%; }
    .chart-box-sm { position: relative; height: 270px; width: 100%; }

    .mom-strip {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(105px, 1fr));
      gap: 8px;
      margin-top: 16px;
    }
    .mom-pill {
      background: var(--surface-alt);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 8px 10px;
      text-align: center;
    }
    .mom-pill .m-name { font-size: 11.5px; font-weight: 600; color: var(--muted); }
    .mom-pill .m-val { font-size: 13px; font-weight: 700; margin: 2px 0; font-variant-numeric: tabular-nums; }
    .mom-pill .m-delta { font-size: 11px; font-weight: 600; padding: 1px 6px; border-radius: 99px; display: inline-block; }
    .delta-up { background: var(--red-soft); color: var(--red); }
    .delta-down { background: var(--green-soft); color: var(--green); }
    .delta-flat { background: #e2e8f0; color: #475569; }

    .cat-filter-bar { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 14px; align-items: center; }
    .cat-pill {
      display: inline-flex; align-items: center; gap: 6px;
      border: 1px solid var(--border);
      background: var(--surface);
      padding: 5px 10px;
      border-radius: 999px;
      font-size: 12px;
      cursor: pointer;
      user-select: none;
      opacity: 0.52;
      transition: all 0.15s;
    }
    .cat-pill.active { opacity: 1; font-weight: 600; border-color: #94a3b8; background: #f8fafc; }
    .cat-swatch { width: 9px; height: 9px; border-radius: 50%; display: inline-block; }

    .table-wrap { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; font-size: 12.5px; font-variant-numeric: tabular-nums; }
    th, td { padding: 8px 10px; border-bottom: 1px solid var(--border); text-align: left; }
    th {
      background: var(--surface-alt);
      font-weight: 600;
      color: #334155;
      white-space: nowrap;
      position: sticky;
      top: 0;
    }
    th.num, td.num { text-align: right; }
    tbody tr:hover td { background: #f8fafc; }
    tr.clickable { cursor: pointer; }
    tr.selected-row td { outline: 1px solid var(--accent); background: #eff6ff !important; }

    .heat-cell {
      text-align: right;
      border-radius: 4px;
      font-size: 12px;
      white-space: nowrap;
    }
    .badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 600;
    }
    .badge-amber { background: var(--amber-soft); color: #92400e; }
    .badge-blue { background: var(--accent-soft); color: #1e40af; }
    .badge-red { background: var(--red-soft); color: #991b1b; }
    .badge-green { background: var(--green-soft); color: #065f46; }

    .cat-cards-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(290px, 1fr));
      gap: 14px;
      margin-bottom: 20px;
    }
    .cat-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 15px;
      box-shadow: var(--shadow);
      cursor: pointer;
      transition: transform 0.12s, border-color 0.12s;
    }
    .cat-card:hover { transform: translateY(-2px); border-color: #94a3b8; }
    .cat-card.selected { border: 2px solid var(--accent); background: #f8fbff; }
    .cat-card-top { display: flex; justify-content: space-between; align-items: flex-start; gap: 8px; margin-bottom: 8px; }
    .cat-card-title { font-weight: 700; font-size: 14px; display: flex; align-items: center; gap: 7px; }
    .cat-card-val { font-weight: 700; font-size: 15px; white-space: nowrap; }
    .mini-stack {
      height: 8px; border-radius: 999px; background: var(--surface-alt);
      overflow: hidden; display: flex; margin: 10px 0;
    }
    .cat-top-list { list-style: none; padding: 0; margin: 0; font-size: 12px; }
    .cat-top-list li { display: flex; justify-content: space-between; padding: 2px 0; color: #334155; }

    .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(380px, 1fr)); gap: 16px; }
    .spike-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(310px, 1fr)); gap: 12px; }
    .spike-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-left: 4px solid var(--amber);
      border-radius: 10px;
      padding: 13px 15px;
      box-shadow: var(--shadow);
    }
    .spike-head { display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 6px; }
    .spike-drivers { font-size: 12px; color: #475569; margin-top: 6px; }

    .controls-row {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
      margin-bottom: 14px;
    }
    input[type="search"], select {
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--text);
      padding: 7px 11px;
      border-radius: 8px;
      font-size: 13px;
    }
    input[type="search"] { min-width: 260px; flex: 1; max-width: 420px; }

    .footnote { font-size: 12px; color: var(--muted); margin-top: 10px; }
    th.sortable { cursor: pointer; }
    th.sortable:hover { background: #e2e8f0; }

    @media (max-width: 720px) {
      .container { padding: 14px; }
      .grid-2 { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <header class="topbar">
    <div class="brand">
      <div class="brand-dot"></div>
      <div>
        <h1>Análise Temporal de Compras 2026</h1>
        <span>Jan–Nov 2026 · SEFAZ RS / Nota Fiscal Gaúcha</span>
      </div>
    </div>
    <nav class="nav">
      <a href="#visao-geral">Visão Geral</a>
      <a href="#por-categoria">Por Categoria</a>
      <a href="#destaques">Destaques</a>
      <a href="#variacoes">Grandes Variações</a>
      <a href="#precos">Preços Unitários</a>
      <a href="#produtos">Todos os Produtos</a>
    </nav>
  </header>

  <main class="container">
    <div id="offline-warn" class="info-banner" style="display:none; background:#fef3c7; border-color:#fcd34d; color:#92400e;">
      <span>Chart.js não pôde ser carregado (modo offline). Todos os quadros, matrizes de calor, sparklines e rankings continuam funcionando normalmente.</span>
    </div>

    <div class="info-banner" id="coverage-banner"></div>

    <!-- 1. VISÃO GERAL -->
    <section id="visao-geral">
      <div class="section-head">
        <div>
          <h2>1. Visão Geral e Evolução Mensal (Jan–Nov 2026)</h2>
          <p>Comportamento do gasto ao longo dos 11 meses, descontos obtidos e variação mês a mês.</p>
        </div>
        <div class="btn-group" id="main-chart-modes">
          <button class="btn active" data-mode="gross">Bruto dos Itens + Descontos</button>
          <button class="btn" data-mode="net">Total Líquido CSV (122 notas)</button>
          <button class="btn" data-mode="volume">Qtd de Itens e Notas</button>
        </div>
      </div>

      <div class="kpi-grid" id="kpi-grid"></div>

      <div class="card">
        <div class="chart-box"><canvas id="mainMonthlyChart"></canvas></div>
        <div class="mom-strip" id="mom-strip"></div>
      </div>
    </section>

    <!-- 2. ANÁLISE TEMPORAL POR CATEGORIA -->
    <section id="por-categoria">
      <div class="section-head">
        <div>
          <h2>2. Análise Temporal por Categoria de Produtos</h2>
          <p>Evolução das 13 categorias mês a mês. Clique nas categorias ou em qualquer linha da matriz para investigar.</p>
        </div>
        <div class="btn-group" id="cat-chart-type">
          <button class="btn active" data-type="bar">Barras Empilhadas</button>
          <button class="btn" data-type="line">Linhas Comparativas</button>
        </div>
      </div>

      <div class="card" style="margin-bottom:16px;">
        <div class="cat-filter-bar" id="cat-filter-bar"></div>
        <div class="chart-box"><canvas id="categoryMonthlyChart"></canvas></div>
      </div>

      <div class="card">
        <h3 class="card-title">Matriz Categoria × Mês (Mapa de Calor)</h3>
        <p class="card-sub">A intensidade da cor destaca os meses de pico dentro de cada categoria. Clique em uma categoria para abrir o detalhamento abaixo.</p>
        <div class="table-wrap" id="heatmap-container"></div>
      </div>
    </section>

    <!-- 3. DESTAQUES DENTRO DE CADA CATEGORIA -->
    <section id="destaques">
      <div class="section-head">
        <div>
          <h2>3. Produtos que se Destacam por Categoria</h2>
          <p>Líderes de gasto em cada categoria e painel interativo de detalhamento por produto.</p>
        </div>
      </div>

      <div class="cat-cards-grid" id="cat-cards-grid"></div>

      <div class="card" id="drilldown-panel">
        <div class="section-head" style="margin-bottom:12px;">
          <div>
            <h3 class="card-title" id="drill-title">Detalhamento da Categoria</h3>
            <p class="card-sub" id="drill-sub" style="margin-bottom:0;"></p>
          </div>
          <select id="drill-select"></select>
        </div>
        <div class="grid-2" style="margin-bottom:16px;">
          <div><div class="chart-box-sm"><canvas id="drillBarChart"></canvas></div></div>
          <div><div class="chart-box-sm"><canvas id="drillLineChart"></canvas></div></div>
        </div>
        <div class="table-wrap" id="drill-table-wrap"></div>
      </div>
    </section>

    <!-- 4. GRANDES VARIAÇÕES -->
    <section id="variacoes">
      <div class="section-head">
        <div>
          <h2>4. Grandes Variações e Anomalias em 2026</h2>
          <p>Picos de categoria acima da média, maiores saltos mês a mês e compras individuais fora da curva.</p>
        </div>
      </div>

      <div class="card" style="margin-bottom:16px;">
        <h3 class="card-title">Maiores Picos por Categoria vs Média Mensal (≥ 1,75× a média)</h3>
        <p class="card-sub">Mostra exatamente quais produtos explicam cada explosão de gasto em um determinado mês.</p>
        <div class="spike-grid" id="spike-grid"></div>
      </div>

      <div class="grid-2">
        <div class="card">
          <h3 class="card-title">Maiores Saltos e Quedas Mês contra Mês</h3>
          <p class="card-sub">Oscilações totais mais fortes entre meses consecutivos e as categorias que puxaram a mudança.</p>
          <div class="table-wrap" id="mom-swings-wrap"></div>
        </div>
        <div class="card">
          <h3 class="card-title">Top 8 Maiores Compras Individuais</h3>
          <p class="card-sub">Notas fiscais de maior valor líquido e seus principais itens.</p>
          <div class="table-wrap" id="top-receipts-wrap"></div>
        </div>
      </div>
    </section>

    <!-- 5. VARIAÇÕES DE PREÇO UNITÁRIO -->
    <section id="precos">
      <div class="section-head">
        <div>
          <h2>5. Grandes Variações de Preço Unitário em 2026</h2>
          <p>Produtos recorrentes (≥ 4 compras em ≥ 2 meses) com maior amplitude entre menor e maior preço unitário pago.</p>
        </div>
      </div>

      <div class="grid-2">
        <div class="card">
          <div class="controls-row">
            <label for="price-select" style="font-weight:600; font-size:13px;">Curva de preço:</label>
            <select id="price-select" style="flex:1;"></select>
          </div>
          <div class="chart-box-sm"><canvas id="priceHistoryChart"></canvas></div>
          <p class="footnote">
            Nota metodológica: itens vendidos por <code>un</code> cuja descrição truncada mistura embalagens distintas (ex.: <em>QUEIJO MUSSARELA FAT</em> fracionado 150g vs bandeja 1kg, ou <em>SAB BARRA ANTIBAC RE</em> unitário vs pack múltiplo) foram filtrados do ranking de inflação para evitar falsos picos.
          </p>
        </div>
        <div class="card">
          <h3 class="card-title">Ranking de Oscilação de Preço (clique para ver o gráfico)</h3>
          <div class="table-wrap" style="max-height:360px; overflow-y:auto;" id="price-table-wrap"></div>
        </div>
      </div>
    </section>

    <!-- 6. EXPLORADOR COMPLETO -->
    <section id="produtos">
      <div class="section-head">
        <div>
          <h2>6. Explorador Completo dos 142 Produtos Agrupados</h2>
          <p>Busque, filtre por categoria e ordene por gasto, frequência ou tendência mensal.</p>
        </div>
      </div>

      <div class="card">
        <div class="controls-row">
          <input type="search" id="prod-search" placeholder="Buscar produto ou descrição original (ex.: queijo, coca, café)..." />
          <select id="prod-cat-filter"><option value="">Todas as categorias (13)</option></select>
          <span id="prod-count-badge" class="badge badge-blue"></span>
        </div>
        <div class="table-wrap" style="max-height:520px; overflow-y:auto;" id="all-products-wrap"></div>
      </div>
    </section>
  </main>

  <script>
    const DATA = __PAYLOAD_JSON__;

    const brl = (v) => Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
    const pct = (v) => Number(v || 0).toFixed(1).replace('.', ',') + '%';
    const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[c]));

    const hasChart = typeof Chart !== 'undefined';
    if (!hasChart) {
      document.getElementById('offline-warn').style.display = 'flex';
    }

    // Banner de cobertura
    const k = DATA.kpis;
    document.getElementById('coverage-banner').innerHTML = `
      <div><strong>Cobertura dos dados:</strong> ${k.nfce_extracted} NFC-e detalhadas (${k.total_items.toLocaleString('pt-BR')} itens, ${k.total_grouped_products} produtos agrupados em ${k.total_categories} categorias).</div>
      <div>${k.pending_mod55_count} NF-e mod. 55 (gov.br/hCaptcha): ${brl(k.pending_mod55_val)} · ${k.failed_nfce_count} NFC-e indisponível na SEFAZ: ${brl(k.failed_nfce_val)}.</div>
    `;

    // 1. KPIs
    const kpis = [
      { label: 'Total Bruto dos Itens (NFC-e)', value: brl(k.total_gross_items), sub: `${k.total_items.toLocaleString('pt-BR')} itens em ${k.nfce_extracted} notas` },
      { label: 'Total Líquido (CSV 122 notas)', value: brl(k.total_net_csv), sub: `NFC-e: ${brl(k.total_net_nfce)} + Mod.55: ${brl(k.pending_mod55_val)} + Indisp.: ${brl(k.failed_nfce_val)}` },
      { label: 'Descontos Obtidos (NFC-e)', value: brl(k.total_discounts), sub: `${pct((k.total_discounts / k.total_gross_items) * 100)} sobre o bruto` },
      { label: 'Média Mensal (Bruto Itens)', value: brl(k.avg_monthly_gross), sub: `Líquido CSV médio: ${brl(k.avg_monthly_net_csv)}/mês` },
      { label: `Mês Pico (${k.peak_month.label})`, value: brl(k.peak_month.gross_items), sub: `${k.peak_month.item_count} itens em ${k.peak_month.nfce_count} NFC-e` },
      { label: `Menor Mês (${k.low_month.label})`, value: brl(k.low_month.gross_items), sub: `${k.low_month.item_count} itens em ${k.low_month.nfce_count} NFC-e` },
    ];
    document.getElementById('kpi-grid').innerHTML = kpis.map(item => `
      <div class="kpi-card">
        <div class="kpi-label">${esc(item.label)}</div>
        <div class="kpi-value">${esc(item.value)}</div>
        <div class="kpi-sub">${esc(item.sub)}</div>
      </div>
    `).join('');

    // MoM Strip
    document.getElementById('mom-strip').innerHTML = DATA.monthly_series.map(m => {
      let badge = '<span class="m-delta delta-flat">Base</span>';
      if (m.mom_pct !== null) {
        const cls = m.mom_pct >= 0 ? 'delta-up' : 'delta-down';
        const sign = m.mom_pct >= 0 ? '+' : '';
        badge = `<span class="m-delta ${cls}">${sign}${pct(m.mom_pct)}</span>`;
      }
      return `
        <div class="mom-pill">
          <div class="m-name">${esc(m.label)}</div>
          <div class="m-val">${brl(m.gross_items)}</div>
          ${badge}
        </div>
      `;
    }).join('');

    // Gráfico principal mensal
    let mainChart = null;
    function renderMainChart(mode) {
      if (!hasChart) return;
      if (mainChart) mainChart.destroy();
      const ctx = document.getElementById('mainMonthlyChart');
      const labels = DATA.month_labels;
      let datasets = [];
      let scales = { y: { beginAtZero: true, ticks: { callback: (v) => 'R$ ' + v.toLocaleString('pt-BR') } } };

      if (mode === 'gross') {
        datasets = [
          {
            type: 'bar',
            label: 'Bruto dos Itens (R$)',
            data: DATA.monthly_series.map(m => m.gross_items),
            backgroundColor: 'rgba(37, 99, 235, 0.85)',
            borderRadius: 6,
          },
          {
            type: 'bar',
            label: 'Descontos (R$)',
            data: DATA.monthly_series.map(m => m.discounts),
            backgroundColor: 'rgba(5, 150, 105, 0.85)',
            borderRadius: 6,
          },
          {
            type: 'line',
            label: 'Média Mensal (R$)',
            data: labels.map(() => DATA.kpis.avg_monthly_gross),
            borderColor: '#64748b',
            borderDash: [6, 5],
            pointRadius: 0,
            borderWidth: 2,
          }
        ];
      } else if (mode === 'net') {
        datasets = [
          {
            type: 'bar',
            label: 'Total Líquido CSV (122 notas)',
            data: DATA.monthly_series.map(m => m.net_csv),
            backgroundColor: 'rgba(13, 148, 136, 0.85)',
            borderRadius: 6,
          },
          {
            type: 'line',
            label: 'Apenas NFC-e Líquido',
            data: DATA.monthly_series.map(m => m.net_nfce),
            borderColor: '#2563eb',
            backgroundColor: '#2563eb',
            tension: 0.25,
            borderWidth: 2.5,
          }
        ];
      } else {
        datasets = [
          {
            type: 'bar',
            label: 'Qtd de Itens Comprados',
            data: DATA.monthly_series.map(m => m.item_count),
            backgroundColor: 'rgba(124, 58, 237, 0.8)',
            borderRadius: 6,
            yAxisID: 'y',
          },
          {
            type: 'line',
            label: 'Qtd de Notas (CSV)',
            data: DATA.monthly_series.map(m => m.note_count),
            borderColor: '#ea580c',
            backgroundColor: '#ea580c',
            tension: 0.25,
            borderWidth: 2.5,
            yAxisID: 'y1',
          }
        ];
        scales = {
          y: { beginAtZero: true, position: 'left', title: { display: true, text: 'Itens' } },
          y1: { beginAtZero: true, position: 'right', grid: { drawOnChartArea: false }, title: { display: true, text: 'Notas' } }
        };
      }

      mainChart = new Chart(ctx, {
        data: { labels, datasets },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          interaction: { mode: 'index', intersect: false },
          plugins: {
            tooltip: {
              callbacks: {
                label: (ctx) => mode === 'volume'
                  ? `${ctx.dataset.label}: ${ctx.parsed.y}`
                  : `${ctx.dataset.label}: ${brl(ctx.parsed.y)}`
              }
            }
          },
          scales
        }
      });
    }
    renderMainChart('gross');

    document.getElementById('main-chart-modes').addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-mode]');
      if (!btn) return;
      document.querySelectorAll('#main-chart-modes .btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      renderMainChart(btn.dataset.mode);
    });

    // 2. Evolução por Categoria + Heatmap
    let activeCats = new Set(DATA.categories.slice(0, 6).map(c => c.name));
    let catChartType = 'bar';
    let catChart = null;

    function renderCatFilterBar() {
      const bar = document.getElementById('cat-filter-bar');
      bar.innerHTML = `
        <button class="btn" id="btn-cat-top6" style="padding:4px 9px; font-size:11.5px;">Top 6</button>
        <button class="btn" id="btn-cat-all" style="padding:4px 9px; font-size:11.5px;">Todas (13)</button>
        <button class="btn" id="btn-cat-none" style="padding:4px 9px; font-size:11.5px;">Limpar</button>
        ${DATA.categories.map(c => `
          <span class="cat-pill ${activeCats.has(c.name) ? 'active' : ''}" data-cat="${esc(c.name)}">
            <span class="cat-swatch" style="background:${c.color}"></span>${esc(c.name)}
          </span>
        `).join('')}
      `;
    }

    function renderCategoryMonthlyChart() {
      if (!hasChart) return;
      if (catChart) catChart.destroy();
      const ctx = document.getElementById('categoryMonthlyChart');
      const selected = DATA.categories.filter(c => activeCats.has(c.name));
      const isBar = catChartType === 'bar';

      catChart = new Chart(ctx, {
        type: catChartType,
        data: {
          labels: DATA.month_labels,
          datasets: selected.map(c => ({
            label: c.name,
            data: c.monthly,
            backgroundColor: isBar ? c.color : c.color + '22',
            borderColor: c.color,
            borderWidth: isBar ? 0 : 2.5,
            tension: 0.25,
            fill: false,
          }))
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          interaction: { mode: 'index', intersect: false },
          plugins: {
            tooltip: {
              callbacks: {
                label: (ctx) => `${ctx.dataset.label}: ${brl(ctx.parsed.y)}`
              }
            }
          },
          scales: {
            x: { stacked: isBar },
            y: {
              stacked: isBar,
              beginAtZero: true,
              ticks: { callback: (v) => 'R$ ' + v.toLocaleString('pt-BR') }
            }
          }
        }
      });
    }

    renderCatFilterBar();
    renderCategoryMonthlyChart();

    document.getElementById('cat-filter-bar').addEventListener('click', (e) => {
      if (e.target.id === 'btn-cat-top6') {
        activeCats = new Set(DATA.categories.slice(0, 6).map(c => c.name));
      } else if (e.target.id === 'btn-cat-all') {
        activeCats = new Set(DATA.categories.map(c => c.name));
      } else if (e.target.id === 'btn-cat-none') {
        activeCats = new Set();
      } else {
        const pill = e.target.closest('.cat-pill');
        if (!pill) return;
        const name = pill.dataset.cat;
        if (activeCats.has(name)) activeCats.delete(name);
        else activeCats.add(name);
      }
      renderCatFilterBar();
      renderCategoryMonthlyChart();
    });

    document.getElementById('cat-chart-type').addEventListener('click', (e) => {
      const btn = e.target.closest('button[data-type]');
      if (!btn) return;
      document.querySelectorAll('#cat-chart-type .btn').forEach(b => b.classList.remove('active'));
      btn.classList.add('active');
      catChartType = btn.dataset.type;
      renderCategoryMonthlyChart();
    });

    function hexToRgb(hex) {
      const h = hex.replace('#', '');
      return [parseInt(h.slice(0,2),16), parseInt(h.slice(2,4),16), parseInt(h.slice(4,6),16)];
    }

    function renderHeatmap(selectedCat) {
      const html = `
        <table>
          <thead>
            <tr>
              <th>Categoria</th>
              ${DATA.month_labels.map(l => `<th class="num">${esc(l)}</th>`).join('')}
              <th class="num">Total</th>
              <th class="num">Média/Mês</th>
              <th class="num">Pico/Média</th>
            </tr>
          </thead>
          <tbody>
            ${DATA.categories.map(c => {
              const [r, g, b] = hexToRgb(c.color);
              const maxV = c.max_val || 1;
              return `
                <tr class="clickable ${c.name === selectedCat ? 'selected-row' : ''}" data-cat="${esc(c.name)}">
                  <td><span class="cat-swatch" style="background:${c.color}; margin-right:6px;"></span><strong>${esc(c.name)}</strong></td>
                  ${c.monthly.map(v => {
                    const alpha = v > 0 ? Math.min(0.62, 0.08 + (v / maxV) * 0.54) : 0;
                    const bg = v > 0 ? `rgba(${r},${g},${b},${alpha.toFixed(2)})` : 'transparent';
                    return `<td class="heat-cell" style="background:${bg}; color:${v === 0 ? '#94a3b8' : '#0f172a'}">${v > 0 ? brl(v) : '—'}</td>`;
                  }).join('')}
                  <td class="num"><strong>${brl(c.total)}</strong></td>
                  <td class="num">${brl(c.avg_monthly)}</td>
                  <td class="num"><span class="badge ${c.peak_ratio >= 2 ? 'badge-amber' : 'badge-blue'}">${c.peak_ratio.toFixed(1).replace('.', ',')}×</span></td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      `;
      document.getElementById('heatmap-container').innerHTML = html;
    }

    // 3. Destaques e Drill-down por categoria
    let selectedCategory = DATA.categories[0].name;
    let drillBarChart = null;
    let drillLineChart = null;

    function renderCategoryCards() {
      document.getElementById('cat-cards-grid').innerHTML = DATA.categories.map(c => {
        const top3 = c.products.slice(0, 3);
        const restShare = Math.max(0, 1 - top3.reduce((s, p) => s + p.share_of_cat, 0));
        const shades = [c.color, c.color + 'aa', c.color + '55'];
        const leader = c.leader;
        return `
          <div class="cat-card ${c.name === selectedCategory ? 'selected' : ''}" data-cat="${esc(c.name)}">
            <div class="cat-card-top">
              <div class="cat-card-title">
                <span class="cat-swatch" style="background:${c.color}"></span>
                ${esc(c.name)}
              </div>
              <div class="cat-card-val">${brl(c.total)}</div>
            </div>
            <div style="display:flex; justify-content:space-between; align-items:center; font-size:12px; color:var(--muted);">
              <span>${pct(c.share * 100)} do total · ${c.products.length} produtos</span>
              ${leader ? `<span class="badge ${leader.is_standout ? 'badge-amber' : 'badge-blue'}">Líder: ${esc(leader.produto)} (${pct(leader.share_of_cat * 100)})</span>` : ''}
            </div>
            <div class="mini-stack">
              ${top3.map((p, idx) => `<div style="width:${(p.share_of_cat * 100).toFixed(1)}%; background:${shades[idx]};"></div>`).join('')}
              ${restShare > 0 ? `<div style="width:${(restShare * 100).toFixed(1)}%; background:#cbd5e1;"></div>` : ''}
            </div>
            <ul class="cat-top-list">
              ${top3.map((p, idx) => `
                <li>
                  <span>${idx + 1}. ${esc(p.produto)}</span>
                  <span><strong>${brl(p.spend)}</strong> (${pct(p.share_of_cat * 100)})</span>
                </li>
              `).join('')}
            </ul>
          </div>
        `;
      }).join('');
    }

    function selectCategory(catName, scrollToPanel = false) {
      selectedCategory = catName;
      document.getElementById('drill-select').value = catName;
      renderHeatmap(catName);
      renderCategoryCards();

      const c = DATA.categories.find(x => x.name === catName);
      if (!c) return;
      document.getElementById('drill-title').textContent = `Detalhamento: ${c.name}`;
      document.getElementById('drill-sub').textContent =
        `Total ${brl(c.total)} (${pct(c.share * 100)} do gasto) · Média ${brl(c.avg_monthly)}/mês · Pico em ${c.max_label} (${brl(c.max_val)})`;

      if (hasChart) {
        if (drillBarChart) drillBarChart.destroy();
        if (drillLineChart) drillLineChart.destroy();

        const topProds = c.products.slice(0, 10);
        drillBarChart = new Chart(document.getElementById('drillBarChart'), {
          type: 'bar',
          data: {
            labels: topProds.map(p => p.produto),
            datasets: [{
              label: 'Gasto Total (R$)',
              data: topProds.map(p => p.spend),
              backgroundColor: c.color,
              borderRadius: 5,
            }]
          },
          options: {
            indexAxis: 'y',
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              legend: { display: false },
              title: { display: true, text: 'Top Produtos na Categoria' },
              tooltip: { callbacks: { label: (ctx) => brl(ctx.parsed.x) } }
            },
            scales: { x: { beginAtZero: true, ticks: { callback: v => 'R$ ' + v } } }
          }
        });

        drillLineChart = new Chart(document.getElementById('drillLineChart'), {
          type: 'line',
          data: {
            labels: DATA.month_labels,
            datasets: [
              {
                label: c.name,
                data: c.monthly,
                borderColor: c.color,
                backgroundColor: c.color + '25',
                fill: true,
                tension: 0.25,
                borderWidth: 2.5,
              },
              {
                label: 'Média Mensal',
                data: DATA.month_labels.map(() => c.avg_monthly),
                borderColor: '#64748b',
                borderDash: [5, 5],
                pointRadius: 0,
                borderWidth: 1.8,
              }
            ]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              title: { display: true, text: 'Evolução Mensal da Categoria' },
              tooltip: { callbacks: { label: (ctx) => `${ctx.dataset.label}: ${brl(ctx.parsed.y)}` } }
            },
            scales: { y: { beginAtZero: true, ticks: { callback: v => 'R$ ' + v } } }
          }
        });
      }

      document.getElementById('drill-table-wrap').innerHTML = `
        <table>
          <thead>
            <tr>
              <th>Produto Agrupado</th>
              <th class="num">Compras</th>
              <th class="num">Qtd Unid./Kg</th>
              <th class="num">Gasto Total</th>
              <th class="num">% na Categoria</th>
              <th>Destaque</th>
            </tr>
          </thead>
          <tbody>
            ${c.products.map(p => `
              <tr>
                <td><strong>${esc(p.produto)}</strong></td>
                <td class="num">${p.purchases}</td>
                <td class="num">${Number(p.qty).toLocaleString('pt-BR')}</td>
                <td class="num"><strong>${brl(p.spend)}</strong></td>
                <td class="num">${pct(p.share_of_cat * 100)}</td>
                <td>${p.is_standout ? '<span class="badge badge-amber">Líder dominante</span>' : '—'}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      `;

      if (scrollToPanel) {
        document.getElementById('drilldown-panel').scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
    }

    const drillSel = document.getElementById('drill-select');
    drillSel.innerHTML = DATA.categories.map(c => `<option value="${esc(c.name)}">${esc(c.name)}</option>`).join('');
    drillSel.addEventListener('change', (e) => selectCategory(e.target.value, false));

    document.getElementById('cat-cards-grid').addEventListener('click', (e) => {
      const card = e.target.closest('.cat-card');
      if (card) selectCategory(card.dataset.cat, true);
    });
    document.getElementById('heatmap-container').addEventListener('click', (e) => {
      const row = e.target.closest('tr[data-cat]');
      if (row) selectCategory(row.dataset.cat, true);
    });

    selectCategory(selectedCategory, false);

    // 4. Grandes variações
    document.getElementById('spike-grid').innerHTML = DATA.category_spikes.map(s => `
      <div class="spike-card" style="border-left-color:${s.color}">
        <div class="spike-head">
          <strong>${esc(s.category)} · ${esc(s.month_label)}</strong>
          <span class="badge badge-amber">${s.ratio.toFixed(1).replace('.', ',')}× a média</span>
        </div>
        <div style="font-size:13px;">
          Gasto de <strong>${brl(s.value)}</strong> vs média de ${brl(s.avg)}
          <span style="color:var(--red); font-weight:600;">(+${brl(s.excess)})</span>
        </div>
        <div class="spike-drivers">
          <strong>O que puxou:</strong> ${s.top_drivers.map(d => `${esc(d.produto)} (${brl(d.spend)})`).join(' · ')}
        </div>
      </div>
    `).join('');

    document.getElementById('mom-swings-wrap').innerHTML = `
      <table>
        <thead>
          <tr>
            <th>Transição</th>
            <th class="num">Anterior → Atual</th>
            <th class="num">Variação</th>
            <th>Principais Motores</th>
          </tr>
        </thead>
        <tbody>
          ${DATA.mom_swings.map(sw => {
            const cls = sw.diff >= 0 ? 'badge-red' : 'badge-green';
            const sign = sw.diff >= 0 ? '+' : '';
            return `
              <tr>
                <td><strong>${esc(sw.prev_label)} → ${esc(sw.month_label)}</strong></td>
                <td class="num">${brl(sw.prev_val)} → ${brl(sw.cur_val)}</td>
                <td class="num"><span class="badge ${cls}">${sign}${pct(sw.pct)} (${sign}${brl(sw.diff)})</span></td>
                <td>${sw.drivers.map(d => `${esc(d.category)} (${d.delta >= 0 ? '+' : ''}${brl(d.delta)})`).join('; ')}</td>
              </tr>
            `;
          }).join('')}
        </tbody>
      </table>
    `;

    document.getElementById('top-receipts-wrap').innerHTML = `
      <table>
        <thead>
          <tr>
            <th>Data</th>
            <th>Estabelecimento</th>
            <th class="num">Itens</th>
            <th class="num">Valor Líq.</th>
            <th>Principais Itens</th>
          </tr>
        </thead>
        <tbody>
          ${DATA.top_receipts.map(r => `
            <tr>
              <td style="white-space:nowrap;">${esc(r.data)}</td>
              <td><strong>${esc(r.emitente.replace(' Comercio E Industria Ltda', ''))}</strong><br><span style="color:var(--muted); font-size:11px;">NFC-e ${esc(r.numero_nota)}</span></td>
              <td class="num">${r.qtd_itens}</td>
              <td class="num"><strong>${brl(r.valor_csv)}</strong></td>
              <td style="font-size:11.5px;">${r.top_items.map(t => `${esc(t.produto)} (${brl(t.val)})`).join(', ')}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;

    // 5. Variações de preço unitário
    const priceSel = document.getElementById('price-select');
    priceSel.innerHTML = DATA.price_variations.map((p, idx) =>
      `<option value="${idx}">${esc(p.descricao)} (${esc(p.unidade)}) — +${pct(p.pct_var)}</option>`
    ).join('');

    let priceChart = null;
    function renderPriceChart(idx) {
      const item = DATA.price_variations[idx];
      if (!item) return;
      document.querySelectorAll('#price-table-wrap tr[data-pidx]').forEach(tr => {
        tr.classList.toggle('selected-row', Number(tr.dataset.pidx) === Number(idx));
      });
      if (!hasChart) return;
      if (priceChart) priceChart.destroy();
      priceChart = new Chart(document.getElementById('priceHistoryChart'), {
        type: 'line',
        data: {
          labels: item.history.map(h => h.data),
          datasets: [{
            label: `${item.descricao} (R$/${item.unidade})`,
            data: item.history.map(h => h.price),
            borderColor: '#dc2626',
            backgroundColor: 'rgba(220, 38, 38, 0.12)',
            fill: true,
            tension: 0.2,
            borderWidth: 2.5,
            pointRadius: 4,
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            tooltip: { callbacks: { label: (ctx) => `${brl(ctx.parsed.y)} / ${item.unidade}` } }
          },
          scales: {
            y: { beginAtZero: false, ticks: { callback: v => 'R$ ' + Number(v).toFixed(2).replace('.', ',') } }
          }
        }
      });
    }

    document.getElementById('price-table-wrap').innerHTML = `
      <table>
        <thead>
          <tr>
            <th>Produto (Descrição Nota)</th>
            <th class="num">Compras</th>
            <th class="num">Mínimo</th>
            <th class="num">Máximo</th>
            <th class="num">Variação</th>
          </tr>
        </thead>
        <tbody>
          ${DATA.price_variations.map((p, idx) => `
            <tr class="clickable" data-pidx="${idx}">
              <td><strong>${esc(p.descricao)}</strong><br><span style="color:var(--muted); font-size:11px;">${esc(p.produto)} · ${esc(p.unidade)}</span></td>
              <td class="num">${p.count}</td>
              <td class="num">${brl(p.min_price)}</td>
              <td class="num">${brl(p.max_price)}</td>
              <td class="num"><span class="badge badge-red">+${pct(p.pct_var)}</span></td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;

    priceSel.addEventListener('change', (e) => renderPriceChart(e.target.value));
    document.getElementById('price-table-wrap').addEventListener('click', (e) => {
      const row = e.target.closest('tr[data-pidx]');
      if (!row) return;
      priceSel.value = row.dataset.pidx;
      renderPriceChart(row.dataset.pidx);
    });
    if (DATA.price_variations.length) renderPriceChart(0);

    // 6. Explorador completo com sparkline SVG
    const catFilter = document.getElementById('prod-cat-filter');
    catFilter.innerHTML += DATA.categories.map(c => `<option value="${esc(c.name)}">${esc(c.name)}</option>`).join('');

    let prodSort = { key: 'valor_total_gasto', dir: -1 };

    function sparklineSvg(vals) {
      const w = 110, h = 24, pad = 2;
      const mx = Math.max(...vals, 0.01);
      const pts = vals.map((v, i) => {
        const x = pad + (i / (vals.length - 1)) * (w - pad * 2);
        const y = h - pad - (v / mx) * (h - pad * 2);
        return `${x.toFixed(1)},${y.toFixed(1)}`;
      }).join(' ');
      return `<svg width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><polyline fill="none" stroke="#2563eb" stroke-width="1.8" points="${pts}"/></svg>`;
    }

    function renderAllProducts() {
      const q = document.getElementById('prod-search').value.trim().toLowerCase();
      const cf = catFilter.value;
      const filtered = DATA.all_products
        .filter(p => (!cf || p.categoria === cf) && (!q || p.produto.toLowerCase().includes(q) || p.descricoes.toLowerCase().includes(q)))
        .sort((a, b) => {
          const av = a[prodSort.key], bv = b[prodSort.key];
          return typeof av === 'string' ? av.localeCompare(bv) * prodSort.dir : (av - bv) * prodSort.dir;
        });

      document.getElementById('prod-count-badge').textContent = `${filtered.length} produtos`;

      document.getElementById('all-products-wrap').innerHTML = `
        <table>
          <thead>
            <tr>
              <th class="sortable" data-sort="produto">Produto Agrupado</th>
              <th class="sortable" data-sort="categoria">Categoria</th>
              <th class="sortable num" data-sort="qtd_compras">Compras</th>
              <th class="sortable num" data-sort="valor_total_gasto">Gasto Total</th>
              <th class="sortable num" data-sort="percentual">%</th>
              <th>Tendência Jan–Nov</th>
              <th>Descrições Agrupadas nas Notas</th>
            </tr>
          </thead>
          <tbody>
            ${filtered.map(p => `
              <tr>
                <td><strong>${esc(p.produto)}</strong></td>
                <td>${esc(p.categoria)}</td>
                <td class="num">${p.qtd_compras}</td>
                <td class="num"><strong>${brl(p.valor_total_gasto)}</strong></td>
                <td class="num">${pct(p.percentual)}</td>
                <td>${sparklineSvg(p.monthly)}</td>
                <td style="font-size:11.5px; color:var(--muted); max-width:420px;">${esc(p.descricoes)}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      `;
    }

    document.getElementById('prod-search').addEventListener('input', renderAllProducts);
    catFilter.addEventListener('change', renderAllProducts);
    document.getElementById('all-products-wrap').addEventListener('click', (e) => {
      const th = e.target.closest('th[data-sort]');
      if (!th) return;
      const key = th.dataset.sort;
      if (prodSort.key === key) prodSort.dir *= -1;
      else prodSort = { key, dir: key === 'produto' || key === 'categoria' ? 1 : -1 };
      renderAllProducts();
    });
    renderAllProducts();
  </script>
</body>
</html>
"""


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    payload = build_analytics_payload(base_dir)
    payload_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    html_out = HTML_TEMPLATE.replace("__PAYLOAD_JSON__", payload_json)
    out_path = base_dir / "analise_compras_2026.html"
    out_path.write_text(html_out, encoding="utf-8")
    print(f"Relatório gerado com sucesso: {out_path} ({len(html_out):,} bytes)")
    print(f"Meses: {len(payload['months'])} | Categorias: {len(payload['categories'])} | Produtos: {len(payload['all_products'])}")
    print(f"Picos de categoria: {len(payload['category_spikes'])} | Variações de preço: {len(payload['price_variations'])}")


if __name__ == "__main__":
    main()
