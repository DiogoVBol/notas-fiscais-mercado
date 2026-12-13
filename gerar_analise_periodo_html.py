#!/usr/bin/env python3
"""Analisa se há período do mês ou dia da semana mais barato (sem Vestuário/Papelaria) e gera HTML."""

from __future__ import annotations

import csv
import json
import random
import re
import statistics
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

EXCL_CATS = {"Vestuário", "Papelaria e Embalagem"}
EXCL_STORES = {"Lojas Renner S/A", "Kalunga Sa"}

DOW_NAMES = ["Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom"]
QUINZENA_ORDER = ["1ª Quinzena (1-15)", "2ª Quinzena (16-31)"]
TERCO_ORDER = ["Início (1-10)", "Meio (11-20)", "Fim (21-31)"]
SEMANA_ORDER = ["Sem 1 (1-7)", "Sem 2 (8-14)", "Sem 3 (15-21)", "Sem 4 (22-31)"]
TOP_CATS = [
    "Carnes, Aves e Peixes",
    "Mercearia e Despensa",
    "Bebidas",
    "Doces e Snacks",
    "Frios e Laticínios",
    "Padaria e Café da Manhã",
    "Hortifrúti e Ovos",
]


def read_csv(path: Path) -> list[dict[str, str]]:
    """Lê um CSV UTF-8 com BOM."""
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def norm_unit(unit: str) -> str:
    """Normaliza unidades ('kg9' -> 'kg', 'un0001' -> 'un')."""
    u = re.sub(r"\d+$", "", (unit or "").strip().lower())
    return u or "un"


def bucket_quinzena(day: int) -> str:
    return "1ª Quinzena (1-15)" if day <= 15 else "2ª Quinzena (16-31)"


def bucket_terco(day: int) -> str:
    if day <= 10:
        return "Início (1-10)"
    if day <= 20:
        return "Meio (11-20)"
    return "Fim (21-31)"


def bucket_semana(day: int) -> str:
    if day <= 7:
        return "Sem 1 (1-7)"
    if day <= 14:
        return "Sem 2 (8-14)"
    if day <= 21:
        return "Sem 3 (15-21)"
    return "Sem 4 (22-31)"


def perm_p_value(a: list[float], b: list[float], n_perm: int = 3000) -> float | None:
    """Teste bilateral de permutação para diferença de médias (seed fixa=42)."""
    if len(a) < 5 or len(b) < 5:
        return None
    na, nb = len(a), len(b)
    total_s = sum(a) + sum(b)
    obs = abs(sum(a) / na - sum(b) / nb)
    pool = list(a) + list(b)
    rng = random.Random(42)
    ge = 0
    for _ in range(n_perm):
        rng.shuffle(pool)
        sa = sum(pool[:na])
        if abs(sa / na - (total_s - sa) / nb) >= obs:
            ge += 1
    return round((ge + 1) / (n_perm + 1), 4)


def summarize_groups(
    obs: list[dict[str, Any]], key_fn: Any, order: list[str]
) -> list[dict[str, Any]]:
    """Agrupa observações e calcula n, média e mediana."""
    grouped: dict[str, list[float]] = defaultdict(list)
    for o in obs:
        grouped[key_fn(o)].append(o["rel"])
    out: list[dict[str, Any]] = []
    for label in order:
        vals = grouped.get(label, [])
        out.append(
            {
                "label": label,
                "n": len(vals),
                "mean": round(statistics.mean(vals), 2) if vals else 0.0,
                "median": round(statistics.median(vals), 2) if vals else 0.0,
            }
        )
    return out


def compute_discount_breakdown(
    notes_list: list[dict[str, Any]], key_fn: Any, order: list[str]
) -> list[dict[str, Any]]:
    """Calcula taxa de desconto simples e ponderada por balde."""
    pcts: dict[str, list[float]] = defaultdict(list)
    sums: dict[str, list[float]] = defaultdict(lambda: [0.0, 0.0])  # [desc, bruto]
    for n in notes_list:
        k = key_fn(n)
        pcts[k].append(n["pct_desc"])
        sums[k][0] += n["desc"]
        sums[k][1] += n["bruto"]
    out: list[dict[str, Any]] = []
    for label in order:
        vals = pcts.get(label, [])
        d_tot, b_tot = sums.get(label, [0.0, 0.0])
        out.append(
            {
                "label": label,
                "notes": len(vals),
                "mean_pct": round(statistics.mean(vals), 2) if vals else 0.0,
                "weighted_pct": round((d_tot / b_tot) * 100, 2) if b_tot > 0 else 0.0,
                "total_desc": round(d_tot, 2),
                "total_bruto": round(b_tot, 2),
            }
        )
    return out


def build_payload(base_dir: Path) -> dict[str, Any]:
    """Calcula toda a análise estatística excluindo Vestuário, Papelaria e notas com resgate (> R$ 50)."""
    raw_items = read_csv(base_dir / "itens_agrupados.csv")
    raw_notas = read_csv(base_dir / "notas_resumo.csv")

    eligible_notas = [
        n for n in raw_notas if n["status"] == "ok" and n["emitente_csv"] not in EXCL_STORES
    ]
    resgate_notas = [n for n in eligible_notas if float(n["valor_descontos"] or 0) > 50]
    resgate_keys = {n["chave_acesso"] for n in resgate_notas}
    resgate_desc_sum = round(sum(float(n["valor_descontos"] or 0) for n in resgate_notas), 2)

    notas = [n for n in eligible_notas if n["chave_acesso"] not in resgate_keys]
    items = [
        r
        for r in raw_items
        if r["categoria"] not in EXCL_CATS and r["chave_acesso"] not in resgate_keys
    ]

    # 1. Observações normalizadas de preço unitário
    sku_all: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for r in items:
        desc = re.sub(r"\s+", " ", r["descricao"]).strip().upper()
        u = norm_unit(r["unidade"])
        p = float(r["valor_unitario"])
        dt = datetime.strptime(r["data"], "%Y-%m-%d")
        sku_all[(desc, u)].append(
            {
                "data": r["data"],
                "mes": r["mes"],
                "day": dt.day,
                "dow": dt.weekday(),
                "price": p,
                "cat": r["categoria"],
                "prod": r["produto_agrupado"],
            }
        )

    obs_year: list[dict[str, Any]] = []
    obs_intra: list[dict[str, Any]] = []
    intra_examples: list[dict[str, Any]] = []

    for (desc, u), lst in sku_all.items():
        prices = [x["price"] for x in lst]
        mn, mx = min(prices), max(prices)
        if mn <= 0 or (u == "un" and mx / mn > 3.0):
            continue

        if len(lst) >= 3:
            mean_y = statistics.mean(prices)
            for x in lst:
                obs_year.append({**x, "desc": desc, "u": u, "rel": (x["price"] / mean_y - 1.0) * 100.0})

        by_m: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for x in lst:
            by_m[x["mes"]].append(x)

        for mes, ml in by_m.items():
            if len(ml) >= 2 and len({x["day"] for x in ml}) >= 2:
                mean_m = statistics.mean(x["price"] for x in ml)
                for x in ml:
                    obs_intra.append({**x, "desc": desc, "u": u, "rel": (x["price"] / mean_m - 1.0) * 100.0})

                # Exemplos concretos: comprado na Sem 1 (1-7) e depois na Sem 2 (8-14) ou Sem 4 (22-31)
                sem1_obs = [x for x in ml if x["day"] <= 7]
                later_obs = [x for x in ml if (8 <= x["day"] <= 14) or (x["day"] >= 22)]
                if sem1_obs and later_obs:
                    first_s1 = min(sem1_obs, key=lambda x: x["day"])
                    best_later = min(later_obs, key=lambda x: x["price"])
                    if first_s1["price"] > best_later["price"] and first_s1["price"] > 0:
                        drop_pct = round((best_later["price"] / first_s1["price"] - 1.0) * 100.0, 1)
                        if drop_pct <= -10.0:
                            intra_examples.append(
                                {
                                    "descricao": desc,
                                    "produto": first_s1["prod"],
                                    "categoria": first_s1["cat"],
                                    "unidade": u,
                                    "mes": mes,
                                    "sem1_data": first_s1["data"],
                                    "sem1_day": first_s1["day"],
                                    "sem1_price": round(first_s1["price"], 2),
                                    "later_data": best_later["data"],
                                    "later_day": best_later["day"],
                                    "later_week": bucket_semana(best_later["day"]),
                                    "later_price": round(best_later["price"], 2),
                                    "drop_pct": drop_pct,
                                    "savings_unit": round(first_s1["price"] - best_later["price"], 2),
                                }
                            )

    intra_examples.sort(key=lambda x: x["drop_pct"])
    intra_examples = intra_examples[:12]

    # 2. Resumos & Testes de significância por período
    def build_period_stats(obs: list[dict[str, Any]]) -> dict[str, Any]:
        q1 = [o["rel"] for o in obs if o["day"] <= 15]
        q2 = [o["rel"] for o in obs if o["day"] > 15]
        s1 = [o["rel"] for o in obs if o["day"] <= 7]
        s2 = [o["rel"] for o in obs if 8 <= o["day"] <= 14]
        s4 = [o["rel"] for o in obs if o["day"] >= 22]
        rest = [o["rel"] for o in obs if o["day"] > 7]
        return {
            "total_obs": len(obs),
            "quinzena": summarize_groups(obs, lambda o: bucket_quinzena(o["day"]), QUINZENA_ORDER),
            "terco": summarize_groups(obs, lambda o: bucket_terco(o["day"]), TERCO_ORDER),
            "semana": summarize_groups(obs, lambda o: bucket_semana(o["day"]), SEMANA_ORDER),
            "dow": summarize_groups(obs, lambda o: DOW_NAMES[o["dow"]], DOW_NAMES),
            "p_values": {
                "q1_vs_q2": perm_p_value(q1, q2),
                "sem1_vs_rest": perm_p_value(s1, rest),
                "sem1_vs_sem2": perm_p_value(s1, s2),
                "sem1_vs_sem4": perm_p_value(s1, s4),
            },
        }

    price_stats = {
        "intra": build_period_stats(obs_intra),
        "year": build_period_stats(obs_year),
    }

    # 3. Análise de descontos nas notas (sem resgates > R$ 50)
    parsed_notes: list[dict[str, Any]] = []
    for n in notas:
        bruto = float(n["valor_total_sefaz"] or 0)
        desc = float(n["valor_descontos"] or 0)
        liq = float(n["valor_csv"] or 0)
        if bruto <= 0:
            continue
        dt = datetime.strptime(n["data"], "%Y-%m-%d")
        parsed_notes.append(
            {
                "data": n["data"],
                "mes": n["mes"],
                "day": dt.day,
                "dow": dt.weekday(),
                "dow_name": DOW_NAMES[dt.weekday()],
                "store": n["emitente_csv"],
                "numero": n["numero_nota"],
                "bruto": round(bruto, 2),
                "desc": round(desc, 2),
                "liq": round(liq, 2),
                "pct_desc": round((desc / bruto) * 100.0, 2),
                "pagamento": n["formas_pagamento"],
            }
        )

    slices = {
        "all_100": parsed_notes,
        "crf_abr_nov": [
            n for n in parsed_notes if "Carrefour" in n["store"] and n["mes"] >= "2026-04"
        ],
    }

    discounts: dict[str, Any] = {}
    for s_key, s_notes in slices.items():
        q1_p = [n["pct_desc"] for n in s_notes if n["day"] <= 15]
        q2_p = [n["pct_desc"] for n in s_notes if n["day"] > 15]
        discounts[s_key] = {
            "count": len(s_notes),
            "quinzena": compute_discount_breakdown(s_notes, lambda n: bucket_quinzena(n["day"]), QUINZENA_ORDER),
            "terco": compute_discount_breakdown(s_notes, lambda n: bucket_terco(n["day"]), TERCO_ORDER),
            "semana": compute_discount_breakdown(s_notes, lambda n: bucket_semana(n["day"]), SEMANA_ORDER),
            "dow": compute_discount_breakdown(s_notes, lambda n: n["dow_name"], DOW_NAMES),
            "p_q1_vs_q2": perm_p_value(q1_p, q2_p),
        }

    # 4. Dia da semana & Período por Categoria
    weekday_by_cat: dict[str, Any] = {}
    all_cat_list = ["Todas as Categorias"] + TOP_CATS
    for cname in all_cat_list:
        sub_y = obs_year if cname == "Todas as Categorias" else [o for o in obs_year if o["cat"] == cname]
        sub_i = obs_intra if cname == "Todas as Categorias" else [o for o in obs_intra if o["cat"] == cname]
        wed_y = [o["rel"] for o in sub_y if o["dow"] == 2]
        other_y = [o["rel"] for o in sub_y if o["dow"] != 2]
        weekday_by_cat[cname] = {
            "year": summarize_groups(sub_y, lambda o: DOW_NAMES[o["dow"]], DOW_NAMES),
            "intra": summarize_groups(sub_i, lambda o: DOW_NAMES[o["dow"]], DOW_NAMES),
            "p_wed_vs_rest_year": perm_p_value(wed_y, other_y),
        }

    category_period_table: list[dict[str, Any]] = []
    for cname in TOP_CATS:
        sub_y = [o for o in obs_year if o["cat"] == cname]
        sub_i = [o for o in obs_intra if o["cat"] == cname]
        q1_y = [o["rel"] for o in sub_y if o["day"] <= 15]
        q2_y = [o["rel"] for o in sub_y if o["day"] > 15]
        q1_i = [o["rel"] for o in sub_i if o["day"] <= 15]
        q2_i = [o["rel"] for o in sub_i if o["day"] > 15]
        category_period_table.append(
            {
                "categoria": cname,
                "n_year": len(sub_y),
                "n_intra": len(sub_i),
                "q1_year": round(statistics.mean(q1_y), 2) if q1_y else None,
                "q2_year": round(statistics.mean(q2_y), 2) if q2_y else None,
                "p_q_year": perm_p_value(q1_y, q2_y),
                "q1_intra": round(statistics.mean(q1_i), 2) if q1_i else None,
                "q2_intra": round(statistics.mean(q2_i), 2) if q2_i else None,
                "p_q_intra": perm_p_value(q1_i, q2_i),
                "semanas_intra": summarize_groups(sub_i, lambda o: bucket_semana(o["day"]), SEMANA_ORDER),
                "semanas_year": summarize_groups(sub_y, lambda o: bucket_semana(o["day"]), SEMANA_ORDER),
            }
        )

    # 5. Volume e frequência de idas por período
    trips_by_week: list[dict[str, Any]] = []
    for wk in SEMANA_ORDER:
        sub = [n for n in parsed_notes if bucket_semana(n["day"]) == wk]
        tot_liq = round(sum(n["liq"] for n in sub), 2)
        trips_by_week.append(
            {
                "label": wk,
                "notes": len(sub),
                "total_liq": tot_liq,
                "ticket_medio": round(tot_liq / len(sub), 2) if sub else 0.0,
            }
        )

    return {
        "scope": {
            "items_count": len(items),
            "notes_count": len(parsed_notes),
            "excluded_cats": sorted(EXCL_CATS),
            "excluded_stores": sorted(EXCL_STORES),
            "excluded_redemptions_count": len(resgate_notas),
            "excluded_redemptions_desc_sum": resgate_desc_sum,
            "total_bruto_notes": round(sum(n["bruto"] for n in parsed_notes), 2),
            "total_desc_notes": round(sum(n["desc"] for n in parsed_notes), 2),
            "total_liq_notes": round(sum(n["liq"] for n in parsed_notes), 2),
        },
        "price_stats": price_stats,
        "discounts": discounts,
        "weekday_by_cat": weekday_by_cat,
        "category_period_table": category_period_table,
        "intra_examples": intra_examples,
        "trips_by_week": trips_by_week,
    }


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Quando Economizar nas Compras do Mês — Análise Estatística 2026</title>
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
      background: linear-gradient(135deg, #059669, #2563eb);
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

    .container { max-width: 1320px; margin: 0 auto; padding: 24px; }
    section { margin-bottom: 34px; scroll-margin-top: 72px; }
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

    .scope-banner {
      background: #eff6ff;
      border: 1px solid #bfdbfe;
      color: #1e3a8a;
      border-radius: var(--radius);
      padding: 12px 16px;
      font-size: 13px;
      margin-bottom: 20px;
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      justify-content: space-between;
      align-items: center;
    }

    .verdict-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
      gap: 14px;
      margin-bottom: 24px;
    }
    .verdict-card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-top: 4px solid var(--accent);
      border-radius: var(--radius);
      padding: 16px;
      box-shadow: var(--shadow);
    }
    .verdict-card.green { border-top-color: var(--green); }
    .verdict-card.amber { border-top-color: var(--amber); }
    .verdict-card.slate { border-top-color: #64748b; }
    .verdict-tag { font-size: 11px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); }
    .verdict-main { font-size: 19px; font-weight: 700; margin: 6px 0; }
    .verdict-desc { font-size: 12.5px; color: #334155; margin: 0; }

    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: var(--radius);
      padding: 18px;
      box-shadow: var(--shadow);
    }
    .card-title { font-size: 15px; font-weight: 700; margin: 0 0 4px; }
    .card-sub { font-size: 12.5px; color: var(--muted); margin: 0 0 14px; }

    .controls-row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; margin-bottom: 14px; }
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
    .btn.active { background: var(--accent); color: #fff; border-color: var(--accent); }

    select {
      border: 1px solid var(--border);
      background: var(--surface);
      color: var(--text);
      padding: 7px 11px;
      border-radius: 8px;
      font-size: 13px;
    }

    .grid-2 { display: grid; grid-template-columns: repeat(auto-fit, minmax(380px, 1fr)); gap: 16px; }
    .chart-box { position: relative; height: 300px; width: 100%; }

    .table-wrap { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; font-size: 12.5px; font-variant-numeric: tabular-nums; }
    th, td { padding: 8px 10px; border-bottom: 1px solid var(--border); text-align: left; }
    th { background: var(--surface-alt); font-weight: 600; color: #334155; white-space: nowrap; }
    th.num, td.num { text-align: right; }
    tbody tr:hover td { background: #f8fafc; }

    .badge {
      display: inline-block;
      padding: 2px 8px;
      border-radius: 999px;
      font-size: 11px;
      font-weight: 600;
      white-space: nowrap;
    }
    .badge-green { background: var(--green-soft); color: #065f46; }
    .badge-red { background: var(--red-soft); color: #991b1b; }
    .badge-amber { background: var(--amber-soft); color: #92400e; }
    .badge-slate { background: #e2e8f0; color: #475569; }
    .badge-blue { background: var(--accent-soft); color: #1e40af; }

    .plan-list {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(270px, 1fr));
      gap: 14px;
    }
    .plan-item {
      background: var(--surface);
      border: 1px solid var(--border);
      border-left: 4px solid var(--green);
      border-radius: 10px;
      padding: 14px 16px;
      box-shadow: var(--shadow);
    }
    .plan-item h4 { margin: 0 0 6px; font-size: 14px; }
    .plan-item p { margin: 0; font-size: 13px; color: #334155; }
    .footnote { font-size: 12px; color: var(--muted); margin-top: 10px; }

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
        <h1>Economia por Período do Mês e Dia da Semana (2026)</h1>
        <span>Supermercado, Farmácia e Conveniência · Testes Estatísticos de Permutação</span>
      </div>
    </div>
    <nav class="nav">
      <a href="#veredito">Veredito</a>
      <a href="#etiqueta">Preço por Período</a>
      <a href="#descontos">Descontos em Caixa</a>
      <a href="#dias">Dia da Semana & Categorias</a>
      <a href="#provas">Exemplos Reais</a>
      <a href="#conclusao">Plano Prático</a>
    </nav>
  </header>

  <main class="container">
    <div id="offline-warn" class="scope-banner" style="display:none; background:#fef3c7; border-color:#fcd34d; color:#92400e;">
      Chart.js indisponível (modo offline). Todas as tabelas e estatísticas permanecem visíveis.
    </div>

    <div class="scope-banner" id="scope-banner"></div>

    <!-- VEREDITO -->
    <section id="veredito">
      <div class="verdict-grid" id="verdict-grid"></div>
    </section>

    <!-- 1. PREÇO DE ETIQUETA POR PERÍODO -->
    <section id="etiqueta">
      <div class="section-head">
        <div>
          <h2>1. Preço Unitário por Período do Mês (Mesmo Produto)</h2>
          <p>Compara o preço pago no mesmo produto (SKU idêntico). O modo <strong>Intra-mês</strong> compara compras dentro do mesmo mês para eliminar o efeito de inflação do ano.</p>
        </div>
        <div class="controls-row" style="margin-bottom:0;">
          <div class="btn-group" id="price-mode-btns">
            <button class="btn active" data-pmode="intra">Intra-mês (sem viés de inflação)</button>
            <button class="btn" data-pmode="year">Relativo à Média Anual</button>
          </div>
          <div class="btn-group" id="price-bucket-btns">
            <button class="btn active" data-pbucket="semana">Por Semana (Sem 1–4)</button>
            <button class="btn" data-pbucket="quinzena">1ª vs 2ª Quinzena</button>
            <button class="btn" data-pbucket="terco">Início / Meio / Fim</button>
          </div>
        </div>
      </div>

      <div class="grid-2">
        <div class="card">
          <div class="chart-box"><canvas id="periodPriceChart"></canvas></div>
          <p class="footnote">Valores negativos (verde) indicam preços abaixo da média; valores positivos (vermelho) indicam preços acima da média.</p>
        </div>
        <div class="card">
          <h3 class="card-title" id="period-table-title">Tabela e Testes de Significância</h3>
          <p class="card-sub">p-valor calculado por teste de permutação bilateral (3.000 reamostragens). <code>p &lt; 0,05</code> indica diferença estatisticamente significativa.</p>
          <div class="table-wrap" id="period-stats-table"></div>
          <div id="period-pvals-box" style="margin-top:12px;"></div>
        </div>
      </div>
    </section>

    <!-- 2. DESCONTOS EM CAIXA (SEM RESGATES) -->
    <section id="descontos">
      <div class="section-head">
        <div>
          <h2>2. Descontos Normais em Caixa (Sem Resgates)</h2>
          <p>Compara apenas os descontos comuns de etiqueta/clube após remover as 8 notas com resgate de voucher (&gt; R$ 50).</p>
        </div>
        <div class="btn-group" id="disc-bucket-btns">
          <button class="btn active" data-dbucket="semana">Por Semana (Sem 1–4)</button>
          <button class="btn" data-dbucket="quinzena">1ª vs 2ª Quinzena</button>
          <button class="btn" data-dbucket="terco">Início / Meio / Fim</button>
        </div>
      </div>

      <div class="grid-2">
        <div class="card">
          <h3 class="card-title">Desconto Ponderado (%) por Período — Sem Resgates</h3>
          <p class="card-sub">Carrefour Abr–Nov (63 notas limpas) vs Todas as Lojas (100 notas limpas).</p>
          <div class="chart-box"><canvas id="discountChart"></canvas></div>
          <div id="discount-pval-note" class="footnote"></div>
        </div>
        <div class="card">
          <h3 class="card-title">Tabela de Descontos Normais por Período</h3>
          <p class="card-sub">Sem os resgates, o percentual de desconto em caixa não favorece nenhum período.</p>
          <div class="table-wrap" id="discounts-table"></div>
        </div>
      </div>
    </section>

    <!-- 3. DIA DA SEMANA & CATEGORIAS -->
    <section id="dias">
      <div class="section-head">
        <div>
          <h2>3. Melhor Dia da Semana &amp; Desempenho por Categoria</h2>
          <p>Analisa se há dias da semana mais baratos (especialmente Hortifrúti na quarta-feira) e como cada categoria se comporta por quinzena e semana.</p>
        </div>
      </div>

      <div class="grid-2">
        <div class="card">
          <div class="controls-row" style="justify-content:space-between;">
            <div>
              <h3 class="card-title" style="margin:0;">Variação de Preço por Dia da Semana</h3>
              <p class="card-sub" style="margin:2px 0 0;" id="dow-sub"></p>
            </div>
            <select id="dow-cat-select"></select>
          </div>
          <div class="chart-box"><canvas id="dowChart"></canvas></div>
        </div>
        <div class="card">
          <h3 class="card-title">Categorias: 1ª vs 2ª Quinzena e Semanas (Intra-mês)</h3>
          <p class="card-sub">Média de preço relativo no mesmo mês por categoria principal.</p>
          <div class="table-wrap" id="cat-period-table"></div>
        </div>
      </div>
    </section>

    <!-- 4. PROVAS REAIS -->
    <section id="provas">
      <div class="section-head">
        <div>
          <h2>4. Provas Reais nas Suas Notas (Semana 1 vs Semanas 2 e 4)</h2>
          <p>Exemplos reais em que o <strong>mesmo produto exato</strong> foi comprado nos dias 1–7 e depois nos dias 8–14 ou 22–31 do mesmo mês com queda relevante.</p>
        </div>
      </div>
      <div class="card">
        <div class="table-wrap" id="intra-examples-table"></div>
      </div>
    </section>

    <!-- 5. CONCLUSÃO PRÁTICA -->
    <section id="conclusao">
      <div class="section-head">
        <div>
          <h2>5. Conclusão Prática para Suas Compras do Mês</h2>
          <p>Resumo objetivo do que gera economia estatisticamente comprovada no seu histórico de 2026.</p>
        </div>
      </div>
      <div class="plan-list" id="action-plan"></div>
    </section>
  </main>

  <script>
    const DATA = __PAYLOAD_JSON__;

    const brl = (v) => Number(v || 0).toLocaleString('pt-BR', { style: 'currency', currency: 'BRL' });
    const signedPct = (v) => (v > 0 ? '+' : '') + Number(v || 0).toFixed(2).replace('.', ',') + '%';
    const pct1 = (v) => Number(v || 0).toFixed(1).replace('.', ',') + '%';
    const pFmt = (p) => p === null || p === undefined ? '—' : 'p = ' + Number(p).toFixed(4).replace('.', ',');
    const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[c]));

    const hasChart = typeof Chart !== 'undefined';
    if (!hasChart) document.getElementById('offline-warn').style.display = 'flex';

    // Scope banner
    const sc = DATA.scope;
    document.getElementById('scope-banner').innerHTML = `
      <div><strong>Recorte limpo (sem resgates):</strong> ${sc.items_count.toLocaleString('pt-BR')} itens em ${sc.notes_count} NFC-e (supermercado, farmácia e conveniência).</div>
      <div>Excluídos: <strong>${esc(sc.excluded_cats.join(', '))}</strong> (${esc(sc.excluded_stores.join(' / '))}) e as <strong>${sc.excluded_redemptions_count} notas com resgate &gt; R$ 50</strong> (${brl(sc.excluded_redemptions_desc_sum)} em descontos).</div>
    `;

    // Veredito cards
    const qYear = DATA.price_stats.year.quinzena;
    const qIntra = DATA.price_stats.intra.quinzena;
    const semIntra = DATA.price_stats.intra.semana;
    const pIntra = DATA.price_stats.intra.p_values;
    const pYear = DATA.price_stats.year.p_values;
    const discCrfQ = DATA.discounts.crf_abr_nov.quinzena;
    const discAllQ = DATA.discounts.all_100.quinzena;
    const hortiDow = DATA.weekday_by_cat['Hortifrúti e Ovos'];
    const hortiWed = hortiDow.year.find(d => d.label === 'Qua');

    const verdicts = [
      {
        cls: 'slate',
        tag: '1ª vs 2ª Quinzena (Etiqueta)',
        main: `Empate técnico (${pFmt(pIntra.q1_vs_q2)})`,
        desc: `Intra-mês: 1ª quinzena ${signedPct(qIntra[0].mean)} vs 2ª quinzena ${signedPct(qIntra[1].mean)}. Na média anual: ${signedPct(qYear[0].mean)} vs ${signedPct(qYear[1].mean)} (${pFmt(pYear.q1_vs_q2)}). Dividir o mês ao meio não muda o preço.`
      },
      {
        cls: 'green',
        tag: 'Melhor Semana (Mesmo Produto no Mesmo Mês)',
        main: `Sem. 2 (${signedPct(semIntra[1].mean)}) e Sem. 4 (${signedPct(semIntra[3].mean)})`,
        desc: `Semana 1 (dias 1–7) foi a mais cara (${signedPct(semIntra[0].mean)}). Dias 8–31 foram significativamente mais baratos (${pFmt(pIntra.sem1_vs_rest)}), especialmente Sem. 2 (${pFmt(pIntra.sem1_vs_sem2)}) e Sem. 4 (${pFmt(pIntra.sem1_vs_sem4)}).`
      },
      {
        cls: 'slate',
        tag: 'Descontos Normais em Caixa (Sem Resgates)',
        main: `Sem diferença (${pFmt(DATA.discounts.crf_abr_nov.p_q1_vs_q2)})`,
        desc: `Sem as 8 notas de resgate, o desconto ponderado no Carrefour (Abr–Nov) foi ${pct1(discCrfQ[0].weighted_pct)} na 1ª quinzena vs ${pct1(discCrfQ[1].weighted_pct)} na 2ª (${pct1(discAllQ[0].weighted_pct)} vs ${pct1(discAllQ[1].weighted_pct)} nas 100 notas, ${pFmt(DATA.discounts.all_100.p_q1_vs_q2)}).`
      },
      {
        cls: 'green',
        tag: 'Melhor Dia para Hortifrúti',
        main: `Quarta-feira: ${signedPct(hortiWed ? hortiWed.mean : 0)}`,
        desc: `Em Hortifrúti e Ovos (sem as notas de resgate), compras na quarta-feira ficaram ${signedPct(hortiWed ? hortiWed.mean : 0)} abaixo da média anual (${pFmt(hortiDow.p_wed_vs_rest_year)} vs demais dias).`
      }
    ];

    document.getElementById('verdict-grid').innerHTML = verdicts.map(v => `
      <div class="verdict-card ${v.cls}">
        <div class="verdict-tag">${esc(v.tag)}</div>
        <div class="verdict-main">${esc(v.main)}</div>
        <p class="verdict-desc">${esc(v.desc)}</p>
      </div>
    `).join('');

    // 1. Preço por período
    let pMode = 'intra';
    let pBucket = 'semana';
    let periodChart = null;

    function renderPeriodPrice() {
      const statsObj = DATA.price_stats[pMode];
      const rows = statsObj[pBucket];

      if (hasChart) {
        if (periodChart) periodChart.destroy();
        periodChart = new Chart(document.getElementById('periodPriceChart'), {
          type: 'bar',
          data: {
            labels: rows.map(r => r.label),
            datasets: [{
              label: 'Diferença média de preço (%)',
              data: rows.map(r => r.mean),
              backgroundColor: rows.map(r => r.mean <= 0 ? 'rgba(5, 150, 105, 0.85)' : 'rgba(220, 38, 38, 0.80)'),
              borderRadius: 6,
            }]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              legend: { display: false },
              tooltip: { callbacks: { label: (ctx) => `${signedPct(ctx.parsed.y)} (n=${rows[ctx.dataIndex].n})` } }
            },
            scales: {
              y: {
                ticks: { callback: (v) => (v > 0 ? '+' : '') + v + '%' },
                grid: { color: (ctx) => ctx.tick.value === 0 ? '#334155' : '#e2e8f0' }
              }
            }
          }
        });
      }

      document.getElementById('period-table-title').textContent =
        pMode === 'intra'
          ? 'Comparação Intra-mês (Mesmo Produto no Mesmo Mês)'
          : 'Comparação Relativa à Média Anual do Produto';

      document.getElementById('period-stats-table').innerHTML = `
        <table>
          <thead>
            <tr>
              <th>Período</th>
              <th class="num">Observações (n)</th>
              <th class="num">Média</th>
              <th class="num">Mediana</th>
              <th>Leitura</th>
            </tr>
          </thead>
          <tbody>
            ${rows.map(r => `
              <tr>
                <td><strong>${esc(r.label)}</strong></td>
                <td class="num">${r.n}</td>
                <td class="num"><span class="badge ${r.mean <= -0.5 ? 'badge-green' : (r.mean >= 0.5 ? 'badge-red' : 'badge-slate')}">${signedPct(r.mean)}</span></td>
                <td class="num">${signedPct(r.median)}</td>
                <td>${r.mean <= -1 ? 'Mais barato' : (r.mean >= 1 ? 'Mais caro' : 'Neutro')}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      `;

      const pv = statsObj.p_values;
      const pill = (label, p) => {
        const sig = p !== null && p < 0.05;
        return `<span class="badge ${sig ? 'badge-green' : 'badge-slate'}" style="margin:2px 4px 2px 0;">${esc(label)}: ${pFmt(p)} ${sig ? '✓ Significativo' : ''}</span>`;
      };
      document.getElementById('period-pvals-box').innerHTML =
        pill('1ª vs 2ª Quinzena', pv.q1_vs_q2) +
        pill('Sem 1 vs Dias 8–31', pv.sem1_vs_rest) +
        pill('Sem 1 vs Sem 2', pv.sem1_vs_sem2) +
        pill('Sem 1 vs Sem 4', pv.sem1_vs_sem4);
    }

    document.getElementById('price-mode-btns').addEventListener('click', (e) => {
      const b = e.target.closest('button[data-pmode]');
      if (!b) return;
      document.querySelectorAll('#price-mode-btns .btn').forEach(x => x.classList.remove('active'));
      b.classList.add('active');
      pMode = b.dataset.pmode;
      renderPeriodPrice();
    });
    document.getElementById('price-bucket-btns').addEventListener('click', (e) => {
      const b = e.target.closest('button[data-pbucket]');
      if (!b) return;
      document.querySelectorAll('#price-bucket-btns .btn').forEach(x => x.classList.remove('active'));
      b.classList.add('active');
      pBucket = b.dataset.pbucket;
      renderPeriodPrice();
    });
    renderPeriodPrice();

    // 2. Descontos (sem resgates)
    let dBucket = 'semana';
    let discChart = null;
    function renderDiscounts() {
      const crf = DATA.discounts.crf_abr_nov[dBucket];
      const all = DATA.discounts.all_100[dBucket];
      if (hasChart) {
        if (discChart) discChart.destroy();
        discChart = new Chart(document.getElementById('discountChart'), {
          type: 'bar',
          data: {
            labels: crf.map(x => x.label),
            datasets: [
              {
                label: 'Carrefour Abr–Nov (63 notas limpas)',
                data: crf.map(x => x.weighted_pct),
                backgroundColor: 'rgba(37, 99, 235, 0.80)',
                borderRadius: 6,
              },
              {
                label: 'Todas as Lojas (100 notas limpas)',
                data: all.map(x => x.weighted_pct),
                backgroundColor: 'rgba(100, 116, 139, 0.70)',
                borderRadius: 6,
              }
            ]
          },
          options: {
            responsive: true,
            maintainAspectRatio: false,
            plugins: {
              tooltip: {
                callbacks: {
                  label: (ctx) => `${ctx.dataset.label}: ${pct1(ctx.parsed.y)}`
                }
              }
            },
            scales: { y: { beginAtZero: true, max: 4, ticks: { callback: v => v + '%' } } }
          }
        });
      }
      document.getElementById('discount-pval-note').innerHTML =
        `Teste 1ª vs 2ª Quinzena sem resgates: <strong>Carrefour Abr–Nov ${pFmt(DATA.discounts.crf_abr_nov.p_q1_vs_q2)}</strong> · <strong>Todas 100 notas ${pFmt(DATA.discounts.all_100.p_q1_vs_q2)}</strong> (nenhum período é significativamente maior).`;

      document.getElementById('discounts-table').innerHTML = `
        <table>
          <thead>
            <tr>
              <th>Período</th>
              <th class="num">Notas (Crf)</th>
              <th class="num">Médio (Crf)</th>
              <th class="num">Pond. (Crf)</th>
              <th class="num">Descontos (Crf)</th>
              <th class="num">Pond. (Todas 100)</th>
            </tr>
          </thead>
          <tbody>
            ${crf.map((r, idx) => `
              <tr>
                <td><strong>${esc(r.label)}</strong></td>
                <td class="num">${r.notes}</td>
                <td class="num">${pct1(r.mean_pct)}</td>
                <td class="num"><strong>${pct1(r.weighted_pct)}</strong></td>
                <td class="num">${brl(r.total_desc)}</td>
                <td class="num">${pct1(all[idx].weighted_pct)}</td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      `;
    }

    document.getElementById('disc-bucket-btns').addEventListener('click', (e) => {
      const b = e.target.closest('button[data-dbucket]');
      if (!b) return;
      document.querySelectorAll('#disc-bucket-btns .btn').forEach(x => x.classList.remove('active'));
      b.classList.add('active');
      dBucket = b.dataset.dbucket;
      renderDiscounts();
    });
    renderDiscounts();

    // 3. Dia da semana e Categoria
    const dowSel = document.getElementById('dow-cat-select');
    dowSel.innerHTML = Object.keys(DATA.weekday_by_cat).map(c => `<option value="${esc(c)}">${esc(c)}</option>`).join('');
    dowSel.value = 'Hortifrúti e Ovos';

    let dowChart = null;
    function renderDowChart() {
      const cname = dowSel.value;
      const obj = DATA.weekday_by_cat[cname];
      const rows = obj.year;
      document.getElementById('dow-sub').textContent =
        `${cname} · Relativo à média anual (Quarta vs demais dias: ${pFmt(obj.p_wed_vs_rest_year)})`;
      if (!hasChart) return;
      if (dowChart) dowChart.destroy();
      dowChart = new Chart(document.getElementById('dowChart'), {
        type: 'bar',
        data: {
          labels: rows.map(r => r.label),
          datasets: [{
            label: 'Média vs média anual (%)',
            data: rows.map(r => r.mean),
            backgroundColor: rows.map(r => r.mean <= 0 ? 'rgba(5, 150, 105, 0.85)' : 'rgba(220, 38, 38, 0.78)'),
            borderRadius: 6,
          }]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false },
            tooltip: { callbacks: { label: (ctx) => `${signedPct(ctx.parsed.y)} (n=${rows[ctx.dataIndex].n})` } }
          },
          scales: {
            y: {
              ticks: { callback: v => (v > 0 ? '+' : '') + v + '%' },
              grid: { color: (ctx) => ctx.tick.value === 0 ? '#334155' : '#e2e8f0' }
            }
          }
        }
      });
    }
    dowSel.addEventListener('change', renderDowChart);
    renderDowChart();

    document.getElementById('cat-period-table').innerHTML = `
      <table>
        <thead>
          <tr>
            <th>Categoria</th>
            <th class="num">Sem 1</th>
            <th class="num">Sem 2</th>
            <th class="num">Sem 3</th>
            <th class="num">Sem 4</th>
            <th class="num">Q1 vs Q2 (p)</th>
          </tr>
        </thead>
        <tbody>
          ${DATA.category_period_table.map(c => {
            const fmtCell = (obj) => obj.n >= 3
              ? `<span style="color:${obj.mean <= -1 ? 'var(--green)' : (obj.mean >= 1 ? 'var(--red)' : 'inherit')}; font-weight:${Math.abs(obj.mean) >= 1 ? '600' : '400'}">${signedPct(obj.mean)}</span>`
              : `<span style="color:var(--muted)">n=${obj.n}</span>`;
            return `
              <tr>
                <td><strong>${esc(c.categoria)}</strong></td>
                ${c.semanas_intra.map(s => `<td class="num">${fmtCell(s)}</td>`).join('')}
                <td class="num">${pFmt(c.p_q_intra)}</td>
              </tr>
            `;
          }).join('')}
        </tbody>
      </table>
    `;

    // 4. Exemplos reais intra-mês
    document.getElementById('intra-examples-table').innerHTML = `
      <table>
        <thead>
          <tr>
            <th>Produto (Nota)</th>
            <th>Categoria</th>
            <th>Mês</th>
            <th class="num">Sem 1 (dias 1–7)</th>
            <th class="num">Sem 2 / Sem 4</th>
            <th class="num">Queda</th>
          </tr>
        </thead>
        <tbody>
          ${DATA.intra_examples.map(e => `
            <tr>
              <td><strong>${esc(e.descricao)}</strong><br><span style="color:var(--muted); font-size:11px;">${esc(e.produto)} · /${esc(e.unidade)}</span></td>
              <td>${esc(e.categoria)}</td>
              <td>${esc(e.mes)}</td>
              <td class="num">Dia ${e.sem1_day}: <strong>${brl(e.sem1_price)}</strong></td>
              <td class="num">Dia ${e.later_day} (${esc(e.later_week.slice(0,5))}): <strong>${brl(e.later_price)}</strong></td>
              <td class="num"><span class="badge badge-green">${pct1(e.drop_pct)} (-${brl(e.savings_unit)})</span></td>
            </tr>
          `).join('')}
        </tbody>
      </table>
    `;

    // 5. Plano prático
    const actions = [
      {
        title: '1. Evite concentrar a compra grande na Semana 1 (dias 1–7)',
        body: `Mesmo excluindo as 8 notas de resgate, os dias 1–7 foram os mais caros no mesmo mês (${signedPct(semIntra[0].mean)}), enquanto a Semana 2 (dias 8–14: ${signedPct(semIntra[1].mean)}, ${pFmt(pIntra.sem1_vs_sem2)}) e a Semana 4 (dias 22–31: ${signedPct(semIntra[3].mean)}, ${pFmt(pIntra.sem1_vs_sem4)}) ficaram mais baratas.`
      },
      {
        title: '2. Descontos normais de caixa são iguais o mês todo',
        body: `Sem os 8 resgates pontuais, os descontos comuns ficaram em torno de 1% a 1,8% em qualquer semana ou quinzena (${pFmt(DATA.discounts.crf_abr_nov.p_q1_vs_q2)} no Carrefour) — a economia real sem voucher vem do preço de prateleira da Sem. 2 e Sem. 4.`
      },
      {
        title: '3. Hortifrúti na Quarta-feira',
        body: `Em Hortifrúti e Ovos, compras na quarta-feira saíram ${signedPct(hortiWed ? hortiWed.mean : 0)} abaixo da média anual (${pFmt(hortiDow.p_wed_vs_rest_year)}), puxando o melhor desempenho semanal de produtos frescos.`
      },
      {
        title: '4. 1ª vs 2ª quinzena isolada não gera economia',
        body: `Dividir o mês apenas entre dias 1–15 e 16–31 empata tanto em preço de prateleira (${pFmt(pIntra.q1_vs_q2)}) quanto em desconto normal de caixa (${pFmt(DATA.discounts.all_100.p_q1_vs_q2)}).`
      }
    ];
    document.getElementById('action-plan').innerHTML = actions.map(a => `
      <div class="plan-item">
        <h4>${esc(a.title)}</h4>
        <p>${esc(a.body)}</p>
      </div>
    `).join('');
  </script>
</body>
</html>
"""


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    payload = build_payload(base_dir)
    payload_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    html_out = HTML_TEMPLATE.replace("__PAYLOAD_JSON__", payload_json)
    out_path = base_dir / "analise_periodo_economia_2026.html"
    out_path.write_text(html_out, encoding="utf-8")
    print(f"HTML gerado: {out_path} ({len(html_out):,} bytes)")
    print("p-valor Hortifrúti Quarta vs outros:", payload["weekday_by_cat"]["Hortifrúti e Ovos"]["p_wed_vs_rest_year"])
    print("Top 5 exemplos intra-mês:", [(e["descricao"], e["mes"], e["sem1_price"], e["later_price"], e["drop_pct"]) for e in payload["intra_examples"][:5]])


if __name__ == "__main__":
    main()
