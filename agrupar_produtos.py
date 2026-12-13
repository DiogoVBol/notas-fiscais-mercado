#!/usr/bin/env python3
"""Normaliza e agrupa produtos comprados a partir de itens_comprados.csv."""

from __future__ import annotations

import csv
import re
import unicodedata
from collections import defaultdict
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

CURRENCY_FMT = "R$ #,##0.00"
PCT_FMT = "0.00%"
QTY_FMT = "#,##0.###"

HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
HEADER_FONT = Font(color="FFFFFF", bold=True, size=10)
LINK_FONT = Font(color="0563C1", underline="single", size=10)

# Regras ordenadas: termos específicos/compostos sempre antes de termos genéricos.
RAW_RULES: list[tuple[str, str, str]] = [
    # 1. Papelaria, Casa, Ferramentas, Vestuário
    (r"FITA ADESIVA.*PAPEL KRAFT", "Papelaria e Embalagem", "Fita Adesiva"),
    (r"PAPEL KRAFT", "Papelaria e Embalagem", "Papel Kraft"),
    (r"PINCEL MARCADOR", "Papelaria e Embalagem", "Pincel Marcador"),
    (r"FILTRO DE LINHA", "Casa, Cozinha e Ferramentas", "Filtro de Linha"),
    (r"FIXA FORTE|DUREPOXI|COLA SUP BONDER|BROCA VIDEA", "Casa, Cozinha e Ferramentas", "Ferramentas e Adesivos"),
    (r"ORQUIDEA PHALEN", "Casa, Cozinha e Ferramentas", "Plantas e Flores"),
    (r"FRIG WOK|FRIGIDEIRA", "Casa, Cozinha e Ferramentas", "Frigideira / Panela"),
    (r"FAQUEIRO|(?:^|\s)COLHER\s|ESPATULA|SACA ROLHA", "Casa, Cozinha e Ferramentas", "Utensílios de Cozinha"),
    (r"COPO VIDRO|BOWL MELAMINA|PRATO RASO", "Casa, Cozinha e Ferramentas", "Copos e Louças"),
    (r"\bCAMISETA\b", "Vestuário", "Camiseta"),
    (r"\bCALCA\b", "Vestuário", "Calça"),
    (r"\bBERMUDA\b", "Vestuário", "Bermuda"),
    (r"\bCUECA\b", "Vestuário", "Cueca"),
    (r"\bMEIAS\b", "Vestuário", "Meia"),
    # 2. Higiene e Farmácia
    (r"NUTRA VITTA|RESFBEN|K-MED|PRESERV PRUDENCE", "Higiene e Farmácia", "Farmácia e Suplementos"),
    (r"GEL LIMP FACIAL|PROT MEDCLINICAL", "Higiene e Farmácia", "Skincare e Protetor Solar"),
    (r"(?:^|\s)DESOD\s|(?:^|\s)DES REXONA", "Higiene e Farmácia", "Desodorante"),
    (r"TOALHAS?\s+UMED", "Higiene e Farmácia", "Toalha Umedecida"),
    (r"PAPEL HIG", "Higiene e Farmácia", "Papel Higiênico"),
    (r"(?:^|\s)SAB\s+(?:BARRA|LIQ|NIVEA)", "Higiene e Farmácia", "Sabonete"),
    (r"(?:^|\s)CRM?\s+DENT", "Higiene e Farmácia", "Creme Dental"),
    (r"(?:^|\s)ESC\s+DENT", "Higiene e Farmácia", "Escova Dental"),
    (r"(?:^|\s)SH\s|COND DOVE|ATIVA CACHOS|CRM PENT", "Higiene e Farmácia", "Shampoo e Cabelo"),
    (r"ESP BARB|CR BARB|AP BARBA", "Higiene e Farmácia", "Barbear"),
    (r"HASTE FLEXIVEL|COTON", "Higiene e Farmácia", "Cotonete"),
    # 3. Limpeza
    (r"LAVA ROUP", "Limpeza", "Lava-Roupas"),
    (r"AMAC CONC", "Limpeza", "Amaciante"),
    (r"PURIF GLADE", "Limpeza", "Purificador de Ar"),
    (r"AGUA SANIT", "Limpeza", "Água Sanitária"),
    (r"ALCOOL LIQ", "Limpeza", "Álcool"),
    (r"(?:^|\s)DETERG\b|(?:^|\s)DET LIMPOL", "Limpeza", "Detergente"),
    (r"DESINF|LIMP PERF|LIMP BANHEIRO|TIRA LIMO|MULTIUSO|LIMP M USO", "Limpeza", "Desinfetante e Limpador"),
    (r"\bESPONJA\b", "Limpeza", "Esponja"),
    (r"SACO P LIXO|SACO PARA LIXO|SACO PLASTICO", "Limpeza", "Saco de Lixo e Plástico"),
    # 4. Bebidas
    (r"^REFR(?:IG?)?\s|(?:^|\s)REFRIG\s|COCA COLA|PEPSI|BIPACK CCOFT", "Bebidas", "Refrigerante"),
    (r"(?:^|\s)CERV(?:EJA)?\s", "Bebidas", "Cerveja"),
    (r"(?:^|\s)SUCO\s|SC ONE INT", "Bebidas", "Suco"),
    (r"\bVINAGRE\b", "Mercearia e Despensa", "Vinagre"),
    (r"(?:^|\s)VHO?\s", "Bebidas", "Vinho"),
    (r"(?:^|\s)ENERG(?:ET(?:ICO)?)?\s|MONSTER|RED BULL|BALY", "Bebidas", "Energético"),
    (r"AGUA COCO", "Bebidas", "Água de Coco"),
    (r"AGUA MIN|AG MINL", "Bebidas", "Água Mineral"),
    (r"(?:^|\s)CHA\s|MATE LEAO", "Bebidas", "Chá / Mate"),
    (r"BEB ORG CAS CAJU", "Bebidas", "Bebida Vegetal"),
    # 5. Doces e Snacks
    (r"CAQUI CHOCOLATE", "Hortifrúti e Ovos", "Caqui"),
    (r"(?:^|\s)SORV\s|CASQUINHA SORVETE", "Doces e Snacks", "Sorvete"),
    (r"CHICLE|TRIDENT|GOMA MASCAR|GOM MAS|(?:^|\s)BALA\s|HALLS|FREEGELLS", "Doces e Snacks", "Bala e Chiclete"),
    (r"BARRA CEREAL|BARRA NUTS", "Doces e Snacks", "Barra de Cereal / Nuts"),
    (
        r"SALG DORITOS|BATATA ELMA CHIPS|BATATA LAYS|BATATA OND\s|SNACK BAT LONG|CHIPS ROOTS",
        "Doces e Snacks",
        "Salgadinho / Chips",
    ),
    (r"PAO MEL", "Doces e Snacks", "Pão de Mel"),
    (r"(?:^|\s)BISC(?:OITO)?\s|(?:^|\s)COOKIE\s|TORT CHOC|WAFEL HOL|MINI BISC", "Doces e Snacks", "Biscoito / Cookie"),
    (r"SUSPIRO|PROFITEROLES|MINI FOLHADO", "Doces e Snacks", "Doces de Padaria"),
    (r"\bCHOC(?:O|OLATE)?\b|BOMBOM|CONFEITO PEPITA|\bCHO\s+BIS\b", "Doces e Snacks", "Chocolate / Bombom"),
    (r"AMENDOIM TORRADO|CASTANHA(?:\s+DE)?\s+CAJU", "Doces e Snacks", "Amendoim e Castanhas"),
    # 6. Congelados e Prontos
    (r"\bLASANHA\b", "Congelados e Prontos", "Lasanha Congelada"),
    (r"(?:^|\s)PIZZA\s|\bCALZONE\b", "Congelados e Prontos", "Pizza / Calzone"),
    (r"BIG CHIKEN|BIG TEKITOS|STEAK CONG", "Carnes, Aves e Peixes", "Empanado de Frango"),
    (r"EMPANADO ANEIS CEBOL", "Congelados e Prontos", "Anéis de Cebola"),
    (r"MCCAIN|BATATA CONGELADA|BATATA PALITO CONG|CORTE TRADICIONAL 10", "Congelados e Prontos", "Batata Congelada"),
    (r"POLENTA PALITO", "Congelados e Prontos", "Polenta Congelada"),
    (r"AIPIM MELHOR CONGELA", "Congelados e Prontos", "Aipim Congelado"),
    (r"PAO DE QUEIJO", "Padaria e Café da Manhã", "Pão de Queijo"),
    (r"SAND BAGUETE", "Congelados e Prontos", "Sanduíche Pronto"),
    # 7. Padaria e Café da Manhã
    (r"FILTRO BRIGITTA|FILTRO (?:DE )?PAPEL", "Padaria e Café da Manhã", "Filtro de Café"),
    (r"(?:^|\s)CAFE\s|CAP DOLCE GUSTO", "Padaria e Café da Manhã", "Café"),
    (r"\bACHOC", "Padaria e Café da Manhã", "Achocolatado"),
    (r"RAP 10|(?:^|\s)WRAP\s", "Padaria e Café da Manhã", "Wrap / Rap10"),
    (r"(?:^|\s)PAO\s", "Padaria e Café da Manhã", "Pão"),
    (r"\bTORRADA\b", "Padaria e Café da Manhã", "Torrada"),
    (r"(?:^|\s)BOLO\s|(?:^|\s)CUCA\s", "Padaria e Café da Manhã", "Bolo / Cuca"),
    (r"PASTA AMENDOIM|PAST AMEN", "Padaria e Café da Manhã", "Pasta de Amendoim"),
    (r"(?:^|\s)GELEIA\s", "Padaria e Café da Manhã", "Geleia"),
    (r"\bGRANOLA\b", "Padaria e Café da Manhã", "Granola"),
    # 8. Condimentos, Molhos, Temperos e Mercearia
    (r"BATATA PALHA", "Mercearia e Despensa", "Batata Palha"),
    (r"\bKETCHUP\b", "Mercearia e Despensa", "Ketchup"),
    (r"(?:^|\s)MAION(?:ESE)?\s", "Mercearia e Despensa", "Maionese"),
    (r"\bMOSTARDA\b", "Mercearia e Despensa", "Mostarda"),
    (r"EXTRATO TOM|MOLHO DE TOMATE", "Mercearia e Despensa", "Extrato e Molho de Tomate"),
    (r"MOLHO SOJA|MOLHO SHOYO", "Mercearia e Despensa", "Molho Shoyu"),
    (r"(?:^|\s)MOL SAL\s|MOLHO ALHO", "Mercearia e Despensa", "Molhos Diversos"),
    (
        r"DRY RUB|(?:^|\s)CALDO\s|(?:^|\s)TEMP (?:CAIP|CEBOLA)|TEMPERO PARA|CHIMICHURRI|PAPRICA|PIMENTA REINO|OREGANO|COLORIFICO|ALHO E CEBOLA REFOG",
        "Mercearia e Despensa",
        "Tempero e Caldo",
    ),
    (r"\bAZEITE\b|OLEO SOJA", "Mercearia e Despensa", "Óleo e Azeite"),
    (r"MEL HOLANDA|MEL PURO", "Padaria e Café da Manhã", "Mel"),
    (r"MAC INST", "Mercearia e Despensa", "Macarrão Instantâneo"),
    (r"(?:^|\s)MAC\s|(?:^|\s)MASSA\s", "Mercearia e Despensa", "Macarrão"),
    (r"\bARROZ\b|(?:^|\s)ARR\s", "Mercearia e Despensa", "Arroz"),
    (r"TAPIOCA|GOMA MANDIOCA", "Mercearia e Despensa", "Tapioca / Goma de Mandioca"),
    (
        r"ERVI MIL|ERVILHA MILHO|DUETO AO VAPOR|SELETA (?:DE )?LEGUMES|MILHO VERDE|CHAMPIGNON|PEPINO CONS",
        "Mercearia e Despensa",
        "Conservas e Enlatados",
    ),
    (r"\bACUCAR\b", "Mercearia e Despensa", "Açúcar"),
    (r"(?:^|\s)SAL REFINADO\b", "Mercearia e Despensa", "Sal"),
    (r"FNHA TR|\bFAROFA\b", "Mercearia e Despensa", "Farinha e Farofa"),
    (r"UVA PASSA", "Mercearia e Despensa", "Uva Passa"),
    # 9. Frios e Laticínios
    (r"\bMORTADELA\b", "Frios e Laticínios", "Mortadela"),
    (r"\bPRESUNTO\b|\bAPRESUNTADO\b", "Frios e Laticínios", "Presunto e Apresuntado"),
    (r"PEITO FRGO DE EXC", "Frios e Laticínios", "Peito de Frango Defumado"),
    (r"\bQUEIJ|(?:^|\s)QJO\s|CR RICOTA", "Frios e Laticínios", "Queijo"),
    (r"\bREQUEIJAO\b", "Frios e Laticínios", "Requeijão"),
    (r"(?:^|\s)BEB(?:IDA)?\s+LAC", "Frios e Laticínios", "Bebida Láctea"),
    (r"LEITE COND", "Frios e Laticínios", "Leite Condensado"),
    (r"CREME LEITE", "Frios e Laticínios", "Creme de Leite"),
    (r"DOCE DE LEITE", "Frios e Laticínios", "Doce de Leite"),
    (r"\bMANTEIGA\b", "Frios e Laticínios", "Manteiga"),
    (r"\bIOGURTE\b", "Frios e Laticínios", "Iogurte"),
    (r"(?:^|\s)LEIT(?:E)?(?:\s|$)|(?:^|\s)LTE(?:\s|$)", "Frios e Laticínios", "Leite"),
    # 10. Carnes, Aves e Peixes
    (r"(?:^|\s)ATUM\s", "Carnes, Aves e Peixes", "Atum"),
    (r"\bTILAP|POLACA\b", "Carnes, Aves e Peixes", "Peixe"),
    (r"(?:^|\s)LING(?:UICA)?\s", "Carnes, Aves e Peixes", "Linguiça"),
    (r"(?:^|\s)SALS(?:ICHA)?\s", "Carnes, Aves e Peixes", "Salsicha"),
    (r"\bBACON\b", "Carnes, Aves e Peixes", "Bacon"),
    (
        r"FILE PTO|FILE FRG|FILE (?:DE )?PEITO|FILEZINHO|PEITO DE FGO|MEIO ASA|COXINH|COXA SOBRECOXA|CORACAO FR|FRANGO TEMP",
        "Carnes, Aves e Peixes",
        "Frango",
    ),
    (r"\bPERNIL\b|PALETA PURURCA|COSTELA SUINA|COPA LOMBO SUINA", "Carnes, Aves e Peixes", "Carne Suína"),
    (
        r"\bACEM\b|\bALCATRA\b|CARNE MOIDA|(?:^|\s)C MOIDA\b|(?:^|\s)BIFE\s|COXAO DURO|CX DURO|PALETA PEDACO|\bLAGARTO\b",
        "Carnes, Aves e Peixes",
        "Carne Bovina",
    ),
    # 11. Hortifrúti e Ovos
    (r"(?:^|\s)OVOS?\b", "Hortifrúti e Ovos", "Ovo"),
    (r"\bTOMATE\b", "Hortifrúti e Ovos", "Tomate"),
    (r"\bBANANA\b", "Hortifrúti e Ovos", "Banana"),
    (r"\bALFACE\b", "Hortifrúti e Ovos", "Alface"),
    (r"\bMELAO\b", "Hortifrúti e Ovos", "Melão"),
    (r"\bMAMAO\b", "Hortifrúti e Ovos", "Mamão"),
    (r"(?:^|\s)MANGA\s", "Hortifrúti e Ovos", "Manga"),
    (r"\bABACAXI\b", "Hortifrúti e Ovos", "Abacaxi"),
    (r"(?:^|\s)UVA(?:\s|$)", "Hortifrúti e Ovos", "Uva"),
    (r"\bBROCOLIS\b|MIX FLORES", "Hortifrúti e Ovos", "Brócolis / Couve-Flor"),
    (r"(?:^|\s)BATATA(?:\s|$)", "Hortifrúti e Ovos", "Batata"),
    (r"\bCEBOLA\b", "Hortifrúti e Ovos", "Cebola"),
    (r"\bCENOURA\b", "Hortifrúti e Ovos", "Cenoura"),
    (r"\bPIMENTAO\b", "Hortifrúti e Ovos", "Pimentão"),
    (r"\bBERGAMOTA\b|\bMEXERICA\b", "Hortifrúti e Ovos", "Bergamota / Mexerica"),
    (r"\bLARANJA\b", "Hortifrúti e Ovos", "Laranja"),
    (r"\bLIMAO\b", "Hortifrúti e Ovos", "Limão"),
    (r"\bPESSEGO\b", "Hortifrúti e Ovos", "Pêssego"),
    (r"\bAMEIXA\b", "Hortifrúti e Ovos", "Ameixa"),
    (r"\bMORANG", "Hortifrúti e Ovos", "Morango"),
    (r"\bABACATE\b", "Hortifrúti e Ovos", "Abacate"),
    (r"\bMELANCIA\b", "Hortifrúti e Ovos", "Melancia"),
    (r"\bPINHAO\b", "Hortifrúti e Ovos", "Pinhão"),
    (r"\bGOIABA\b", "Hortifrúti e Ovos", "Goiaba"),
    (r"\bPEPINO\b", "Hortifrúti e Ovos", "Pepino"),
    (r"\bBETERRABA\b", "Hortifrúti e Ovos", "Beterraba"),
    (r"(?:^|\s)ALHO(?:\s|$)", "Hortifrúti e Ovos", "Alho"),
    (r"\bREPOLHO\b", "Hortifrúti e Ovos", "Repolho"),
    (r"\bABOBORA\b", "Hortifrúti e Ovos", "Abóbora"),
    (r"TEMPERO VERDE", "Hortifrúti e Ovos", "Tempero Verde"),
]

COMPILED_RULES: list[tuple[re.Pattern[str], str, str]] = [
    (re.compile(pattern), cat, group) for pattern, cat, group in RAW_RULES
]


def normalize_text(text: str) -> str:
    """Remove acentos, converte para maiúsculas e normaliza espaços."""
    nfkd = unicodedata.normalize("NFKD", text or "")
    no_accents = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", no_accents).strip().upper()


def classify_product(descricao: str) -> tuple[str, str]:
    """Classifica uma descrição bruta em (categoria, produto_agrupado)."""
    norm = normalize_text(descricao)
    for pattern, cat, group in COMPILED_RULES:
        if pattern.search(norm):
            return cat, group
    return "Outros", "Outros"


def read_csv_rows(path: Path) -> list[dict[str, str]]:
    """Lê um CSV UTF-8 com BOM em lista de dicionários."""
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f))


def write_csv(path: Path, fieldnames: list[str], rows: list[dict[str, Any]]) -> None:
    """Escreve lista de dicionários em CSV UTF-8 com BOM."""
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
    max_width: int = 50,
    min_width: int = 10,
) -> None:
    """Ajusta larguras das colunas com base no conteúdo."""
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = max((len(str(cell.value)) if cell.value is not None else 0) for cell in col)
        ws.column_dimensions[col_letter].width = max(min_width, min(longest + 3, max_width))


def build_grouped_data(
    raw_items: list[dict[str, str]],
) -> tuple[list[dict[str, Any]], list[dict[str, Any]], list[dict[str, Any]]]:
    """Gera itens anotados, resumo por produto agrupado e resumo por categoria."""
    annotated: list[dict[str, Any]] = []
    prod_agg: dict[tuple[str, str], dict[str, Any]] = defaultdict(
        lambda: {"compras": 0, "unidades": 0.0, "valor": 0.0, "descs": set()}
    )
    cat_agg: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"produtos": set(), "compras": 0, "valor": 0.0}
    )

    total_spend = 0.0
    for r in raw_items:
        qty = float(r["quantidade"])
        unit_val = float(r["valor_unitario"])
        tot_val = round(float(r["valor_total_item"]), 2)
        cat, group = classify_product(r["descricao"])
        desc_clean = re.sub(r"\s+", " ", r["descricao"]).strip()

        total_spend += tot_val
        annotated.append(
            {
                "data": r["data"],
                "hora": r["hora"],
                "mes": r["mes"],
                "emitente_csv": r["emitente_csv"],
                "numero_nota": r["numero_nota"],
                "chave_acesso": r["chave_acesso"],
                "categoria": cat,
                "produto_agrupado": group,
                "descricao": desc_clean,
                "quantidade": qty,
                "unidade": r["unidade"],
                "valor_unitario": unit_val,
                "valor_total_item": tot_val,
                "formas_pagamento": r["formas_pagamento"],
            }
        )

        p = prod_agg[(cat, group)]
        p["compras"] += 1
        p["unidades"] += qty
        p["valor"] += tot_val
        p["descs"].add(desc_clean.upper())

        c = cat_agg[cat]
        c["produtos"].add(group)
        c["compras"] += 1
        c["valor"] += tot_val

    total_spend = round(total_spend, 2)

    prod_summary: list[dict[str, Any]] = []
    for (cat, group), d in sorted(prod_agg.items(), key=lambda x: (-x[1]["valor"], x[0][1])):
        val = round(d["valor"], 2)
        descs_sorted = sorted(d["descs"])
        prod_summary.append(
            {
                "categoria": cat,
                "produto_agrupado": group,
                "qtd_compras": d["compras"],
                "qtd_total_unidades": round(d["unidades"], 3),
                "valor_total_gasto": val,
                "percentual_do_total": round(val / total_spend, 6) if total_spend else 0.0,
                "preco_medio_por_compra": round(val / d["compras"], 2) if d["compras"] else 0.0,
                "qtd_descricoes_unicas": len(descs_sorted),
                "descricoes_agrupadas": " | ".join(descs_sorted),
            }
        )

    cat_summary: list[dict[str, Any]] = []
    for cat, d in sorted(cat_agg.items(), key=lambda x: (-x[1]["valor"], x[0])):
        val = round(d["valor"], 2)
        cat_summary.append(
            {
                "categoria": cat,
                "qtd_produtos_distintos": len(d["produtos"]),
                "qtd_compras": d["compras"],
                "valor_total_gasto": val,
                "percentual_do_total": round(val / total_spend, 6) if total_spend else 0.0,
            }
        )

    return annotated, prod_summary, cat_summary


def export_excel(
    xlsx_path: Path,
    annotated_items: list[dict[str, Any]],
    prod_summary: list[dict[str, Any]],
    cat_summary: list[dict[str, Any]],
    note_rows: list[dict[str, str]],
) -> Path:
    """Atualiza compras_2026.xlsx com as 5 abas agrupadas e originais."""
    wb = openpyxl.Workbook()

    # Aba 1: Produtos Agrupados
    ws_prod = wb.active
    ws_prod.title = "Produtos Agrupados"
    prod_headers = [
        "categoria",
        "produto_agrupado",
        "qtd_compras",
        "qtd_total_unidades",
        "valor_total_gasto",
        "percentual_do_total",
        "preco_medio_por_compra",
        "qtd_descricoes_unicas",
        "descricoes_agrupadas",
    ]
    ws_prod.append(prod_headers)
    for row in prod_summary:
        ws_prod.append([row[h] for h in prod_headers])
    style_header_row(ws_prod)
    ws_prod.freeze_panes = "A2"
    ws_prod.auto_filter.ref = f"A1:{get_column_letter(len(prod_headers))}{max(1, len(prod_summary) + 1)}"
    for r_idx in range(2, len(prod_summary) + 2):
        ws_prod.cell(r_idx, 4).number_format = QTY_FMT
        ws_prod.cell(r_idx, 5).number_format = CURRENCY_FMT
        ws_prod.cell(r_idx, 6).number_format = PCT_FMT
        ws_prod.cell(r_idx, 7).number_format = CURRENCY_FMT
    auto_fit_columns(ws_prod, max_width=65)

    # Aba 2: Categorias
    ws_cat = wb.create_sheet("Categorias")
    cat_headers = [
        "categoria",
        "qtd_produtos_distintos",
        "qtd_compras",
        "valor_total_gasto",
        "percentual_do_total",
    ]
    ws_cat.append(cat_headers)
    for row in cat_summary:
        ws_cat.append([row[h] for h in cat_headers])
    style_header_row(ws_cat)
    ws_cat.freeze_panes = "A2"
    ws_cat.auto_filter.ref = f"A1:{get_column_letter(len(cat_headers))}{max(1, len(cat_summary) + 1)}"
    for r_idx in range(2, len(cat_summary) + 2):
        ws_cat.cell(r_idx, 4).number_format = CURRENCY_FMT
        ws_cat.cell(r_idx, 5).number_format = PCT_FMT
    auto_fit_columns(ws_cat)

    # Aba 3: Itens Comprados (com categoria e produto_agrupado)
    ws_items = wb.create_sheet("Itens Comprados")
    item_headers = [
        "data",
        "hora",
        "mes",
        "emitente_csv",
        "numero_nota",
        "chave_acesso",
        "categoria",
        "produto_agrupado",
        "descricao",
        "quantidade",
        "unidade",
        "valor_unitario",
        "valor_total_item",
        "formas_pagamento",
    ]
    ws_items.append(item_headers)
    for row in annotated_items:
        ws_items.append([row[h] for h in item_headers])
    style_header_row(ws_items)
    ws_items.freeze_panes = "A2"
    ws_items.auto_filter.ref = f"A1:{get_column_letter(len(item_headers))}{max(1, len(annotated_items) + 1)}"
    for r_idx in range(2, len(annotated_items) + 2):
        ws_items.cell(r_idx, 10).number_format = QTY_FMT
        ws_items.cell(r_idx, 12).number_format = CURRENCY_FMT
        ws_items.cell(r_idx, 13).number_format = CURRENCY_FMT
    auto_fit_columns(ws_items)

    # Aba 4: Notas Fiscais
    ws_notes = wb.create_sheet("Notas Fiscais")
    note_headers = list(note_rows[0].keys()) if note_rows else []
    if note_headers:
        ws_notes.append(note_headers)
        money_names = {
            "soma_itens",
            "valor_total_sefaz",
            "valor_descontos",
            "valor_acrescimos",
            "valor_csv",
            "diferenca_conferencia",
        }
        int_names = {"qtd_itens"}
        for row in note_rows:
            vals: list[Any] = []
            for h in note_headers:
                v = row[h]
                if h in money_names:
                    vals.append(float(v) if v != "" else 0.0)
                elif h in int_names:
                    vals.append(int(v) if v != "" else 0)
                else:
                    vals.append(v)
            ws_notes.append(vals)
        style_header_row(ws_notes)
        ws_notes.freeze_panes = "A2"
        ws_notes.auto_filter.ref = f"A1:{get_column_letter(len(note_headers))}{max(1, len(note_rows) + 1)}"
        url_col = note_headers.index("url_consulta") + 1 if "url_consulta" in note_headers else None
        money_cols = [note_headers.index(c) + 1 for c in money_names if c in note_headers]
        for r_idx in range(2, len(note_rows) + 2):
            for c_idx in money_cols:
                ws_notes.cell(r_idx, c_idx).number_format = CURRENCY_FMT
            if url_col:
                cell = ws_notes.cell(r_idx, url_col)
                if cell.value:
                    cell.hyperlink = str(cell.value)
                    cell.font = LINK_FONT
        auto_fit_columns(ws_notes)

    # Aba 5: Resumo Geral
    ws_res = wb.create_sheet("Resumo Geral")
    ws_res.append(["Indicador", "Valor"])
    style_header_row(ws_res)

    nfce_ok = [n for n in note_rows if n.get("status") == "ok"]
    nfe_55 = [n for n in note_rows if n.get("status") == "requer_govbr_nfe_mod55"]
    kpis: list[tuple[str, Any, str | None]] = [
        ("Total de notas no CSV", len(note_rows), "#,##0"),
        ("NFC-e (modelo 65) extraídas", len(nfce_ok), "#,##0"),
        ("NF-e (modelo 55) pendentes (gov.br/hCaptcha)", len(nfe_55), "#,##0"),
        ("Total de itens extraídos", len(annotated_items), "#,##0"),
        ("Produtos agrupados distintos", len(prod_summary), "#,##0"),
        ("Categorias distintas", len(cat_summary), "#,##0"),
        ("Total bruto dos itens extraídos", round(sum(i["valor_total_item"] for i in annotated_items), 2), CURRENCY_FMT),
        ("Total líquido NFC-e (CSV)", round(sum(float(n["valor_csv"]) for n in nfce_ok), 2), CURRENCY_FMT),
        ("Total de descontos nas NFC-e", round(sum(float(n["valor_descontos"]) for n in nfce_ok), 2), CURRENCY_FMT),
        ("Total geral nas 122 notas (CSV)", round(sum(float(n["valor_csv"]) for n in note_rows), 2), CURRENCY_FMT),
    ]
    for label, val, fmt in kpis:
        ws_res.append([label, val])
        if fmt:
            ws_res.cell(ws_res.max_row, 2).number_format = fmt

    ws_res.append([])
    ws_res.append(["Resumo Mensal", "Qtd Notas", "Qtd Itens", "Valor Total (CSV)", "Descontos (NFC-e)"])
    style_header_row(ws_res, ws_res.max_row)
    monthly: dict[str, dict[str, Any]] = defaultdict(lambda: {"notas": 0, "itens": 0, "valor": 0.0, "desc": 0.0})
    for n in note_rows:
        m = n.get("mes") or "Sem data"
        monthly[m]["notas"] += 1
        monthly[m]["itens"] += int(n.get("qtd_itens") or 0)
        monthly[m]["valor"] += float(n.get("valor_csv") or 0)
        monthly[m]["desc"] += float(n.get("valor_descontos") or 0)
    for m in sorted(monthly):
        d = monthly[m]
        ws_res.append([m, d["notas"], d["itens"], round(d["valor"], 2), round(d["desc"], 2)])
        r = ws_res.max_row
        ws_res.cell(r, 4).number_format = CURRENCY_FMT
        ws_res.cell(r, 5).number_format = CURRENCY_FMT

    ws_res.append([])
    ws_res.append(["Estabelecimento (CSV)", "Qtd Notas", "Qtd Itens", "Valor Total (CSV)"])
    style_header_row(ws_res, ws_res.max_row)
    by_store: dict[str, dict[str, Any]] = defaultdict(lambda: {"notas": 0, "itens": 0, "valor": 0.0})
    for n in note_rows:
        s = n.get("emitente_csv") or "Desconhecido"
        by_store[s]["notas"] += 1
        by_store[s]["itens"] += int(n.get("qtd_itens") or 0)
        by_store[s]["valor"] += float(n.get("valor_csv") or 0)
    for s, d in sorted(by_store.items(), key=lambda x: x[1]["valor"], reverse=True):
        ws_res.append([s, d["notas"], d["itens"], round(d["valor"], 2)])
        ws_res.cell(ws_res.max_row, 4).number_format = CURRENCY_FMT

    ws_res.append([])
    ws_res.append(["Top 25 Produtos Agrupados", "Categoria", "Qtd Compras", "Valor Total Gasto", "% do Total"])
    style_header_row(ws_res, ws_res.max_row)
    for p in prod_summary[:25]:
        ws_res.append(
            [
                p["produto_agrupado"],
                p["categoria"],
                p["qtd_compras"],
                p["valor_total_gasto"],
                p["percentual_do_total"],
            ]
        )
        r = ws_res.max_row
        ws_res.cell(r, 4).number_format = CURRENCY_FMT
        ws_res.cell(r, 5).number_format = PCT_FMT

    auto_fit_columns(ws_res, max_width=55)

    try:
        wb.save(xlsx_path)
        return xlsx_path
    except PermissionError:
        fallback = xlsx_path.with_name(f"{xlsx_path.stem}_agrupado{xlsx_path.suffix}")
        wb.save(fallback)
        return fallback


def main() -> None:
    base_dir = Path(__file__).resolve().parent
    raw_items = read_csv_rows(base_dir / "itens_comprados.csv")
    note_rows = read_csv_rows(base_dir / "notas_resumo.csv")

    annotated, prod_summary, cat_summary = build_grouped_data(raw_items)

    item_fields = [
        "data",
        "hora",
        "mes",
        "emitente_csv",
        "numero_nota",
        "chave_acesso",
        "categoria",
        "produto_agrupado",
        "descricao",
        "quantidade",
        "unidade",
        "valor_unitario",
        "valor_total_item",
        "formas_pagamento",
    ]
    prod_fields = [
        "categoria",
        "produto_agrupado",
        "qtd_compras",
        "qtd_total_unidades",
        "valor_total_gasto",
        "percentual_do_total",
        "preco_medio_por_compra",
        "qtd_descricoes_unicas",
        "descricoes_agrupadas",
    ]

    write_csv(base_dir / "itens_agrupados.csv", item_fields, annotated)
    write_csv(base_dir / "produtos_agrupados_resumo.csv", prod_fields, prod_summary)
    saved_xlsx = export_excel(
        base_dir / "compras_2026.xlsx",
        annotated,
        prod_summary,
        cat_summary,
        note_rows,
    )

    outros_count = sum(1 for r in annotated if r["produto_agrupado"] == "Outros")
    print(f"Itens processados: {len(annotated)}")
    print(f"Produtos agrupados distintos: {len(prod_summary)}")
    print(f"Categorias distintas: {len(cat_summary)}")
    print(f"Itens em 'Outros': {outros_count}")
    print(f"Planilha salva em: {saved_xlsx}")


if __name__ == "__main__":
    main()
