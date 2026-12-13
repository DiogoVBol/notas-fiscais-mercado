# Análise de Notas Fiscais de Mercado (SEFAZ RS / Nota Fiscal Gaúcha — 2026)

Pipeline completo em Python para **baixar automaticamente NFC-e na SEFAZ RS** a partir do CSV exportado do programa **Nota Fiscal Gaúcha**, extrair cada item comprado, **agrupar variações de nomes de produtos** (ex.: `REFR COCA COLA`, `REFR PEPSI TWIST`, `BIPACK CCOFT` → `Refrigerante`) e gerar **relatórios interativos em HTML** e **planilha Excel formatada**.

<img width="800" height="508" alt="tomate_var" src="https://github.com/user-attachments/assets/c0a206ad-cbf0-4475-b21d-2eb4ec48e557" />

---

## O que foi feito

1. **Coleta automatizada na SEFAZ RS (`baixar_notas.py`):**
   - Lê o CSV exportado da Nota Fiscal Gaúcha (`122` notas de `01/01/2026` a `30/11/2026`).
   - Consulta as **NFC-e (modelo 65)** no endpoint público da SEFAZ RS (`SAT-WEB-NFE-NFC_1.asp` → `SAT-WEB-NFE-NFC_2.asp`) com cache local em HTML, retentativas com *backoff* exponencial e controle de taxa.
   - Faz conferência automática entre `soma dos itens - descontos + acréscimos` e o valor líquido informado no CSV (`100%` das `112` NFC-e extraídas conferiram com diferença `<= R$ 0,05`).
   - Registra separadamente **1 NFC-e indisponível na SEFAZ RS** e **9 NF-e (modelo 55)** cujo portal moderno (SVRS) exige autenticação `gov.br` + `hCaptcha` (sem tentativa de contorno).

2. **Normalização e agrupamento de produtos (`agrupar_produtos.py`):**
   - Converte **1.247 itens** (**604 descrições truncadas de cupom fiscal**) em **142 tipos canônicos de produtos** organizados em **13 categorias** — com **0 itens** em `Outros` e fechamento exato (**R$ 18.294,13** brutos).
   - Exporta os dados estruturados em CSV e em um arquivo Excel (`5` abas: `Produtos Agrupados`, `Categorias`, `Itens Comprados`, `Notas Fiscais` e `Resumo Geral`).

3. **Dashboard temporal interativo (`gerar_relatorio_html.py` → `analise_compras_2026.html`):**
   - Evolução mensal (Jan–Nov/2026) com variação mês a mês, descontos e volume de compras.
   - Mapa de calor **Categoria × Mês** e gráfico empilhado/comparativo com filtro de categorias.
   - Painel *drill-down* dos produtos que dominam cada categoria.
   - Detecção de picos anômalos por categoria vs média mensal, maiores compras individuais e curvas de variação de preço unitário ao longo do ano.

4. **Análise estatística de economia por período do mês (`gerar_analise_periodo_html.py`):**
   - Script para testar via reamostragem (*permutation tests*) se há diferença real de preço entre 1ª e 2ª quinzena, semanas do mês (`Sem 1` a `Sem 4`) e dias da semana (excluindo `Vestuário`, `Papelaria e Embalagem` e notas com grandes resgates).

5. **Anonimização para publicação (`anonimizar_dados.py`):**
   - Remove CPF, nome completo, CNPJ/IE do emitente, endereço, protocolo, número de nota e chaves de acesso de 44 dígitos, substituindo cada chave por um identificador neutro (`NOTA-001` .. `NOTA-122`) na pasta `dados_anonimizados/`.

---

## Principais Resultados (Jan–Nov/2026)

| Indicador | Resultado |
|---|---|
| Notas no CSV original | **122** (113 NFC-e mod. 65 + 9 NF-e mod. 55) |
| NFC-e extraídas e conciliadas | **112 / 113** (`1` indisponível na SEFAZ RS) |
| Total de itens extraídos | **1.247 itens** (`604` descrições únicas → `142` produtos agrupados) |
| Total bruto dos itens (NFC-e) | **R$ 18.294,13** (`R$ 974,31` em descontos) |
| Total líquido (122 notas no CSV) | **R$ 17.936,72** (`R$ 17.319,82` nas 112 NFC-e) |
| Mês de maior gasto / menor gasto | **Nov/26 (R$ 2.873,86)** / **Fev/26 (R$ 722,40)** |

### Destaques por categoria e preços
- **Líderes dentro das categorias:** **Frango** (`36%` em *Carnes, Aves e Peixes*), **Queijo** (`51%` em *Frios e Laticínios*), **Chocolate / Bombom** (`44%` em *Doces e Snacks*), **Café** (`40%` em *Padaria e Café da Manhã*), **Água Mineral** (`37%` em *Bebidas*) e **Lasanha Congelada** (`46%` em *Congelados e Prontos*).
- **Maiores variações reais de preço unitário em 2026:** **Tomate** (`R$ 4,95 → R$ 24,99/kg`, `+404,8%`), **Cebola** (`R$ 2,99 → R$ 8,99/kg`, `+200,7%`), **Chocolate Nestlé Trio** (`R$ 4,70 → R$ 11,19`, `+138,1%`) e **Brócolis Híbrido** (`R$ 2,94 → R$ 6,99`, `+137,8%`).
- **Economia por período do mês (análise estatística sem Vestuário/Papelaria e sem resgates > R$ 50):**
  - **1ª vs 2ª quinzena:** empate técnico no preço de etiqueta (`p = 0,934` intra-mês) e nos descontos comuns de caixa (`p = 0,746`).
  - **Por semana dentro do mesmo mês:** a **Semana 1 (dias 1–7)** foi significativamente mais cara (`+3,12%`) do que a **Semana 2 (dias 8–14: `-1,97%`, `p = 0,0043`)** e a **Semana 4 (dias 22–31: `-1,26%`, `p = 0,0513`)** (`p = 0,0073` comparando Sem. 1 contra dias 8–31).
  - **Por dia da semana:** em *Hortifrúti e Ovos*, compras na **quarta-feira** ficaram **`-8,70%`** abaixo da média anual (mediana `-11,08%`).

---

## Estrutura do Repositório

```text
.
├── baixar_notas.py                 # Coleta NFC-e na SEFAZ RS e exporta CSV/XLSX
├── agrupar_produtos.py             # Normaliza e agrupa os itens em 142 produtos / 13 categorias
├── gerar_relatorio_html.py         # Gera o dashboard temporal (analise_compras_2026.html)
├── gerar_analise_periodo_html.py   # Análise estatística por período do mês e dia da semana
├── anonimizar_dados.py             # Gera os datasets anonimizados em dados_anonimizados/
├── analise_compras_2026.html       # Relatório HTML interativo da análise temporal 2026
├── dados_anonimizados/
│   ├── compras_2026_anon.xlsx      # Planilha formatada com 5 abas (sem chaves ou dados pessoais)
│   ├── itens_agrupados_anon.csv    # 1.247 itens classificados com nota_id neutro
│   ├── notas_resumo_anon.csv       # Resumo das 122 notas com nota_id neutro
│   └── produtos_agrupados_resumo.csv
├── requirements.txt
├── .gitignore
└── README.md
```

---

## Como Reproduzir com Suas Próprias Notas

1. Exporte o CSV de notas fiscais no portal da **Nota Fiscal Gaúcha** e salve como `Nota Fiscal Gaúcha.csv` na raiz do projeto.
2. Instale as dependências:
   ```bash
   pip install -r requirements.txt
   ```
3. Execute o pipeline na ordem:
   ```bash
   python baixar_notas.py
   python agrupar_produtos.py
   python gerar_relatorio_html.py
   python gerar_analise_periodo_html.py
   python anonimizar_dados.py
   ```
4. Abra `analise_compras_2026.html` (ou `compras_2026.xlsx`) no navegador/Excel.

---

## Privacidade e Dados Anonimizados

Os arquivos brutos (`notas_html/`, `Nota Fiscal Gaúcha.csv`, `itens_comprados.csv`, `itens_agrupados.csv`, `notas_resumo.csv` e `compras_2026.xlsx`) estão listados no `.gitignore` para evitar exposição de CPF, nome completo e chaves de acesso de 44 dígitos. Apenas os scripts, o relatório agregado `analise_compras_2026.html` e os arquivos anonimizados em `dados_anonimizados/` são versionados no repositório.
