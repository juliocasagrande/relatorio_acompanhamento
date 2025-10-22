### 1 - Configurações e caminho
from pathlib import Path
from datetime import datetime, timedelta
import pandas as pd

BASE_DIR   = Path.cwd()
EXCEL_PATH = BASE_DIR / "Dados.xlsm"
OUT_DIR    = BASE_DIR / "saida_relatorio"
OUT_DIR.mkdir(exist_ok=True)

HTML_PATH  = OUT_DIR / "Relatorio.html"
PDF_PATH   = OUT_DIR / "Relatorio.pdf"
LOG_PATH   = OUT_DIR / "Relatorio_log.txt"

SCALE_FACTOR = 0.82
MARGEM_ESQ = "15px"
MARGEM_DIR = "15px"

SHEET_QUERY = "query"
SHEET_META  = "Dados"
CELL_MES    = "B2"
CELL_ANO    = "C2"

DEBUG_LOG = True
def log(msg: str):
    if DEBUG_LOG:
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(f"{ts} | {msg}\n")
    print(msg)

assert EXCEL_PATH.exists(), f"Excel não encontrado: {EXCEL_PATH}"
log("Config OK.")

### 2 - Helpers
import re
from datetime import datetime, timedelta
import unicodedata

def excel_serial_to_date(v):
    if pd.isna(v): return None
    if isinstance(v, (pd.Timestamp, datetime)): return v.date()
    if isinstance(v, (int, float)):
        base = datetime(1899, 12, 30)
        return (base + timedelta(days=float(v))).date()
    s = str(v).strip()
    if re.fullmatch(r"\d{2}/\d{2}/\d{4}", s):
        d, m, y = s.split("/")
        return datetime(int(y), int(m), int(d)).date()
    try:
        return pd.to_datetime(s, dayfirst=True).date()
    except Exception:
        return None

def money_to_float(v):
    if pd.isna(v): return None
    if isinstance(v, (int, float)): return float(v)
    s = str(v).strip().replace("R$", "").replace(" ", "").replace(".", "").replace(",", ".")
    try:
        return float(s)
    except:
        return None

def fmt_brl(v):
    if v is None or pd.isna(v):  # << aqui está o ajuste!
        return "-"
    try:
        return "R$ " + f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except:
        return "-"

def fmt_date_br(d):
    if d is None: return "-"
    try: return pd.to_datetime(d).strftime("%d/%m/%Y")
    except: return "-"

def trat(v):
    if v is None: return "-"
    s = str(v).strip()
    return s if s else "-"

def normalize_colname(name):
    if not isinstance(name, str): return ""
    name = name.strip().lower()
    name = "".join(ch for ch in unicodedata.normalize("NFD", name) if unicodedata.category(ch) != "Mn")
    return name

def area_class(area: str) -> str:
    a = (area or "").lower()
    if "elétr" in a or "eletr" in a: return "el"
    if "mecân" in a or "mecan" in a: return "mec"
    if "confiab" in a: return "con"
    if "civil" in a: return "civil"
    if "automa" in a: return "auto"
    return ""

def saldo_class(si_val, si_saldo) -> str:
    try:
        si_val = float(si_val if si_val not in [None, "-"] else 0.0)
        si_saldo = float(si_saldo if si_saldo not in [None, "-"] else 0.0)
        if si_val <= 0: return ""
        if si_saldo < 0.1 * si_val: return "warn"
        if si_saldo < 0.3 * si_val: return "warn2"
        return ""
    except:
        return ""

log("Helpers OK.")

### 3 - Ler dados do Excel
log(f"Lendo Excel: {EXCEL_PATH.name}")

df_meta = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_META, header=None)
mes_texto = str(df_meta.iloc[1, 1]).strip() if df_meta.shape[0] > 1 else ""
ano_texto = str(df_meta.iloc[1, 2]).strip() if df_meta.shape[1] > 2 else ""
if not mes_texto: mes_texto = datetime.now().strftime("%B")
if not ano_texto: ano_texto = datetime.now().strftime("%Y")
log(f"Mês={mes_texto} | Ano={ano_texto}")

df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_QUERY)
df.columns = [normalize_colname(c) for c in df.columns]

colmap = {
    "UHE":         "uhe",
    "AREA":        "area",
    "PROJ":        "projeto/atividade",
    "PROJRES":     "projeto",
    "FORN":        "fornecedor",
    "GEST":        "gestor",
    "PP":          "pp/contrato",
    "VENC":        "vencimento",
    "VAL_CONTR":   "valor contrato",
    "REAL_CONTR":  "realizado contrato",
    "SALDO_CONTR": "saldo contrato",
    "VAL_SI":      "valor si",
    "REAL_SI":     "realizado si",
    "SALDO_SI":    "saldo si",
    "RESUMO":      "resumo",
    "NAT":         "natureza",
    "EMPRESA":     "empresa"
}

missing = [k for k, v in colmap.items() if v not in df.columns]
if missing:
    log(f"[ALERTA] Colunas ausentes no Excel: {missing}")

norm = pd.DataFrame({k: df.get(v) for k, v in colmap.items()})
norm["VENC"] = norm["VENC"].apply(excel_serial_to_date)

for col in ["VAL_CONTR", "REAL_CONTR", "VAL_SI", "REAL_SI", "SALDO_CONTR", "SALDO_SI"]:
    norm[col] = norm[col].apply(money_to_float)

# Renomear colunas para consistência com HTML
norm = norm.rename(columns={
    "VAL_CONTR": "VAL",
    "REAL_CONTR": "REAL",
    "VAL_SI": "SI",
    "REAL_SI": "REALSI",
    "SALDO_CONTR": "SALDO",
    "SALDO_SI": "SALDO_SI"
})

log(f"Linhas carregadas: {len(norm)}")
log("DEBUG: Primeiros valores normalizados")
log(norm[["VAL", "REAL", "SALDO", "SI", "REALSI", "SALDO_SI"]].head(5).to_string())

### 4 - Filtrar próximos 12 meses
today = datetime.now().date()
limite_2m, limite_6m, limite_12m = today + timedelta(days=60), today + timedelta(days=180), today + timedelta(days=365)

prox12 = norm.dropna(subset=["VENC"]).copy()
prox12 = prox12[prox12["VENC"] < limite_12m].sort_values(by="VENC").reset_index(drop=True)

def due_class(vdate):
    if vdate < limite_2m: return "due-2"
    if vdate <= limite_6m: return "due-6"
    return "due-12"

prox12["DUE_CLASS"] = prox12["VENC"].apply(due_class)
log(f"Projetos com vencimento em < 12 meses: {len(prox12)}")

### 5 - Agrupar por UHE e Área
grouped = {}
for _, row in norm.iterrows():
    u, a = trat(row["UHE"]), trat(row["AREA"])
    grouped.setdefault(u, {}).setdefault(a, []).append(row)

for uhe in grouped:
    for area in grouped[uhe]:
        dfa = pd.DataFrame(grouped[uhe][area])
        if not dfa.empty:
            dfa = dfa.sort_values(by="VAL", ascending=False, na_position="last")
        grouped[uhe][area] = dfa.reset_index(drop=True)

log(f"UHEs: {len(grouped)}")

### 6 - Gerar HTML
def build_html(norm_df, grouped_dict, prox12_df, mes_texto, ano_texto):
    mes_ano = f"{mes_texto} de {ano_texto}"
    template = r"""
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<title>Relatório Mensal - Projetos</title>
<link rel="preconnect" href="https://cdnjs.cloudflare.com" crossorigin>
<link rel="preconnect" href="https://cdn.jsdelivr.net" crossorigin>
<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/5.15.4/css/all.min.css" crossorigin="anonymous" referrerpolicy="no-referrer">
<link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/@fortawesome/fontawesome-free@5.15.4/css/all.min.css" crossorigin="anonymous" referrerpolicy="no-referrer">
<script defer src="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/5.15.4/js/all.min.js" crossorigin="anonymous"></script>
<style>
@page {
  size: A3 landscape;
  margin: 5mm;
}
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;600;700&display=swap');
:root{--scale:<<SCALE_FACTOR>>;--base:calc(11pt*var(--scale));--ink:#0f172a;--muted:#475569;--line:#e2e8f0;--bg:#fff;--chip:#0b5cab;--el:#0ea5e9;--mec:#f59e0b;--con:#10b981;--civil:#ef4444;--auto:#8b5cf6;--due2:#fde2e2;--due6:#ffe8c7;--due12:#fff5c2;}
.fa,.fas{font-family:'Font Awesome 5 Free','FontAwesome' !important;font-weight:900 !important;font-style:normal;}
.pill i,.kv .k i{display:inline-block;width:1.05em;text-align:center;margin-right:.35em}
*{box-sizing:border-box}
html,body{margin:0;padding:0;background:#fff;color:var(--ink);font:400 var(--base)/1.45 'Inter',system-ui,-apple-system,Segoe UI,Roboto,Arial}
h1{font-size:calc(34pt*var(--scale));margin:0 0 8px;color:#0b5cab}
h2{font-size:calc(22pt*var(--scale));margin:26px 0 12px}
h3{font-size:calc(12pt*var(--scale));margin:8px 0;color:var(--muted);font-weight:600}
p{margin:0 0 6px}
.container {
  margin: 0 5mm;
}
.lead{color:var(--muted)}
.section-title{margin:18px 0 10px;padding-bottom:6px;border-bottom:2px solid var(--line);break-after:avoid;page-break-after:avoid;}
.cover{height:100vh;display:flex;flex-direction:column;justify-content:center;margin:0 15px;page-break-after:always;}
table{width:100%;border-collapse:separate;border-spacing:0 6px}
thead th{text-align:left;font-weight:700;font-size:calc(10pt*var(--scale));padding:8px 10px;background:#f8fafc;border:1px solid var(--line);border-bottom:2px solid var(--line)}
tbody td{background:#fff;border:1px solid var(--line);padding:8px 10px;font-size:calc(10pt*var(--scale))}
tr.due-2 td{background:var(--due2)!important}tr.due-6 td{background:var(--due6)!important}tr.due-12 td{background:var(--due12)!important}
tr.due-2 td:first-child{border-left:6px solid #ef4444}tr.due-6 td:first-child{border-left:6px solid #f59e0b}tr.due-12 td:first-child{border-left:6px solid #eab308}

/* === GRID: um cartão por linha (sempre) === */
.grid{display:grid;grid-template-columns:1fr;gap:10px;break-inside:avoid;page-break-inside:avoid}

/* Cards */
.card{background:var(--bg);border:1px solid var(--line);border-left:6px solid var(--line);border-radius:10px;padding:10px 12px;box-shadow:0 2px 6px rgba(15,23,42,.04);break-inside:avoid;page-break-inside:avoid}
.meta{display:flex;gap:8px;flex-wrap:wrap;margin:4px 0 2px}
.pill{display:inline-flex;align-items:center;gap:6px;font-size:calc(9pt*var(--scale));color:var(--muted);background:#f8fafc;border:1px solid var(--line);border-radius:999px;padding:4px 9px}
.kv{display:grid;grid-template-columns:220px 1fr 180px 1fr;column-gap:14px;row-gap:8px;margin:6px 0 4px;align-items:start}
.kv .k{color:var(--muted);font-weight:600}
.kv .k,.kv .v{padding:3px 0}
.kv > :nth-child(n+3){border-top:1px dashed var(--line)}
.money{font-variant-numeric:tabular-nums}.warn{color:#b91c1c}.warn2{color:#b45309}.summary{font-size:calc(10pt*var(--scale));color:var(--ink)}
.card.el{border-left-color:var(--el)}.card.mec{border-left-color:var(--mec)}.card.con{border-left-color:var(--con)}.card.civil{border-left-color:var(--civil)}.card.auto{border-left-color:var(--auto)}
.chip{display:inline-block;font-weight:700;color:#fff;background:var(--chip);padding:6px 10px;border-radius:8px;font-size:calc(10pt*var(--scale));letter-spacing:.2px}
.subcard {
  border-radius: 8px;
  padding: 0.5rem 1rem 0.5rem 1rem;
  margin: 0;
}

.subcard-header {
  font-weight: bold;
  margin-bottom: 0.5rem;
  font-size: 0.95rem;
}

/* Configuração PDF */
@media print {
  .no-break {
    page-break-inside: avoid;
    break-inside: avoid;
  }

  .page-break {
    page-break-after: always;
    break-after: page;
  }

  .cover {
    page-break-after: always;
    break-after: page;
  }

  .card, .subcard {
    page-break-inside: avoid;
    break-inside: avoid;
  }

  .row {
    page-break-inside: avoid;
    break-inside: avoid;
  }

  .content-container {
    page-break-inside: avoid;
    break-inside: avoid;
  }
}

</style>
</head>
<body>
<div class='cover'>
  <h1>Relatório Mensal <br> Acompanhamento de Projetos</h1>
  <h2><<MES_ANO>></h2>
  <h3 class='lead'>Relatório elaborado pela Engenharia de Manutenção</h3>
</div>
<div class='container'>
  <h2 class='section-title'>Introdução e Objetivo</h2>
  <p class='lead'>O objetivo deste relatório é apresentar a situação dos projetos em andamento, na área de engenharia da CTG Brasil. Os dados foram coletados e organizados com o intuito de manter todos os integrantes atualizados sobre os processos de cada área e usina.</p>
  <h2 class='section-title'>Projetos com Vencimento nos Próximos 12 Meses</h2>
  <table>
    <thead><tr><th>PP/CONTRATO</th><th>FORNECEDOR</th><th>GESTOR</th><th>Vencimento</th></tr></thead>
    <tbody>
<<TABLE_12>>
    </tbody>
  </table>
<<SECTIONS>>
</div>
</body>
</html>
""".strip()

    # --- tabela 12 meses ---
    from datetime import datetime, timedelta
    rows_12 = []
    for _, r in prox12_df.iterrows():
        vdate = r["VENC"]
        if vdate is None:
            continue
        if vdate < (datetime.now().date() + timedelta(days=60)):
            dcls = "due-2"
        elif vdate <= (datetime.now().date() + timedelta(days=180)):
            dcls = "due-6"
        else:
            dcls = "due-12"
        rows_12.append(
            f"<tr class='{dcls}'>"
            f"<td>{trat(r['PP'])}</td>"
            f"<td>{trat(r['FORN'])}</td>"
            f"<td>{trat(r['GEST'])}</td>"
            f"<td>{fmt_date_br(r['VENC'])}</td>"
            f"</tr>"
        )
    table_12 = "\n".join(rows_12)

    # --- seções por UHE/Área ---
    sections = []
    u_idx = 1
    for uhe, area_map in grouped_dict.items():
        sections.append(f"<h2 class='section-title'><span class='chip'>{u_idx} — {uhe}</span></h2>")
        a_idx = 1
        for area, dfa in area_map.items():
            sections.append(f"<h3 class='section-title'>{u_idx}.{a_idx} — {area}</h3>")
            sections.append("<div class='grid'>")  # <- um cartão por linha
            if isinstance(dfa, pd.DataFrame) and not dfa.empty:
                for _, row in dfa.iterrows():
                    cls_area = area_class(trat(row.get('AREA')))
                    si_cls   = saldo_class(row.get('SI'), row.get('SALDO'))
                    resumo   = str(trat(row.get('RESUMO')))
                    # Define a cor da borda de acordo com a disciplina
                    cor_borda = {
                        "el": "#0ea5e9",     # elétrica
                        "mec": "#f59e0b",    # mecânica
                        "con": "#10b981",    # confiabilidade
                        "civil": "#ef4444",  # civil
                        "auto": "#8b5cf6",   # automação
                    }.get(cls_area, "#0b5cab")  # fallback padrão azul CTG
                    # Natureza vai nas pills do topo
                    natureza = trat(row.get('NAT'))
                    sections.append(f"""
<div class='card {cls_area}'>
  <div class='meta'>
    <span class='pill'><i class='fas fa-landmark'></i> {trat(row.get('UHE'))}</span>
    <span class='pill'><i class='fas fa-tags'></i> {trat(row.get('AREA'))}</span>
    <span class='pill'><i class='fas fa-file-contract'></i> {trat(row.get('PP'))}</span>
    <span class='pill'><i class='fas fa-user-tie'></i> {trat(row.get('GEST'))}</span>
    <span class='pill'><i class='fas fa-industry'></i> {trat(row.get('FORN'))}</span>
    <span class='pill'><i class='fas fa-tag'></i> {natureza}</span>
  </div>
  <h3>{trat(row.get('PROJ'))}</h3>
  <p class='summary'>{trat(row.get('PROJRES'))}</p>

  <!-- Linha isolada: Vencimento (alinhada com cards) -->
  <div class='subcard' style="flex: 1; min-width: 320px; border: 1.5px solid {cor_borda}55;">
    <div class='kv' style="grid-template-columns: 160px 1fr;">
      <div class='k'><i class='fas fa-calendar-alt'></i> Vencimento</div>
      <div class='v'>{fmt_date_br(row.get('VENC'))}</div>
    </div>
  </div>

  <!-- Novo layout com dois cards internos -->
  <div style="display: flex; gap: 16px; margin-top: 0.75rem; flex-wrap: wrap;">

    <!-- Card: Informações do Contrato -->
    <div class='subcard' style="flex: 1; min-width: 320px; border: 1.5px solid {cor_borda}55;">
      <div class='subcard-header'>Informações do Contrato</div>
      <div class='kv' style="grid-template-columns: 160px 1fr;">
        <div class='k'><i class='fas fa-dollar-sign'></i> Valor Contrato</div>
        <div class='v money'>{fmt_brl(row.get('VAL'))}</div>
        <div class='k'><i class='fas fa-check-circle'></i> Realizado Contrato</div>
        <div class='v money'>{fmt_brl(row.get('REAL'))}</div>
        <div class='k'><i class='fas fa-balance-scale'></i> Saldo Contrato</div>
        <div class='v money'>{fmt_brl(row.get('SALDO'))}</div>
      </div>
    </div>

    <!-- Card: Informações da SI -->
    <div class='subcard' style="flex: 1; min-width: 320px; border: 1.5px solid {cor_borda}55;">
      <div class='subcard-header'>Informações da SI</div>
      <div class='kv' style="grid-template-columns: 160px 1fr;">
        <div class='k'><i class='fas fa-wallet'></i> Valor da SI</div>
        <div class='v money'>{fmt_brl(row.get('SI'))}</div>
        <div class='k'><i class='fas fa-check-circle'></i> Realizado SI</div>
        <div class='v money'>{fmt_brl(row.get('REALSI'))}</div>
        <div class='k'><i class='fas fa-balance-scale'></i> Saldo SI</div>
        <div class='v money {si_cls}'>{fmt_brl(row.get('SALDO_SI'))}</div>
      </div>
    </div>

  </div>
  <div class='subcard' style="flex: 1; min-width: 320px; border: 1.5px solid {cor_borda}55; margin-top: 0.75rem;">
    <p><strong><i class='fas fa-tasks'></i> Resumo das atividades</strong></p>
    <p class='summary' style='white-space: pre-line; font-size:0.95rem'>{resumo}</p>
  </div>
</div>

""")
            sections.append("</div>")
            a_idx += 1
        u_idx += 1

    html = (
        template
        .replace("<<MARGEM_DIR>>", MARGEM_DIR)
        .replace("<<MARGEM_ESQ>>", MARGEM_ESQ)
        .replace("<<SCALE_FACTOR>>", str(SCALE_FACTOR))
        .replace("<<MES_ANO>>", mes_ano)
        .replace("<<TABLE_12>>", table_12)
        .replace("<<SECTIONS>>", "\n".join(sections))
    )
    return html

### 7 - Executar e salvar
html = build_html(norm, grouped, prox12, mes_texto, ano_texto)
log(f"HTML montado: {len(html)} caracteres")

def save_utf8_no_bom(path: Path, content: str):
    with open(path, "wb") as f:
        f.write(content.encode("utf-8"))

save_utf8_no_bom(HTML_PATH, html)
log(f"HTML salvo em: {HTML_PATH.resolve()}")

# --- 8. Geração de PDF com Playwright ---
from playwright.sync_api import sync_playwright

def export_pdf_with_playwright(html_path: str, pdf_path: str):
    from playwright.sync_api import sync_playwright
    import time

    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page()
        page.goto(f"file:///{html_path}")
        time.sleep(2)

        page.pdf(
            path=pdf_path,
            format="A3",
            print_background=True,
            landscape=True,
            margin={"top": "5px", "bottom": "5px", "left": "5px", "right": "5px"}
        )
        browser.close()
log("Finalizado exportação para PDF com Playwright.")

# Executa a exportação
export_pdf_with_playwright(HTML_PATH, PDF_PATH)
