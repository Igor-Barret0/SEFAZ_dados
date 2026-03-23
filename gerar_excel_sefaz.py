"""
gerar_excel_sefaz.py
Gera o arquivo Excel com 4 abas estruturadas para Power BI.

Dependência: pip install openpyxl
Uso:         python gerar_excel_sefaz.py
"""

from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─── DADOS ────────────────────────────────────────────────────────────────────
GERAL_TOTAL = 668

subsecretarias = [
    {
        "sigla": "SE", "nome": "Secretaria Executiva", "total": 29,
        "superintendencias": [
            {"nome": "ASINT – Assessoria Institucional",        "total": 3,   "gerencias": ["GEDIC – Ger. de Desenvolvimento Institucional: 1"]},
            {"nome": "Assessoria de Comunicação",               "total": 10,  "gerencias": []},
            {"nome": "SUINT – Sup. de Integridade Pública",     "total": 6,   "gerencias": []},
            {"nome": "SURIS – Sup. de Riscos Institucionais",   "total": 1,   "gerencias": []},
        ],
    },
    {
        "sigla": "SRE", "nome": "Subsecretaria da Receita Estadual", "total": 464,
        "superintendencias": [
            {"nome": "ASSPAF – Assessoria de Pesquisa e Análise Fiscal",          "total": 5,   "gerencias": []},
            {"nome": "SUCOF – Sup. de Recuperação de Crédito e Cont. Fiscal",     "total": 32,  "gerencias": ["GECAP – Acomp. de Processos: 9","GECRET – Créd. Tributário: 5","GEDAT – Dívida Ativa: 13"]},
            {"nome": "SUFI – Sup. de Fiscalização e Atendimento",                 "total": 361, "gerencias": ["CEAC/SEFAZ – Atendimento ao Contribuinte: 60","GERAF – Auditoria ICMS: 80","GERAT – Trânsito de Mercadorias: 142","GIPVA – Auditoria IPVA: 10","GITCMD – Auditoria ITCMD: 9"]},
            {"nome": "SUPLAF – Sup. de Planejamento Fiscal e Arrecadação",        "total": 44,  "gerencias": ["GERPLAF – Planej. Fiscal: 18","GEINF – Informações Fiscais: 12","GERAR – Arrecadação: 8"]},
            {"nome": "SUTRI – Sup. de Tributação Estadual",                       "total": 19,  "gerencias": ["GELEG – Legislação Tributária: 6","GEROT – Orientação Tributária: 8","GEREF – Reforma Tributária: 1"]},
        ],
    },
    {
        "sigla": "SGTD", "nome": "Subsec. de Governança e Transformação Digital", "total": 105,
        "superintendencias": [
            {"nome": "SUCEF – Sup. de Contratos e Execução Financeira",            "total": 24,  "gerencias": ["GEFIN – Finanças: 13","GERAC – Aquisições e Contratos: 9"]},
            {"nome": "SUGEP – Sup. de Gestão de Pessoas",                          "total": 16,  "gerencias": ["GERP – Pessoal: 9","GEDIC: 1"]},
            {"nome": "SUPAG – Sup. de Administração Geral",                        "total": 49,  "gerencias": ["GEINFRA – Infraestrutura: 15","GEMAP – Material e Patrimônio: 11","GESAD – Serviços Administrativos: 5","GETRANS – Transportes: 13"]},
            {"nome": "SUPLAN – Sup. de Planejamento e Modernização Institucional", "total": 7,   "gerencias": ["GPTI – Políticas de TI: 2"]},
            {"nome": "SUTEC – Sup. da Tecnologia da Informação",                   "total": 7,   "gerencias": []},
        ],
    },
    {
        "sigla": "SIR", "nome": "Subsecretaria de Integridade e Riscos", "total": 4,
        "superintendencias": [
            {"nome": "ASINT – Assessoria Institucional",       "total": 3,  "gerencias": []},
            {"nome": "SURIS – Sup. de Riscos Institucionais",  "total": 1,  "gerencias": []},
        ],
    },
    {
        "sigla": "STE", "nome": "Subsecretaria do Tesouro Estadual", "total": 66,
        "superintendencias": [
            {"nome": "SUFI – Sup. de Fiscalização (Tesouro)",      "total": 1,  "gerencias": ["GEFIS – Controle Fiscal: 1"]},
            {"nome": "SUFIP – Sup.-Geral de Finanças Públicas",    "total": 55, "gerencias": ["GEADP – Análise da Despesa: 20","GEDIF – Dívida Pública: 10","GEMAC – Monitor. Contábil: 7","GENOC – Normas Contábeis: 5","GESFE – Sist. de Finanças: 3","GETES – Tesouraria Estadual: 4","GEDEPE – Desp. com Pessoal: 1"]},
            {"nome": "SUPFI – Sup. de Política Fiscal",            "total": 9,  "gerencias": ["GEDOM – Diretrizes Orçamentárias: 5","GEFIS – Controle Fiscal: 2"]},
        ],
    },
]

# ─── HELPERS ──────────────────────────────────────────────────────────────────
def parse_ger(g: str) -> dict:
    """'NOME – Desc: 9' → {nome, sigla, qtd}"""
    if ":" not in g:
        return {"nome": g.strip(), "sigla": "", "qtd": 0}
    nome, qtd = g.rsplit(":", 1)
    nome  = nome.strip()
    sigla = nome.split("–")[0].strip().split(" ")[0]
    return {"nome": nome, "sigla": sigla, "qtd": int(qtd.strip())}

def sup_sigla(sup_nome: str) -> str:
    return sup_nome.split("–")[0].strip().split(" ")[0]

def pct(part, total):
    return round(part / total * 100, 2) if total else 0

# ─── ESTILOS ──────────────────────────────────────────────────────────────────
NAVY   = "0C266A"
GOLD   = "F5A623"
WHITE  = "FFFFFF"
LIGHT  = "EEF2FF"

header_font  = Font(name="Segoe UI", bold=True, color=WHITE, size=10)
header_fill  = PatternFill("solid", fgColor=NAVY)
header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

row_font     = Font(name="Segoe UI", size=9)
row_align    = Alignment(vertical="center")
alt_fill     = PatternFill("solid", fgColor=LIGHT)

thin = Side(style="thin", color="CCCCCC")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header(ws, row, cols):
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font  = header_font
        cell.fill  = header_fill
        cell.alignment = header_align
        cell.border = border

def style_row(ws, row, cols, alternate=False):
    fill = alt_fill if alternate else None
    for col in range(1, cols + 1):
        cell = ws.cell(row=row, column=col)
        cell.font      = row_font
        cell.alignment = row_align
        cell.border    = border
        if fill:
            cell.fill = fill

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def freeze(ws, cell="A2"):
    ws.freeze_panes = cell

def auto_filter(ws, ref):
    ws.auto_filter.ref = ref

# ─── ABA 1 — Dados Flat ───────────────────────────────────────────────────────
def build_flat(wb):
    ws = wb.create_sheet("Dados_Flat")
    headers = ["Subsecretaria","Sigla_Sub","Superintendência","Sigla_Sup",
               "Gerência","Sigla_Ger","Servidores","% da Sub","% do Total"]
    ws.append(headers)
    style_header(ws, 1, len(headers))

    r = 2
    for s in subsecretarias:
        for sup in s["superintendencias"]:
            ss = sup_sigla(sup["nome"])
            if not sup["gerencias"]:
                ws.append([s["nome"], s["sigla"], sup["nome"], ss,
                           "(sem gerência)", "", sup["total"],
                           pct(sup["total"], s["total"]), pct(sup["total"], GERAL_TOTAL)])
                style_row(ws, r, len(headers), r % 2 == 0)
                r += 1
            else:
                for g in sup["gerencias"]:
                    pg = parse_ger(g)
                    ws.append([s["nome"], s["sigla"], sup["nome"], ss,
                               pg["nome"], pg["sigla"], pg["qtd"],
                               pct(pg["qtd"], s["total"]), pct(pg["qtd"], GERAL_TOTAL)])
                    style_row(ws, r, len(headers), r % 2 == 0)
                    r += 1

    set_col_widths(ws, [38, 9, 45, 9, 40, 10, 12, 11, 11])
    ws.row_dimensions[1].height = 30
    freeze(ws)
    auto_filter(ws, f"A1:I{r-1}")

# ─── ABA 2 — Resumo por Subsecretaria ────────────────────────────────────────
def build_resumo(wb):
    ws = wb.create_sheet("Resumo_Subsecretaria")
    headers = ["Subsecretaria","Sigla","Servidores","% do Total","Nº Superintendências","Nº Gerências"]
    ws.append(headers)
    style_header(ws, 1, len(headers))

    for i, s in enumerate(subsecretarias, 2):
        n_ger = sum(len(sup["gerencias"]) for sup in s["superintendencias"])
        ws.append([s["nome"], s["sigla"], s["total"], pct(s["total"], GERAL_TOTAL),
                   len(s["superintendencias"]), n_ger])
        style_row(ws, i, len(headers), i % 2 == 0)

    r_total = len(subsecretarias) + 2
    ws.append(["TOTAL GERAL", "", GERAL_TOTAL, 100.0, "", ""])
    total_row = ws[r_total]
    for cell in total_row:
        cell.font = Font(name="Segoe UI", bold=True, size=10, color=NAVY)
        cell.fill = PatternFill("solid", fgColor="FFF3CD")
        cell.border = border

    set_col_widths(ws, [38, 8, 12, 12, 20, 12])
    ws.row_dimensions[1].height = 30
    freeze(ws)

# ─── ABA 3 — Por Superintendência ─────────────────────────────────────────────
def build_sup(wb):
    ws = wb.create_sheet("Por_Superintendencia")
    headers = ["Subsecretaria","Sigla_Sub","Superintendência","Sigla_Sup",
               "Servidores","% da Sub","% do Total","Nº Gerências"]
    ws.append(headers)
    style_header(ws, 1, len(headers))

    r = 2
    for s in subsecretarias:
        for sup in s["superintendencias"]:
            ws.append([s["nome"], s["sigla"], sup["nome"], sup_sigla(sup["nome"]),
                       sup["total"], pct(sup["total"], s["total"]),
                       pct(sup["total"], GERAL_TOTAL), len(sup["gerencias"])])
            style_row(ws, r, len(headers), r % 2 == 0)
            r += 1

    set_col_widths(ws, [38, 9, 46, 9, 12, 11, 11, 13])
    ws.row_dimensions[1].height = 30
    freeze(ws)
    auto_filter(ws, f"A1:H{r-1}")

# ─── ABA 4 — Por Gerência ─────────────────────────────────────────────────────
def build_ger(wb):
    ws = wb.create_sheet("Por_Gerencia")
    headers = ["Subsecretaria","Sigla_Sub","Superintendência","Sigla_Sup",
               "Gerência","Sigla_Ger","Servidores","% da Super","% do Total"]
    ws.append(headers)
    style_header(ws, 1, len(headers))

    r = 2
    for s in subsecretarias:
        for sup in s["superintendencias"]:
            for g in sup["gerencias"]:
                pg = parse_ger(g)
                ws.append([s["nome"], s["sigla"], sup["nome"], sup_sigla(sup["nome"]),
                           pg["nome"], pg["sigla"], pg["qtd"],
                           pct(pg["qtd"], sup["total"]), pct(pg["qtd"], GERAL_TOTAL)])
                style_row(ws, r, len(headers), r % 2 == 0)
                r += 1

    set_col_widths(ws, [38, 9, 46, 9, 40, 10, 12, 12, 11])
    ws.row_dimensions[1].height = 30
    freeze(ws)
    auto_filter(ws, f"A1:I{r-1}")

# ─── MAIN ─────────────────────────────────────────────────────────────────────
def main():
    wb = Workbook()
    wb.remove(wb.active)  # remove aba padrão

    build_flat(wb)
    build_resumo(wb)
    build_sup(wb)
    build_ger(wb)

    filename = f"SEFAZ_Quadro_Pessoal_{date.today().strftime('%d_%m_%Y')}.xlsx"
    wb.save(filename)
    print(f"✅ Arquivo gerado: {filename}")
    print(f"   Abas: Dados_Flat | Resumo_Subsecretaria | Por_Superintendencia | Por_Gerencia")

if __name__ == "__main__":
    main()
