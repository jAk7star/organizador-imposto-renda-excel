import csv
import datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import PieChart, BarChart, Reference
from openpyxl.chart.label import DataLabelList


BASE_DIR = Path(__file__).resolve().parent
CSV_BANCOS = BASE_DIR / "dados" / "bancos_apoio.csv"
OUTPUT_XLSX = BASE_DIR / "organizador_irpf.xlsx"

# Paleta de Cores (Design System)
COLOR_CANVAS = "F8FAFC"
COLOR_BANNER = "0F172A"
COLOR_SECTION = "1E3A8A"
COLOR_SUBHEADER = "334155"
COLOR_ACTIVE_NAV = "2563EB"
COLOR_CALC = "E2E8F0"
COLOR_GREEN = "DCFCE7"
COLOR_GREEN_TEXT = "166534"
COLOR_WARN = "FEF3C7"
COLOR_WARN_TEXT = "92400E"
COLOR_WHITE = "FFFFFF"
COLOR_TEXT = "1E293B"
COLOR_MUTED = "64748B"

FILL_CANVAS = PatternFill("solid", fgColor=COLOR_CANVAS)
FILL_BANNER = PatternFill("solid", fgColor=COLOR_BANNER)
FILL_SECTION = PatternFill("solid", fgColor=COLOR_SECTION)
FILL_SUBHEADER = PatternFill("solid", fgColor=COLOR_SUBHEADER)
FILL_ACTIVE_NAV = PatternFill("solid", fgColor=COLOR_ACTIVE_NAV)
FILL_CALC = PatternFill("solid", fgColor=COLOR_CALC)
FILL_INPUT = PatternFill("solid", fgColor=COLOR_WHITE)
FILL_GREEN = PatternFill("solid", fgColor=COLOR_GREEN)
FILL_WARN = PatternFill("solid", fgColor=COLOR_WARN)

FONT_BANNER = Font(name="Calibri", size=16, bold=True, color=COLOR_WHITE)
FONT_SUBBANNER = Font(name="Calibri", size=10, italic=True, color="CBD5E1")
FONT_SECTION = Font(name="Calibri", size=11, bold=True, color=COLOR_WHITE)
FONT_SUBHEADER = Font(name="Calibri", size=10, bold=True, color=COLOR_WHITE)
FONT_NAV_ACTIVE = Font(name="Calibri", size=10, bold=True, color=COLOR_WHITE)
FONT_NAV_IDLE = Font(name="Calibri", size=10, bold=True, color=COLOR_TEXT)
FONT_LINK = Font(name="Calibri", size=9, bold=True, color="1D4ED8", underline="single")
FONT_LABEL = Font(name="Calibri", size=10, bold=True, color=COLOR_TEXT)
FONT_BODY = Font(name="Calibri", size=10, color=COLOR_TEXT)
FONT_INPUT = Font(name="Calibri", size=10, bold=True, color=COLOR_BANNER)
FONT_CALC = Font(name="Calibri", size=10, bold=True, color="334155")
FONT_KPI = Font(name="Calibri", size=13, bold=True, color=COLOR_GREEN_TEXT)
FONT_KPI_BLUE = Font(name="Calibri", size=13, bold=True, color=COLOR_SECTION)
FONT_MUTED = Font(name="Calibri", size=9, italic=True, color=COLOR_MUTED)

BORDER_THIN = Border(
    left=Side(style="thin", color="94A3B8"),
    right=Side(style="thin", color="94A3B8"),
    top=Side(style="thin", color="94A3B8"),
    bottom=Side(style="thin", color="94A3B8"),
)
BORDER_INPUT = Border(
    left=Side(style="medium", color=COLOR_ACTIVE_NAV),
    right=Side(style="medium", color=COLOR_ACTIVE_NAV),
    top=Side(style="medium", color=COLOR_ACTIVE_NAV),
    bottom=Side(style="medium", color=COLOR_ACTIVE_NAV),
)
BORDER_NAV = Border(
    left=Side(style="thin", color="CBD5E1"),
    right=Side(style="thin", color="CBD5E1"),
    top=Side(style="thin", color="CBD5E1"),
    bottom=Side(style="thin", color="CBD5E1"),
)

FMT_CURRENCY = '"R$ "#,##0.00'
FMT_CPF = '000"."000"."000"-"00'
FMT_CNPJ = '00"."000"."000"/"0000"-"00'
FMT_CEP = '00000"-"000'
FMT_PHONE = '"("00") "00000"-"0000'
FMT_TITULO = '0000" "0000" "0000'
FMT_DATE = "dd/mm/yyyy"

NAV_TABS = [
    ("RESUMO", "1. Painel Resumo"),
    ("TITULAR", "2. Dados do Titular"),
    ("INFORMES", "3. Informes Bancários"),
    ("NOTAS", "4. Notas e Operações"),
    ("APOIO", "5. Tabelas de Apoio"),
]

QUICK_LINKS = [
    ("Meu Imposto de Renda", "https://www.gov.br/receitafederal/pt-br/assuntos/meu-imposto-de-renda"),
    ("Portal e-CAC", "https://cav.receita.fazenda.gov.br/"),
    ("Consulta Restituição", "https://www.restituicao.receita.fazenda.gov.br/"),
    ("Tabelas IRPF (Gov.br)", "https://www.gov.br/receitafederal/pt-br/assuntos/meu-imposto-de-renda/tabelas"),
]


def load_bancos():
    with open(CSV_BANCOS, mode="r", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def style_range(ws, min_col, min_row, max_col, max_row, fill=None, border=None, font=None, alignment=None, num_format=None):
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(r, c)
            if fill is not None:
                cell.fill = fill
            if border is not None:
                cell.border = border
            if font is not None:
                cell.font = font
            if alignment is not None:
                cell.alignment = alignment
            if num_format is not None:
                cell.number_format = num_format


def setup_base_chrome(ws, active_sheet_name, title, subtitle):
    ws.views.sheetView[0].showGridLines = False

    # Fundo geral
    style_range(ws, 1, 1, 14, 34, fill=FILL_CANVAS)

    # Banner superior (B2:M3)
    ws.merge_cells("B2:M2")
    ws["B2"] = title
    style_range(ws, 2, 2, 13, 2, fill=FILL_BANNER, font=FONT_BANNER, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[2].height = 28

    ws.merge_cells("B3:M3")
    ws["B3"] = subtitle
    style_range(ws, 2, 3, 13, 3, fill=FILL_BANNER, font=FONT_SUBBANNER, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[3].height = 18
    ws.row_dimensions[4].height = 10

    # Barra lateral de navegação (B5:C20)
    ws.merge_cells("B5:C5")
    ws["B5"] = "NAVEGAÇÃO"
    style_range(ws, 2, 5, 3, 5, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[5].height = 22

    for idx, (sheet_name, label) in enumerate(NAV_TABS, start=6):
        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
        c = ws.cell(idx, 2, label)
        c.hyperlink = f"#'{sheet_name}'!A1"
        is_active = (sheet_name == active_sheet_name)
        style_range(
            ws,
            2,
            idx,
            3,
            idx,
            fill=FILL_ACTIVE_NAV if is_active else FILL_CALC,
            font=FONT_NAV_ACTIVE if is_active else FONT_NAV_IDLE,
            border=BORDER_NAV,
            alignment=Alignment(horizontal="left", vertical="center", indent=1),
        )
        ws.row_dimensions[idx].height = 22

    ws.row_dimensions[11].height = 10

    # Links rápidos (B12:C16)
    ws.merge_cells("B12:C12")
    ws["B12"] = "LINKS RÁPIDOS"
    style_range(ws, 2, 12, 3, 12, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[12].height = 22

    for idx, (label, url) in enumerate(QUICK_LINKS, start=13):
        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=3)
        c = ws.cell(idx, 2, label)
        c.hyperlink = url
        style_range(
            ws,
            2,
            idx,
            3,
            idx,
            fill=FILL_INPUT,
            font=FONT_LINK,
            border=BORDER_NAV,
            alignment=Alignment(horizontal="left", vertical="center", indent=1),
        )
        ws.row_dimensions[idx].height = 20

    # Legenda visual (B18:C20)
    ws.merge_cells("B18:C18")
    ws["B18"] = "LEGENDA VISUAL"
    style_range(ws, 2, 18, 3, 18, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[18].height = 20

    ws.merge_cells("B19:C19")
    ws["B19"] = "Branco + Azul = Editável"
    style_range(ws, 2, 19, 3, 19, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[19].height = 20

    ws.merge_cells("B20:C20")
    ws["B20"] = "Cinza = Automático"
    style_range(ws, 2, 20, 3, 20, fill=FILL_CALC, font=FONT_CALC, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[20].height = 20

    # Larguras padrão da barra lateral
    ws.column_dimensions["A"].width = 2.5
    ws.column_dimensions["B"].width = 13
    ws.column_dimensions["C"].width = 13
    ws.column_dimensions["D"].width = 2.5


def configure_print(ws, print_area):
    ws.print_area = print_area
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.25
    ws.page_margins.bottom = 0.25


def build_apoio(ws, bancos):
    setup_base_chrome(
        ws,
        "APOIO",
        "ORGANIZADOR IRPF — TABELAS DE APOIO & REGRAS FISCAIS",
        "Base bancária (bancos_apoio), listas de validação, parâmetros legais e paleta de cores",
    )

    # Bloco 1: bancos_apoio (E5:H21)
    ws.merge_cells("E5:H5")
    ws["E5"] = "1. BASE DE INSTITUIÇÕES FINANCEIRAS (bancos_apoio)"
    style_range(ws, 5, 5, 8, 5, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    headers_bancos = ["Instituição", "COMPE", "Tipo", "CNPJ"]
    for idx, h in enumerate(headers_bancos, start=5):
        c = ws.cell(6, idx, h)
        c.fill = FILL_SUBHEADER
        c.font = FONT_SUBHEADER
        c.border = BORDER_THIN
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 21

    for r_idx, row in enumerate(bancos, start=7):
        ws.cell(r_idx, 5, row["Instituicao"]).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.cell(r_idx, 6, row["Codigo_COMPE"]).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r_idx, 7, row["Tipo_Instituicao"]).alignment = Alignment(horizontal="center", vertical="center")
        c_cnpj = ws.cell(r_idx, 8, int(row["CNPJ"]))
        c_cnpj.number_format = FMT_CNPJ
        c_cnpj.alignment = Alignment(horizontal="center", vertical="center")
        for col_i in range(5, 9):
            cell = ws.cell(r_idx, col_i)
            cell.fill = FILL_INPUT if r_idx % 2 == 1 else PatternFill("solid", fgColor="F1F5F9")
            cell.font = FONT_BODY
            cell.border = BORDER_THIN
        ws.row_dimensions[r_idx].height = 20

    # Bloco 2: Listas de Validação (J5:M12)
    ws.merge_cells("J5:M5")
    ws["J5"] = "2. LISTAS DE VALIDAÇÃO (MENUS SUSPENSOS)"
    style_range(ws, 10, 5, 13, 5, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    list_headers = ["Ocupações", "Categorias Notas", "Categ. Dedutíveis", "Status Doc."]
    for idx, h in enumerate(list_headers, start=10):
        c = ws.cell(6, idx, h)
        c.fill = FILL_SUBHEADER
        c.font = FONT_SUBHEADER
        c.border = BORDER_THIN
        c.alignment = Alignment(horizontal="center", vertical="center")

    ocupacoes = [
        "Empregado CLT",
        "Autônomo / Liberal",
        "Empresário / Sócio",
        "MEI",
        "Servidor Público",
        "Aposentado / Outros",
    ]
    categ_notas = [
        "FII (Fundos Imobiliários)",
        "Ações / ETFs",
        "NFS-e / Serviços",
        "Aluguel / Outros",
    ]
    categ_dedut = [
        "Saúde / Médico",
        "Educação / Instrução",
        "Dependente Legal",
        "Previdência PGBL",
        "Pensão Alimentícia",
    ]
    status_docs = ["Conferido", "Pendente", "Isento / N/A"]

    for i in range(6):
        r_idx = 7 + i
        vals = [
            ocupacoes[i] if i < len(ocupacoes) else None,
            categ_notas[i] if i < len(categ_notas) else None,
            categ_dedut[i] if i < len(categ_dedut) else None,
            status_docs[i] if i < len(status_docs) else None,
        ]
        for col_offset, val in enumerate(vals):
            c = ws.cell(r_idx, 10 + col_offset, val)
            c.fill = FILL_INPUT if val is not None else FILL_CANVAS
            c.font = FONT_BODY
            c.border = BORDER_THIN if val is not None else Border()
            c.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    # Bloco 3: Parâmetros Legais IRPF (J16:M21)
    ws.merge_cells("J16:M16")
    ws["J16"] = "3. PARÂMETROS LEGAIS IRPF (EXERCÍCIO 2026)"
    style_range(ws, 10, 16, 13, 16, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.row_dimensions[16].height = 22

    ws.merge_cells("J17:K17")
    ws["J17"] = "Parâmetro Fiscal"
    ws["L17"] = "Base"
    ws["M17"] = "Limite / Valor"
    style_range(ws, 10, 17, 13, 17, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[17].height = 21

    params = [
        ("Teto Desconto Simplificado (20%)", "Anual", 16754.34),
        ("Dedução por Dependente Legal", "Anual", 2275.08),
        ("Limite Despesa com Educação", "Anual", 3561.50),
        ("Faixa de Isenção Anual (Tabela)", "Anual", 28467.20),
    ]
    for idx, (label, base, valor) in enumerate(params, start=18):
        ws.merge_cells(start_row=idx, start_column=10, end_row=idx, end_column=11)
        ws.cell(idx, 10, label)
        style_range(ws, 10, idx, 11, idx, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
        c_base = ws.cell(idx, 12, base)
        c_base.fill = FILL_CALC
        c_base.font = FONT_BODY
        c_base.border = BORDER_THIN
        c_base.alignment = Alignment(horizontal="center", vertical="center")
        c_val = ws.cell(idx, 13, valor)
        c_val.fill = FILL_INPUT
        c_val.font = FONT_INPUT
        c_val.border = BORDER_INPUT
        c_val.number_format = FMT_CURRENCY
        c_val.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[idx].height = 21

    # Bloco 4: Design System / Paleta de Cores (J23:M29)
    ws.merge_cells("J23:M23")
    ws["J23"] = "4. DESIGN SYSTEM (PALETA DE CORES)"
    style_range(ws, 10, 23, 13, 23, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.row_dimensions[23].height = 22

    for idx, h in enumerate(["Elemento", "Código Hex", "Amostra", "Aplicação"], start=10):
        c = ws.cell(24, idx, h)
        c.fill = FILL_SUBHEADER
        c.font = FONT_SUBHEADER
        c.border = BORDER_THIN
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[24].height = 21

    palette = [
        ("Banner Principal", "#0F172A", "0F172A", "Cabeçalho das abas"),
        ("Seções / Títulos", "#1E3A8A", "1E3A8A", "Títulos dos blocos"),
        ("Ação / Borda Input", "#2563EB", "2563EB", "Aba ativa e inputs"),
        ("Célula Calculada", "#E2E8F0", "E2E8F0", "Campos automáticos"),
        ("Destaque Positivo", "#DCFCE7", "DCFCE7", "Totais e status OK"),
    ]
    for idx, (elem, hex_code, hex_raw, uso) in enumerate(palette, start=25):
        c1 = ws.cell(idx, 10, elem)
        c1.fill = FILL_INPUT
        c1.font = FONT_LABEL
        c1.border = BORDER_THIN
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c2 = ws.cell(idx, 11, hex_code)
        c2.fill = FILL_INPUT
        c2.font = FONT_BODY
        c2.border = BORDER_THIN
        c2.alignment = Alignment(horizontal="center", vertical="center")

        c3 = ws.cell(idx, 12, "")
        c3.fill = PatternFill("solid", fgColor=hex_raw)
        c3.border = BORDER_THIN

        c4 = ws.cell(idx, 13, uso)
        c4.fill = FILL_INPUT
        c4.font = FONT_BODY
        c4.border = BORDER_THIN
        c4.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[idx].height = 20

    widths = {
        "E": 29, "F": 10, "G": 19, "H": 20, "I": 2.5,
        "J": 22, "K": 23, "L": 21, "M": 20,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    configure_print(ws, "B2:M29")


def build_titular(ws):
    setup_base_chrome(
        ws,
        "TITULAR",
        "ORGANIZADOR IRPF — CADASTRO DO TITULAR & DESPESAS DEDUTÍVEIS",
        "Dados pessoais validados com máscaras numéricas, endereço e despesas com teto legal",
    )

    # Bloco 1: Dados Cadastrais (E5:M11)
    ws.merge_cells("E5:M5")
    ws["E5"] = "1. DADOS CADASTRAIS DO CONTRIBUINTE (EXEMPLO FICTÍCIO)"
    style_range(ws, 5, 5, 13, 5, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    # Row 6
    ws.merge_cells("E6:F6")
    ws["E6"] = "Nome Completo"
    style_range(ws, 5, 6, 6, 6, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("G6:I6")
    ws["G6"] = "Mariana Costa Ferreira"
    style_range(ws, 7, 6, 9, 6, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("J6:K6")
    ws["J6"] = "Data de Nascimento"
    style_range(ws, 10, 6, 11, 6, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("L6:M6")
    ws["L6"] = datetime.date(1991, 5, 14)
    style_range(ws, 12, 6, 13, 6, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"), num_format=FMT_DATE)
    ws.row_dimensions[6].height = 22

    # Row 7
    ws.merge_cells("E7:F7")
    ws["E7"] = "Nome da Mãe"
    style_range(ws, 5, 7, 6, 7, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("G7:I7")
    ws["G7"] = "Helena Costa Ferreira"
    style_range(ws, 7, 7, 9, 7, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("J7:K7")
    ws["J7"] = "Nacionalidade"
    style_range(ws, 10, 7, 11, 7, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("L7:M7")
    ws["L7"] = "Brasileira"
    style_range(ws, 12, 7, 13, 7, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[7].height = 22

    # Row 8: CPF e Título de Eleitor
    ws.merge_cells("E8:F8")
    ws["E8"] = "CPF (11 dígitos)"
    style_range(ws, 5, 8, 6, 8, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("G8:I8")
    ws["G8"] = 12345678909
    style_range(ws, 7, 8, 9, 8, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"), num_format=FMT_CPF)

    dv_cpf = DataValidation(type="whole", operator="between", formula1=10000000000, formula2=99999999999, allow_blank=False)
    dv_cpf.error = "Digite apenas os 11 números do CPF (sem pontos ou traço)."
    dv_cpf.errorTitle = "CPF Inválido"
    ws.add_data_validation(dv_cpf)
    dv_cpf.add("G8")

    ws.merge_cells("J8:K8")
    ws["J8"] = "Título de Eleitor"
    style_range(ws, 10, 8, 11, 8, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("L8:M8")
    ws["L8"] = 123456780132
    style_range(ws, 12, 8, 13, 8, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"), num_format=FMT_TITULO)
    ws.row_dimensions[8].height = 22

    # Row 9: Ocupação e Telefone
    ws.merge_cells("E9:F9")
    ws["E9"] = "Natureza da Ocupação"
    style_range(ws, 5, 9, 6, 9, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("G9:I9")
    ws["G9"] = "Empregado CLT"
    style_range(ws, 7, 9, 9, 9, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"))

    dv_ocup = DataValidation(type="list", formula1="=APOIO!$J$7:$J$12", allow_blank=False)
    ws.add_data_validation(dv_ocup)
    dv_ocup.add("G9")

    ws.merge_cells("J9:K9")
    ws["J9"] = "Telefone / Celular"
    style_range(ws, 10, 9, 11, 9, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("L9:M9")
    ws["L9"] = 11987654321
    style_range(ws, 12, 9, 13, 9, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"), num_format=FMT_PHONE)
    ws.row_dimensions[9].height = 22

    # Row 10: E-mail, Cônjuge, Retificadora
    ws.merge_cells("E10:F10")
    ws["E10"] = "E-mail"
    style_range(ws, 5, 10, 6, 10, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("G10:I10")
    ws["G10"] = "mariana.exemplo@email.com"
    style_range(ws, 7, 10, 9, 10, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("J10:K10")
    ws["J10"] = "Cônjuge / Retific.:"
    style_range(ws, 10, 10, 11, 10, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws["L10"] = "Sim"
    style_range(ws, 12, 10, 12, 10, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"))
    ws["M10"] = "Não"
    style_range(ws, 13, 10, 13, 10, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"))

    dv_simnao = DataValidation(type="list", formula1='"Sim,Não"', allow_blank=False)
    ws.add_data_validation(dv_simnao)
    dv_simnao.add("L10")
    dv_simnao.add("M10")
    ws.row_dimensions[10].height = 22

    # Row 11: Nota explicativa de máscaras e legendas de L10/M10
    ws.merge_cells("E11:K11")
    ws["E11"] = "Dica: em CPF, Título, Telefone e CEP digite apenas números; a máscara formata sozinha."
    ws["E11"].font = FONT_MUTED
    ws["E11"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws["L11"] = "↑ Cônjuge"
    ws["L11"].font = FONT_MUTED
    ws["L11"].alignment = Alignment(horizontal="center", vertical="center")
    ws["M11"] = "↑ Retificadora"
    ws["M11"].font = FONT_MUTED
    ws["M11"].alignment = Alignment(horizontal="center", vertical="center")

    # Bloco 2: Endereço Residencial (E13:M16)
    ws.merge_cells("E13:M13")
    ws["E13"] = "2. ENDEREÇO RESIDENCIAL"
    style_range(ws, 5, 13, 13, 13, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("E14:F14")
    ws["E14"] = "CEP"
    style_range(ws, 5, 14, 6, 14, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws["G14"] = 1310100
    style_range(ws, 7, 14, 7, 14, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"), num_format=FMT_CEP)
    ws.merge_cells("H14:I14")
    ws["H14"] = "Logradouro / Nº"
    style_range(ws, 8, 14, 9, 14, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("J14:M14")
    ws["J14"] = "Av. Paulista, 1000 - Apto 42"
    style_range(ws, 10, 14, 13, 14, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("E15:F15")
    ws["E15"] = "Bairro"
    style_range(ws, 5, 15, 6, 15, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("G15:I15")
    ws["G15"] = "Bela Vista"
    style_range(ws, 7, 15, 9, 15, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws["J15"] = "Cidade"
    style_range(ws, 10, 15, 10, 15, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("K15:L15")
    ws["K15"] = "São Paulo"
    style_range(ws, 11, 15, 12, 15, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws["M15"] = "SP"
    style_range(ws, 13, 15, 13, 15, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"))

    dv_uf = DataValidation(
        type="list",
        formula1='"AC,AL,AP,AM,BA,CE,DF,ES,GO,MA,MT,MS,MG,PA,PB,PR,PE,PI,RJ,RN,RS,RO,RR,SC,SP,SE,TO"',
        allow_blank=False,
    )
    ws.add_data_validation(dv_uf)
    dv_uf.add("M15")

    ws.merge_cells("E16:F16")
    ws["E16"] = "País"
    style_range(ws, 5, 16, 6, 16, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("G16:I16")
    ws["G16"] = "Brasil (01058)"
    style_range(ws, 7, 16, 9, 16, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("J16:K16")
    ws["J16"] = "Alterou endereço no ano?"
    style_range(ws, 10, 16, 11, 16, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.merge_cells("L16:M16")
    ws["L16"] = "Não"
    style_range(ws, 12, 16, 13, 16, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="center", vertical="center"))
    dv_simnao.add("L16")
    ws.row_dimensions[17].height = 10

    # Bloco 3: Dependentes e Despesas Dedutíveis (E19:M27)
    ws.merge_cells("E19:M19")
    ws["E19"] = "3. DEPENDENTES E DESPESAS DEDUTÍVEIS (COM APLICAÇÃO DE TETO LEGAL)"
    style_range(ws, 5, 19, 13, 19, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("E20:F20")
    ws["E20"] = "Beneficiário / Prestador"
    ws["G20"] = "CPF / CNPJ"
    ws["H20"] = "Categoria Dedutível"
    ws["I20"] = "Valor Pago"
    ws.merge_cells("J20:K20")
    ws["J20"] = "Valor Dedutível (c/ Teto)"
    ws["L20"] = "Comprovante"
    ws["M20"] = "Status"
    style_range(ws, 5, 20, 13, 20, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))

    deducoes = [
        ("Unimed Seguros Saúde", 44444444000199, FMT_CNPJ, "Saúde / Médico", 4850.00, "nf_unimed_2025.pdf", "Conferido"),
        ("FGV - Pós-Graduação", 33641663000144, FMT_CNPJ, "Educação / Instrução", 8400.00, "decl_fgv_2025.pdf", "Conferido"),
        ("Lucas Ferreira (Filho)", 98765432100, FMT_CPF, "Dependente Legal", 0.00, "certidao_lucas.pdf", "Conferido"),
        ("Clínica Dr. Rafael Silva", 22334455000188, FMT_CNPJ, "Saúde / Médico", 1200.00, "recibo_medico.pdf", "Pendente"),
        ("Brasilprev Seguros (PGBL)", 27665207000131, FMT_CNPJ, "Previdência PGBL", 7200.00, "informe_pgbl_2025.pdf", "Conferido"),
        (None, None, FMT_CPF, None, None, None, None),
    ]

    dv_cat_ded = DataValidation(type="list", formula1="=categorias_dedutiveis", allow_blank=True)
    dv_status = DataValidation(type="list", formula1="=status_doc", allow_blank=True)
    ws.add_data_validation(dv_cat_ded)
    ws.add_data_validation(dv_status)

    for i, (nome, doc, doc_fmt, cat, val_pago, comp, status) in enumerate(deducoes):
        r = 21 + i
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        ws.cell(r, 5, nome)
        style_range(ws, 5, r, 6, r, fill=FILL_INPUT, font=FONT_INPUT, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))

        c_doc = ws.cell(r, 7, doc)
        c_doc.fill = FILL_INPUT
        c_doc.font = FONT_BODY
        c_doc.border = BORDER_INPUT
        c_doc.number_format = doc_fmt
        c_doc.alignment = Alignment(horizontal="center", vertical="center")

        c_cat = ws.cell(r, 8, cat)
        c_cat.fill = FILL_INPUT
        c_cat.font = FONT_BODY
        c_cat.border = BORDER_INPUT
        c_cat.alignment = Alignment(horizontal="center", vertical="center")
        dv_cat_ded.add(c_cat)

        c_pago = ws.cell(r, 9, val_pago)
        c_pago.fill = FILL_INPUT
        c_pago.font = FONT_INPUT
        c_pago.border = BORDER_INPUT
        c_pago.number_format = FMT_CURRENCY
        c_pago.alignment = Alignment(horizontal="right", vertical="center")

        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        formula_ded = f'=IF(H{r}="","",IF(H{r}="Educação / Instrução",MIN(I{r},limite_educacao),IF(H{r}="Dependente Legal",deducao_dependente,I{r})))'
        ws.cell(r, 10, formula_ded)
        style_range(ws, 10, r, 11, r, fill=FILL_CALC, font=FONT_CALC, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)

        c_comp = ws.cell(r, 12, comp)
        c_comp.fill = FILL_INPUT
        c_comp.font = FONT_BODY
        c_comp.border = BORDER_INPUT
        c_comp.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c_st = ws.cell(r, 13, status)
        c_st.fill = FILL_WARN if status == "Pendente" else (FILL_GREEN if status == "Conferido" else FILL_INPUT)
        c_st.font = FONT_LABEL if status else FONT_BODY
        c_st.border = BORDER_INPUT
        c_st.alignment = Alignment(horizontal="center", vertical="center")
        dv_status.add(c_st)
        ws.row_dimensions[r].height = 21

    # Row 27: Total
    ws.merge_cells("E27:H27")
    ws["E27"] = "TOTAL DE DESPESAS DEDUTÍVEIS"
    style_range(ws, 5, 27, 8, 27, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws["I27"] = "=SUM(I21:I26)"
    style_range(ws, 9, 27, 9, 27, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)

    ws.merge_cells("J27:K27")
    ws["J27"] = "=SUM(J21:J26)"
    style_range(ws, 10, 27, 11, 27, fill=FILL_GREEN, font=FONT_KPI, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)

    ws.merge_cells("L27:M27")
    ws["L27"] = '=COUNTIF(M21:M26,"Conferido")&" OK / "&COUNTIF(M21:M26,"Pendente")&" pend."'
    style_range(ws, 12, 27, 13, 27, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[27].height = 23

    widths = {
        "E": 15, "F": 15, "G": 20, "H": 22, "I": 16,
        "J": 13, "K": 13, "L": 21, "M": 15,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    configure_print(ws, "B2:M28")


def build_informes(ws):
    setup_base_chrome(
        ws,
        "INFORMES",
        "ORGANIZADOR IRPF — CONTROLE BANCÁRIO & INFORMES DE RENDIMENTOS",
        "Seleção automática de Tipo e CNPJ via PROCV na base bancos_apoio e conferência de PDFs",
    )

    # Bloco 1: Informes de Rendimentos e Saldos Bancários (E5:M15)
    ws.merge_cells("E5:M5")
    ws["E5"] = "1. INFORMES DE RENDIMENTOS E SALDOS EM 31/12"
    style_range(ws, 5, 5, 13, 5, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    headers = [
        "Instituição Financeira",
        "Tipo",
        "CNPJ Fonte",
        "Saldo 31/12 Ant.",
        "Saldo 31/12 Atual",
        "Rend. Tributáveis",
        "Rend. Isentos",
        "IRRF Retido",
        "Status PDF",
    ]
    for idx, h in enumerate(headers, start=5):
        c = ws.cell(6, idx, h)
        c.fill = FILL_SUBHEADER
        c.font = FONT_SUBHEADER
        c.border = BORDER_THIN
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 22

    rows_data = [
        ("341 - Itaú Unibanco", 18500.00, 26400.00, 78500.00, 4200.00, 9450.00, "Conferido", "informe_itau_2025.pdf", "Conta salário + CDB + Poupança"),
        ("260 - Nu Pagamentos (Nubank)", 12000.00, 19800.00, 2100.00, 1850.00, 315.00, "Conferido", "informe_nubank_2025.pdf", "Conta digital + Caixinhas RDB"),
        ("102 - XP Investimentos", 45000.00, 68500.00, 6400.00, 8900.00, 960.00, "Conferido", "informe_xp_2025.pdf", "FIIs, Tesouro Direto e LCI/LCA"),
        ("208 - BTG Pactual", 22000.00, 34200.00, 4200.00, 5100.00, 630.00, "Conferido", "informe_btg_2025.pdf", "Custódia Ações, ETFs e CDB"),
        ("001 - Banco do Brasil", 9500.00, 11200.00, 5400.00, 1200.00, 410.00, "Pendente", "informe_bb_2025.pdf", "Aguardando download no app"),
        ("077 - Banco Inter", 6200.00, 8900.00, 1800.00, 1450.00, 270.00, "Conferido", "informe_inter_2025.pdf", "Conta corrente + CDB Liquidez"),
        (None, None, None, None, None, None, None, None, None),
        (None, None, None, None, None, None, None, None, None),
    ]

    dv_bancos = DataValidation(type="list", formula1="=lista_bancos", allow_blank=True)
    dv_status = DataValidation(type="list", formula1="=status_doc", allow_blank=True)
    ws.add_data_validation(dv_bancos)
    ws.add_data_validation(dv_status)

    for i, (inst, s_ant, s_atu, r_trib, r_isen, irrf, status, _, _) in enumerate(rows_data):
        r = 7 + i
        c_inst = ws.cell(r, 5, inst)
        c_inst.fill = FILL_INPUT
        c_inst.font = FONT_INPUT
        c_inst.border = BORDER_INPUT
        c_inst.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        dv_bancos.add(c_inst)

        c_tipo = ws.cell(r, 6, f'=IF(E{r}="","",VLOOKUP(E{r},tabela_bancos,3,FALSE))')
        c_tipo.fill = FILL_CALC
        c_tipo.font = FONT_CALC
        c_tipo.border = BORDER_THIN
        c_tipo.alignment = Alignment(horizontal="center", vertical="center")

        c_cnpj = ws.cell(r, 7, f'=IF(E{r}="","",VLOOKUP(E{r},tabela_bancos,4,FALSE))')
        c_cnpj.fill = FILL_CALC
        c_cnpj.font = FONT_CALC
        c_cnpj.border = BORDER_THIN
        c_cnpj.number_format = FMT_CNPJ
        c_cnpj.alignment = Alignment(horizontal="center", vertical="center")

        for col_i, val in zip(range(8, 13), [s_ant, s_atu, r_trib, r_isen, irrf]):
            c = ws.cell(r, col_i, val)
            c.fill = FILL_INPUT
            c.font = FONT_INPUT
            c.border = BORDER_INPUT
            c.number_format = FMT_CURRENCY
            c.alignment = Alignment(horizontal="right", vertical="center")

        c_st = ws.cell(r, 13, status)
        c_st.fill = FILL_WARN if status == "Pendente" else (FILL_GREEN if status == "Conferido" else FILL_INPUT)
        c_st.font = FONT_LABEL if status else FONT_BODY
        c_st.border = BORDER_INPUT
        c_st.alignment = Alignment(horizontal="center", vertical="center")
        dv_status.add(c_st)
        ws.row_dimensions[r].height = 21

    # Row 15: Total Geral
    ws.merge_cells("E15:G15")
    ws["E15"] = "TOTAL GERAL CONSOLIDADO"
    style_range(ws, 5, 15, 7, 15, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    for col_i in range(8, 13):
        col_let = get_column_letter(col_i)
        c = ws.cell(15, col_i, f"=SUM({col_let}7:{col_let}14)")
        c.fill = FILL_GREEN
        c.font = FONT_KPI if col_i in (9, 10) else FONT_LABEL
        c.border = BORDER_THIN
        c.number_format = FMT_CURRENCY
        c.alignment = Alignment(horizontal="right", vertical="center")

    c_m15 = ws.cell(15, 13, '=COUNTIF(M7:M14,"Conferido")&"/"&COUNTA(E7:E14)&" OK"')
    c_m15.fill = FILL_GREEN
    c_m15.font = FONT_LABEL
    c_m15.border = BORDER_THIN
    c_m15.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[15].height = 23

    # Bloco 2: Controle de Arquivos PDF & Evolução Patrimonial (E17:M26)
    ws.merge_cells("E17:M17")
    ws["E17"] = "2. RASTREABILIDADE DE ANEXOS PDF & EVOLUÇÃO DE SALDO"
    style_range(ws, 5, 17, 13, 17, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.row_dimensions[17].height = 22

    ws.merge_cells("E18:F18")
    ws["E18"] = "Evolução de Saldo no Ano:"
    style_range(ws, 5, 18, 6, 18, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws["G18"] = "=I15-H15"
    style_range(ws, 7, 18, 7, 18, fill=FILL_GREEN, font=FONT_KPI, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)

    ws.merge_cells("H18:I18")
    ws["H18"] = "Informes Conferidos:"
    style_range(ws, 8, 18, 9, 18, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws["J18"] = '=COUNTIF(M7:M14,"Conferido")'
    style_range(ws, 10, 18, 10, 18, fill=FILL_GREEN, font=FONT_KPI, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))

    ws.merge_cells("K18:L18")
    ws["K18"] = "Informes Pendentes:"
    style_range(ws, 11, 18, 12, 18, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws["M18"] = '=COUNTIF(M7:M14,"Pendente")'
    style_range(ws, 13, 18, 13, 18, fill=FILL_WARN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[18].height = 22

    ws["E20"] = "Instituição"
    ws.merge_cells("F20:H20")
    ws["F20"] = "Arquivo PDF de Referência"
    ws.merge_cells("I20:K20")
    ws["I20"] = "Conteúdo / Observações"
    ws.merge_cells("L20:M20")
    ws["L20"] = "Status do Informe"
    style_range(ws, 5, 20, 13, 20, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[20].height = 21

    for i in range(6):
        src_r = 7 + i
        dst_r = 21 + i
        _, _, _, _, _, _, status, pdf_name, obs = rows_data[i]
        c_e = ws.cell(dst_r, 5, f"=E{src_r}")
        c_e.fill = FILL_CALC
        c_e.font = FONT_BODY
        c_e.border = BORDER_THIN
        c_e.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        ws.merge_cells(start_row=dst_r, start_column=6, end_row=dst_r, end_column=8)
        ws.cell(dst_r, 6, pdf_name)
        style_range(ws, 6, dst_r, 8, dst_r, fill=FILL_INPUT, font=FONT_BODY, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))

        ws.merge_cells(start_row=dst_r, start_column=9, end_row=dst_r, end_column=11)
        ws.cell(dst_r, 9, obs)
        style_range(ws, 9, dst_r, 11, dst_r, fill=FILL_INPUT, font=FONT_BODY, border=BORDER_INPUT, alignment=Alignment(horizontal="left", vertical="center", indent=1))

        ws.merge_cells(start_row=dst_r, start_column=12, end_row=dst_r, end_column=13)
        ws.cell(dst_r, 12, f"=M{src_r}")
        style_range(
            ws,
            12,
            dst_r,
            13,
            dst_r,
            fill=FILL_WARN if status == "Pendente" else FILL_GREEN,
            font=FONT_LABEL,
            border=BORDER_THIN,
            alignment=Alignment(horizontal="center", vertical="center"),
        )
        ws.row_dimensions[dst_r].height = 20

    widths = {
        "E": 28, "F": 18, "G": 20, "H": 17, "I": 17,
        "J": 17, "K": 16, "L": 15, "M": 14,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    configure_print(ws, "B2:M27")


def build_notas(ws):
    setup_base_chrome(
        ws,
        "NOTAS",
        "ORGANIZADOR IRPF — NOTAS DE CORRETAGEM, NFS-E & LANÇAMENTOS",
        "Registro cronológico validado e consolidação automática por categoria (CONT.SE e SOMASE)",
    )

    # Bloco 1: Registro Cronológico (E5:M17)
    ws.merge_cells("E5:M5")
    ws["E5"] = "1. REGISTRO CRONOLÓGICO DE NOTAS E MOVIMENTAÇÕES"
    style_range(ws, 5, 5, 13, 5, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    headers = ["Data", "Mês", "Instituição", "Categoria", "Ativo / Descrição", "Qtd.", "Preço Unit.", "Taxas / IRRF", "Valor Líquido"]
    for idx, h in enumerate(headers, start=5):
        c = ws.cell(6, idx, h)
        c.fill = FILL_SUBHEADER
        c.font = FONT_SUBHEADER
        c.border = BORDER_THIN
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 22

    entries = [
        (datetime.date(2025, 1, 15), "102 - XP Investimentos", "FII (Fundos Imobiliários)", "HGLG11 (Compra)", 25, 156.40, 1.20),
        (datetime.date(2025, 2, 20), "102 - XP Investimentos", "FII (Fundos Imobiliários)", "XPML11 (Compra)", 30, 102.50, 0.95),
        (datetime.date(2025, 3, 10), "208 - BTG Pactual", "Ações / ETFs", "WEGE3 (Compra)", 100, 52.30, 1.85),
        (datetime.date(2025, 4, 18), "208 - BTG Pactual", "Ações / ETFs", "ITUB4 (Compra)", 120, 33.80, 1.50),
        (datetime.date(2025, 6, 5), "260 - Nu Pagamentos (Nubank)", "NFS-e / Serviços", "NFS-e 042 - Consultoria", 1, 4800.00, 288.00),
        (datetime.date(2025, 7, 12), "341 - Itaú Unibanco", "Aluguel / Outros", "Recebimento Aluguel Sala", 1, 2200.00, 0.00),
        (datetime.date(2025, 9, 14), "102 - XP Investimentos", "FII (Fundos Imobiliários)", "HGLG11 (Compra)", 20, 158.10, 1.05),
        (datetime.date(2025, 11, 19), "208 - BTG Pactual", "Ações / ETFs", "IVVB11 (ETF S&P 500)", 15, 345.00, 1.90),
        (None, None, None, None, None, None, None),
        (None, None, None, None, None, None, None),
    ]

    dv_bancos = DataValidation(type="list", formula1="=lista_bancos", allow_blank=True)
    dv_cats = DataValidation(type="list", formula1="=categorias_notas", allow_blank=True)
    ws.add_data_validation(dv_bancos)
    ws.add_data_validation(dv_cats)

    for i, (dt, inst, cat, desc, qtd, preco, taxas) in enumerate(entries):
        r = 7 + i
        c_dt = ws.cell(r, 5, dt)
        c_dt.fill = FILL_INPUT
        c_dt.font = FONT_INPUT
        c_dt.border = BORDER_INPUT
        c_dt.number_format = FMT_DATE
        c_dt.alignment = Alignment(horizontal="center", vertical="center")

        c_mes = ws.cell(r, 6, f'=IF(E{r}="","",MONTH(E{r}))')
        c_mes.fill = FILL_CALC
        c_mes.font = FONT_CALC
        c_mes.border = BORDER_THIN
        c_mes.alignment = Alignment(horizontal="center", vertical="center")

        c_inst = ws.cell(r, 7, inst)
        c_inst.fill = FILL_INPUT
        c_inst.font = FONT_BODY
        c_inst.border = BORDER_INPUT
        c_inst.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        dv_bancos.add(c_inst)

        c_cat = ws.cell(r, 8, cat)
        c_cat.fill = FILL_INPUT
        c_cat.font = FONT_BODY
        c_cat.border = BORDER_INPUT
        c_cat.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        dv_cats.add(c_cat)

        c_desc = ws.cell(r, 9, desc)
        c_desc.fill = FILL_INPUT
        c_desc.font = FONT_BODY
        c_desc.border = BORDER_INPUT
        c_desc.alignment = Alignment(horizontal="left", vertical="center", indent=1)

        c_qtd = ws.cell(r, 10, qtd)
        c_qtd.fill = FILL_INPUT
        c_qtd.font = FONT_INPUT
        c_qtd.border = BORDER_INPUT
        c_qtd.alignment = Alignment(horizontal="center", vertical="center")

        c_prc = ws.cell(r, 11, preco)
        c_prc.fill = FILL_INPUT
        c_prc.font = FONT_INPUT
        c_prc.border = BORDER_INPUT
        c_prc.number_format = FMT_CURRENCY
        c_prc.alignment = Alignment(horizontal="right", vertical="center")

        c_tax = ws.cell(r, 12, taxas)
        c_tax.fill = FILL_INPUT
        c_tax.font = FONT_INPUT
        c_tax.border = BORDER_INPUT
        c_tax.number_format = FMT_CURRENCY
        c_tax.alignment = Alignment(horizontal="right", vertical="center")

        c_liq = ws.cell(r, 13, f'=IF(E{r}="","",J{r}*K{r}-L{r})')
        c_liq.fill = FILL_CALC
        c_liq.font = FONT_CALC
        c_liq.border = BORDER_THIN
        c_liq.number_format = FMT_CURRENCY
        c_liq.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r].height = 20

    # Row 17: Total
    ws.merge_cells("E17:K17")
    ws["E17"] = "TOTAL DE OPERAÇÕES NO ANO"
    style_range(ws, 5, 17, 11, 17, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws["L17"] = "=SUM(L7:L16)"
    style_range(ws, 12, 17, 12, 17, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)

    ws["M17"] = "=SUM(M7:M16)"
    style_range(ws, 13, 17, 13, 17, fill=FILL_GREEN, font=FONT_KPI, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)
    ws.row_dimensions[17].height = 23

    # Bloco 2: Consolidação por Categoria (E19:M25)
    ws.merge_cells("E19:M19")
    ws["E19"] = "2. CONSOLIDAÇÃO POR CATEGORIA (COUNTIF & SUMIF)"
    style_range(ws, 5, 19, 13, 19, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("E20:G20")
    ws["E20"] = "Categoria"
    ws.merge_cells("H20:I20")
    ws["H20"] = "Qtd. Lançamentos"
    ws.merge_cells("J20:K20")
    ws["J20"] = "Total Taxas / IRRF"
    ws.merge_cells("L20:M20")
    ws["L20"] = "Volume Líquido"
    style_range(ws, 5, 20, 13, 20, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))
    ws.row_dimensions[20].height = 21

    for i in range(4):
        r = 21 + i
        apoio_r = 7 + i
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=7)
        ws.cell(r, 5, f"=APOIO!K{apoio_r}")
        style_range(ws, 5, r, 7, r, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        ws.cell(r, 8, f"=COUNTIF($H$7:$H$16, E{r})")
        style_range(ws, 8, r, 9, r, fill=FILL_CALC, font=FONT_CALC, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))

        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=11)
        ws.cell(r, 10, f"=SUMIF($H$7:$H$16, E{r}, $L$7:$L$16)")
        style_range(ws, 10, r, 11, r, fill=FILL_CALC, font=FONT_CALC, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)

        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)
        ws.cell(r, 12, f"=SUMIF($H$7:$H$16, E{r}, $M$7:$M$16)")
        style_range(ws, 12, r, 13, r, fill=FILL_CALC, font=FONT_CALC, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)
        ws.row_dimensions[r].height = 21

    ws.merge_cells("E25:G25")
    ws["E25"] = "TOTAL CONSOLIDADO"
    style_range(ws, 5, 25, 7, 25, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws.merge_cells("H25:I25")
    ws["H25"] = "=SUM(H21:H24)"
    style_range(ws, 8, 25, 9, 25, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))

    ws.merge_cells("J25:K25")
    ws["J25"] = "=SUM(J21:J24)"
    style_range(ws, 10, 25, 11, 25, fill=FILL_GREEN, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)

    ws.merge_cells("L25:M25")
    ws["L25"] = "=SUM(L21:L24)"
    style_range(ws, 12, 25, 13, 25, fill=FILL_GREEN, font=FONT_KPI, border=BORDER_THIN, alignment=Alignment(horizontal="right", vertical="center"), num_format=FMT_CURRENCY)
    ws.row_dimensions[25].height = 23

    widths = {
        "E": 13, "F": 7, "G": 27, "H": 25, "I": 24,
        "J": 9, "K": 14, "L": 14, "M": 16,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    configure_print(ws, "B2:M26")


def build_resumo(ws):
    setup_base_chrome(
        ws,
        "RESUMO",
        "ORGANIZADOR IRPF — PAINEL RESUMO & COMPARATIVO DE DECLARAÇÃO",
        "Visão consolidada do patrimônio, rendimentos, pendências documentais e melhor modelo IRPF",
    )

    # Bloco 1: Identificação & Indicadores Consolidados (E5:M9)
    ws.merge_cells("E5:M5")
    ws["E5"] = "1. IDENTIFICAÇÃO & INDICADORES CONSOLIDADOS"
    style_range(ws, 5, 5, 13, 5, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws["E6"] = "Contribuinte:"
    ws["E6"].fill = FILL_CALC
    ws["E6"].font = FONT_LABEL
    ws["E6"].border = BORDER_THIN
    ws["E6"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    ws.merge_cells("F6:H6")
    ws["F6"] = "=TITULAR!G6"
    style_range(ws, 6, 6, 8, 6, fill=FILL_CALC, font=FONT_CALC, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    ws["I6"] = "CPF:"
    ws["I6"].fill = FILL_CALC
    ws["I6"].font = FONT_LABEL
    ws["I6"].border = BORDER_THIN
    ws["I6"].alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("J6:K6")
    ws["J6"] = "=TITULAR!G8"
    style_range(ws, 10, 6, 11, 6, fill=FILL_CALC, font=FONT_CALC, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"), num_format=FMT_CPF)

    ws["L6"] = "Pendências:"
    ws["L6"].fill = FILL_CALC
    ws["L6"].font = FONT_LABEL
    ws["L6"].border = BORDER_THIN
    ws["L6"].alignment = Alignment(horizontal="center", vertical="center")

    ws["M6"] = '=COUNTIF(INFORMES!M7:M14,"Pendente")+COUNTIF(TITULAR!M21:M26,"Pendente")'
    ws["M6"].fill = FILL_WARN
    ws["M6"].font = FONT_LABEL
    ws["M6"].border = BORDER_THIN
    ws["M6"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[6].height = 22
    ws.row_dimensions[7].height = 8

    kpis = [
        (5, 6, "Patrimônio em Bancos/Corretoras", "=total_patrimonio", FILL_GREEN, FONT_KPI),
        (7, 8, "Rendimentos Tributáveis", "=total_tributavel", FILL_CALC, FONT_KPI_BLUE),
        (9, 10, "Rend. Isentos / Excl.", "=total_isentos", FILL_CALC, FONT_KPI_BLUE),
        (11, 13, "IRRF Retido na Fonte", "=total_irrf", FILL_GREEN, FONT_KPI),
    ]
    for c_start, c_end, lbl, formula, fill_v, font_v in kpis:
        ws.merge_cells(start_row=8, start_column=c_start, end_row=8, end_column=c_end)
        ws.cell(8, c_start, lbl)
        style_range(ws, c_start, 8, c_end, 8, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"))

        ws.merge_cells(start_row=9, start_column=c_start, end_row=9, end_column=c_end)
        ws.cell(9, c_start, formula)
        style_range(ws, c_start, 9, c_end, 9, fill=fill_v, font=font_v, border=BORDER_THIN, alignment=Alignment(horizontal="center", vertical="center"), num_format=FMT_CURRENCY)
    ws.row_dimensions[8].height = 21
    ws.row_dimensions[9].height = 26
    ws.row_dimensions[10].height = 10

    # Bloco 2: Consolidação por Tipo de Instituição (E11:I16)
    ws.merge_cells("E11:I11")
    ws["E11"] = "2. CONSOLIDAÇÃO POR TIPO DE INSTITUIÇÃO (SUMIF)"
    style_range(ws, 5, 11, 9, 11, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))
    ws.row_dimensions[11].height = 22

    headers_inst = ["Tipo de Instituição", "Saldo em 31/12", "Rend. Tributáveis", "Rend. Isentos", "IRRF Retido"]
    for idx, h in enumerate(headers_inst, start=5):
        c = ws.cell(12, idx, h)
        c.fill = FILL_SUBHEADER
        c.font = FONT_SUBHEADER
        c.border = BORDER_THIN
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[12].height = 21

    tipos = ["Banco Tradicional", "Banco Digital", "Corretora"]
    src_cols = [(6, "I"), (7, "J"), (8, "K"), (9, "L")]
    for i, tipo in enumerate(tipos):
        r = 13 + i
        c_t = ws.cell(r, 5, tipo)
        c_t.fill = FILL_CALC
        c_t.font = FONT_LABEL
        c_t.border = BORDER_THIN
        c_t.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for dst_col, src_let in src_cols:
            c = ws.cell(r, dst_col, f"=SUMIF(INFORMES!$F$7:$F$14,$E{r},INFORMES!{src_let}$7:{src_let}$14)")
            c.fill = FILL_CALC
            c.font = FONT_CALC
            c.border = BORDER_THIN
            c.number_format = FMT_CURRENCY
            c.alignment = Alignment(horizontal="right", vertical="center")
        ws.row_dimensions[r].height = 21

    ws["E16"] = "TOTAL"
    ws["E16"].fill = FILL_GREEN
    ws["E16"].font = FONT_LABEL
    ws["E16"].border = BORDER_THIN
    ws["E16"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col_i in range(6, 10):
        col_let = get_column_letter(col_i)
        c = ws.cell(16, col_i, f"=SUM({col_let}13:{col_let}15)")
        c.fill = FILL_GREEN
        c.font = FONT_LABEL
        c.border = BORDER_THIN
        c.number_format = FMT_CURRENCY
        c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[16].height = 22

    # Bloco 3: Comparativo Simplificada vs Completa (K11:M16)
    ws.merge_cells("K11:M11")
    ws["K11"] = "3. SIMPLIFICADA VS. COMPLETA"
    style_range(ws, 11, 11, 13, 11, fill=FILL_SECTION, font=FONT_SECTION, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

    comp_rows = [
        ("Desconto Simplificado (20%)", "=MIN(total_tributavel*0.2,teto_simplificado)", FILL_CALC, FONT_CALC, FMT_CURRENCY),
        ("Deduções Legais Apuradas", "=total_deducoes", FILL_CALC, FONT_CALC, FMT_CURRENCY),
        ("Menor Base Tributável", "=MAX(0,total_tributavel-MAX(M12,M13))", FILL_CALC, FONT_CALC, FMT_CURRENCY),
        ("Modelo Mais Vantajoso", '=IF(M13>M12,"Completa (Deduções)","Simplificada (20%)")', FILL_GREEN, FONT_LABEL, None),
        ("Diferença nas Deduções", "=ABS(M13-M12)", FILL_GREEN, FONT_LABEL, FMT_CURRENCY),
    ]
    for i, (lbl, formula, fill_v, font_v, num_fmt) in enumerate(comp_rows):
        r = 12 + i
        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=12)
        ws.cell(r, 11, lbl)
        style_range(ws, 11, r, 12, r, fill=FILL_CALC, font=FONT_LABEL, border=BORDER_THIN, alignment=Alignment(horizontal="left", vertical="center", indent=1))

        c_v = ws.cell(r, 13, formula)
        c_v.fill = fill_v
        c_v.font = font_v
        c_v.border = BORDER_THIN
        c_v.alignment = Alignment(horizontal="center" if num_fmt is None else "right", vertical="center")
        if num_fmt:
            c_v.number_format = num_fmt

    ws.row_dimensions[17].height = 10

    # Bloco 4: Gráficos (E18:M31)
    pie = PieChart()
    pie.title = "Saldo em 31/12 por Tipo de Instituição"
    data_pie = Reference(ws, min_col=6, min_row=12, max_row=15)
    cats_pie = Reference(ws, min_col=5, min_row=13, max_row=15)
    pie.add_data(data_pie, titles_from_data=True)
    pie.set_categories(cats_pie)
    pie.legend.position = "b"
    pie.dataLabels = DataLabelList()
    pie.dataLabels.showPercent = True
    pie.dataLabels.showVal = False
    pie.dataLabels.showCatName = False
    pie.dataLabels.showSerName = False
    pie.dataLabels.showLegendKey = False
    pie.width = 14.5
    pie.height = 7.2
    ws.add_chart(pie, "E18")

    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.title = "Rendimentos por Tipo de Instituição"
    bar.y_axis.title = "Valor (R$)"
    bar.legend.position = "b"
    data_bar = Reference(ws, min_col=7, max_col=8, min_row=12, max_row=15)
    cats_bar = Reference(ws, min_col=5, min_row=13, max_row=15)
    bar.add_data(data_bar, titles_from_data=True)
    bar.set_categories(cats_bar)
    bar.width = 14.0
    bar.height = 7.2
    ws.add_chart(bar, "J18")

    widths = {
        "E": 21, "F": 17, "G": 17, "H": 17, "I": 18,
        "J": 4.0, "K": 16, "L": 15, "M": 22,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    configure_print(ws, "B2:M31")


def create_workbook():
    bancos = load_bancos()
    wb = openpyxl.Workbook()

    ws_resumo = wb.active
    ws_resumo.title = "RESUMO"
    ws_titular = wb.create_sheet("TITULAR")
    ws_informes = wb.create_sheet("INFORMES")
    ws_notas = wb.create_sheet("NOTAS")
    ws_apoio = wb.create_sheet("APOIO")

    build_apoio(ws_apoio, bancos)
    build_titular(ws_titular)
    build_informes(ws_informes)
    build_notas(ws_notas)
    build_resumo(ws_resumo)

    defined_names = {
        "tabela_bancos": "APOIO!$E$7:$H$21",
        "lista_bancos": "APOIO!$E$7:$E$21",
        "categorias_notas": "APOIO!$K$7:$K$10",
        "categorias_dedutiveis": "APOIO!$L$7:$L$11",
        "status_doc": "APOIO!$M$7:$M$9",
        "teto_simplificado": "APOIO!$M$18",
        "deducao_dependente": "APOIO!$M$19",
        "limite_educacao": "APOIO!$M$20",
        "isencao_anual": "APOIO!$M$21",
        "total_patrimonio": "INFORMES!$I$15",
        "total_tributavel": "INFORMES!$J$15",
        "total_isentos": "INFORMES!$K$15",
        "total_irrf": "INFORMES!$L$15",
        "total_deducoes": "TITULAR!$J$27",
    }
    for name, ref in defined_names.items():
        wb.defined_names.add(DefinedName(name, attr_text=ref))

    wb.save(OUTPUT_XLSX)
    print(f"Planilha gerada com sucesso em: {OUTPUT_XLSX}")


if __name__ == "__main__":
    create_workbook()
