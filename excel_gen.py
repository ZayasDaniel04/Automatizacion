# ══════════════════════════════════════════════════════════════════════════════
# excel_gen.py
# Réplica en Python (openpyxl) del layout Excel que antes generaba
# generateExcel() en app2.js con ExcelJS. Mismo diseño exacto:
#   - Fila 3: Título fusionado B3:H3 con borde grueso
#   - Fila 5: Encabezados de columna (fondo gris, con saltos de línea)
#   - Fila 6: Datos del cobro
#   - Filas 8-11: Notas informativas
# ══════════════════════════════════════════════════════════════════════════════

from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

CUENTA = '385050311'  # Cuenta fija: Multas Art. 36 Bis L.B.M. – DGSPIM

# ── Estilos reutilizables (equivalentes a los de ExcelJS) ──

_BORDER_MEDIUM = Border(
    top=Side(style='medium', color='FF000000'),
    bottom=Side(style='medium', color='FF000000'),
    left=Side(style='medium', color='FF000000'),
    right=Side(style='medium', color='FF000000'),
)
_BORDER_THIN = Border(
    top=Side(style='thin', color='FF000000'),
    bottom=Side(style='thin', color='FF000000'),
    left=Side(style='thin', color='FF000000'),
    right=Side(style='thin', color='FF000000'),
)

_FILL_GRAY = PatternFill(fill_type='solid', fgColor='FFD9D9D9')
_FILL_WHITE = PatternFill(fill_type='solid', fgColor='FFFFFFFF')

_ALIGN_CC = Alignment(horizontal='center', vertical='center', wrap_text=False)
_ALIGN_CCW = Alignment(horizontal='center', vertical='center', wrap_text=True)
_ALIGN_LC = Alignment(horizontal='left', vertical='center', wrap_text=False)

_COL_WIDTHS = {'A': 6, 'B': 12, 'C': 11, 'D': 9, 'E': 88, 'F': 26, 'G': 26, 'H': 36}

_HEADERS = [
    ('B', 'Número de\nsanción'),
    ('C', '*Operación'),
    ('D', 'CASFIM'),
    ('E', 'Nombre Institución'),
    ('F', 'IMPORTE'),
    ('G', 'CUENTA DE RESULTADOS\n(Sin dígito verificador)'),
    ('H', '* TEXTO'),
]


def generate_excel(data: dict) -> BytesIO:
    """
    Genera el layout de cobro (.xlsx) idéntico al que producía
    generateExcel() en app2.js.

    data debe incluir las llaves:
      inst, casfim, importe (float), operacion ('S' o 'D'), texto, no_res
    """
    inst = data['inst'].strip()
    casfim = data['casfim'].strip()
    importe = float(data['importe'])
    operacion = data['operacion'].strip()[0].upper()  # solo primer carácter: S o D
    texto = data['texto'].strip()
    no_res = data['no_res'].strip()

    wb = Workbook()
    ws = wb.active
    ws.title = 'LAYOUT'
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = 'FFFFFFFF'

    # ── Anchos de columna ──
    for col, width in _COL_WIDTHS.items():
        ws.column_dimensions[col].width = width

    # ── Alturas de fila ──
    for n in (1, 2, 4, 7):
        ws.row_dimensions[n].height = 15
        c = ws[f'A{n}']
        c.value = ' '
        c.font = Font(name='Calibri', size=11)
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[5].height = 42
    ws.row_dimensions[6].height = 16
    for n in (8, 9, 10, 11):
        ws.row_dimensions[n].height = 14

    # ── Fila 3: Título ──
    ws.merge_cells('B3:H3')
    title_cell = ws['B3']
    title_cell.value = 'Instrucciones de sanciones a aplicar'
    title_cell.font = Font(name='Calibri', size=14, bold=True)
    title_cell.alignment = _ALIGN_CC
    title_cell.border = _BORDER_MEDIUM
    title_cell.fill = _FILL_WHITE
    # Aplicar el borde grueso también a las celdas fusionadas C3:H3
    # (Excel solo pinta el borde de la celda ancla en merges, hay que replicarlo)
    for col in ['C', 'D', 'E', 'F', 'G', 'H']:
        ws[f'{col}3'].border = _BORDER_MEDIUM
        ws[f'{col}3'].fill = _FILL_WHITE

    # ── Fila 5: Encabezados ──
    for col, texto_hdr in _HEADERS:
        c = ws[f'{col}5']
        c.value = texto_hdr
        c.font = Font(name='Calibri', size=11, bold=True)
        c.alignment = _ALIGN_CCW
        c.border = _BORDER_THIN
        c.fill = _FILL_GRAY

    # ── Fila 6: Datos ──
    font_data = Font(name='Calibri', size=11, bold=False)

    def set_data(addr, val, align, num_fmt=None):
        c = ws[addr]
        c.value = val
        c.font = font_data
        c.alignment = align
        c.border = _BORDER_THIN
        c.fill = _FILL_WHITE
        if num_fmt:
            c.number_format = num_fmt

    set_data('B6', 1, _ALIGN_CC)
    set_data('C6', operacion, _ALIGN_CC)
    try:
        casfim_val = int(casfim)
    except ValueError:
        casfim_val = casfim
    set_data('D6', casfim_val, _ALIGN_CC)
    set_data('E6', inst, _ALIGN_LC)
    set_data('F6', importe, _ALIGN_CC, '#,##0.00')
    set_data('G6', CUENTA, _ALIGN_CC)
    set_data('H6', texto, _ALIGN_CC)

    # ── Filas 8-11: Notas ──
    def set_nota(addr, val):
        c = ws[addr]
        c.value = val
        c.font = Font(name='Calibri', size=11, bold=False)
        c.alignment = _ALIGN_LC

    set_nota('B8', 'Notas:')
    set_nota('B9', '* Las aplicaciones son Valor Día Siguiente.')
    set_nota('B10', '* En el campo "Operación" indicar si se trata de una Sanción (S) o Devolución (D).')
    set_nota('B11', '* El campo de texto tiene un máximo de 42 caracteres')

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def build_filename(no_res: str, casfim: str) -> str:
    """Ej: 'UL_LAYOUT_COBRO_S22-118-2026_40012.xlsx' (los '/' se cambian por '_')"""
    return f"UL_LAYOUT_COBRO_{no_res.replace('/', '_')}_{casfim}.xlsx"