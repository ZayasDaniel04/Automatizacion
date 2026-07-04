# ══════════════════════════════════════════════════════════════════════════════
# word_gen.py
# Réplica en Python (python-docx) del memorando que antes generaba app2.js
# con JSZip + XML manual. Genera exactamente el mismo documento:
#   - Encabezado con año oficial, título "M E M O R A N D O"
#   - Ciudad, fecha, referencia
#   - Destinatario (Mary Carmen Cabrera Rueda)
#   - Cuerpo con institución, importe (número y letras), cuenta contable
#   - Nota al pie con superíndice
#   - Salto de página + leyenda de firma digital
#   - Pie de página "Uso Limitado" en todas las páginas
# ══════════════════════════════════════════════════════════════════════════════

from io import BytesIO
from docx import Document
from docx.shared import Pt, Twips, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ── Utilidades de formato (equivalentes a fmtMoney / fmtDate / numToWords de app2.js) ──

MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
         'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']


def fmt_money(n: float) -> str:
    """Ej: fmt_money(1500.5) -> '$1,500.50'"""
    return '$' + f'{n:,.2f}'


def fmt_date(iso: str) -> str:
    """Ej: fmt_date('2026-05-15') -> '15 de mayo de 2026'"""
    if not iso:
        return ''
    y, m, d = iso.split('-')
    return f'{int(d)} de {MESES[int(m) - 1]} de {y}'


def num_to_words(num: float) -> str:
    """Convierte un importe a texto en español mayúsculas: 'MIL PESOS 00/100 M.N.'"""
    ones = ['', 'UNO', 'DOS', 'TRES', 'CUATRO', 'CINCO', 'SEIS', 'SIETE', 'OCHO', 'NUEVE',
            'DIEZ', 'ONCE', 'DOCE', 'TRECE', 'CATORCE', 'QUINCE', 'DIECISÉIS',
            'DIECISIETE', 'DIECIOCHO', 'DIECINUEVE']
    tens = ['', 'DIEZ', 'VEINTE', 'TREINTA', 'CUARENTA', 'CINCUENTA',
            'SESENTA', 'SETENTA', 'OCHENTA', 'NOVENTA']
    huns = ['', 'CIENTO', 'DOSCIENTOS', 'TRESCIENTOS', 'CUATROCIENTOS', 'QUINIENTOS',
            'SEISCIENTOS', 'SETECIENTOS', 'OCHOCIENTOS', 'NOVECIENTOS']

    def three(n):
        if n == 0:
            return ''
        if n == 100:
            return 'CIEN'
        h, rem = divmod(n, 100)
        r = (huns[h] + ' ') if h else ''
        if 0 < rem < 20:
            r += ones[rem]
        else:
            t, o = divmod(rem, 10)
            if t:
                r += tens[t]
            if o:
                r += (' Y ' if t else '') + ones[o]
        return r.strip()

    def thousands(n):
        if n == 0:
            return ''
        th, rest = divmod(n, 1000)
        r = ''
        if th > 0:
            r += ('MIL' if th == 1 else three(th) + ' MIL') + ' '
        if rest > 0:
            r += three(rest)
        return r.strip()

    ip = int(num)
    dp = round((num - ip) * 100)

    r = ''
    if ip >= 1_000_000_000_000:
        b, rest = divmod(ip, 1_000_000_000_000)
        r += ('UN BILLÓN' if b == 1 else thousands(b) + ' BILLONES') + ' '
        if rest >= 1_000_000:
            m, rest2 = divmod(rest, 1_000_000)
            r += ('UN MILLÓN' if m == 1 else thousands(m) + ' MILLONES') + ' '
            if rest2 > 0:
                r += thousands(rest2)
        elif rest > 0:
            r += thousands(rest)
    elif ip >= 1_000_000:
        m, rest = divmod(ip, 1_000_000)
        r += ('UN MILLÓN' if m == 1 else thousands(m) + ' MILLONES') + ' '
        if rest > 0:
            r += thousands(rest)
    else:
        r = thousands(ip)

    return r.strip() + f' PESOS {dp:02d}/100 M.N.'


# ── Helpers de bajo nivel para bordes de párrafo (python-docx no lo expone directo) ──

def _set_paragraph_top_border(paragraph, color='000000', sz=6, space=4):
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    top = OxmlElement('w:top')
    top.set(qn('w:val'), 'single')
    top.set(qn('w:sz'), str(sz))
    top.set(qn('w:space'), str(space))
    top.set(qn('w:color'), color)
    pBdr.append(top)
    pPr.append(pBdr)


def _add_run(paragraph, text, font='Calibri', size=11, bold=False, sup=False, color=None):
    r = paragraph.add_run(text)
    r.font.name = font
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.superscript = sup
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    # Forzar la fuente también para caracteres de "Complex Script" y "East Asian"
    rPr = r._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:cs'), font)
    return r


def _p(doc, align=WD_ALIGN_PARAGRAPH.JUSTIFY, indent_twips=None):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    if indent_twips:
        p.paragraph_format.left_indent = Twips(indent_twips)
    return p


def _add_footnote_reference(paragraph, footnote_id=1):
    """Inserta un <w:footnoteReference> real (superíndice, negrita) al final
    del párrafo — este es el marcador '1' que el lector ve en el texto."""
    run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    for tag, val in [('w:b', None)]:
        el = OxmlElement(tag)
        rPr.append(el)
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:ascii'), 'Calibri')
    rFonts.set(qn('w:hAnsi'), 'Calibri')
    rFonts.set(qn('w:cs'), 'Calibri')
    rPr.append(rFonts)
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '22')
    rPr.append(sz)
    vertAlign = OxmlElement('w:vertAlign')
    vertAlign.set(qn('w:val'), 'superscript')
    rPr.append(vertAlign)
    run.append(rPr)
    ref = OxmlElement('w:footnoteReference')
    ref.set(qn('w:id'), str(footnote_id))
    run.append(ref)
    paragraph._p.append(run)


_FOOTNOTES_XML_TEMPLATE = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>
  <w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>
  <w:footnote w:id="1">
    <w:p>
      <w:pPr><w:jc w:val="both"/><w:spacing w:after="0"/></w:pPr>
      <w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>
      <w:r><w:t xml:space="preserve"> </w:t></w:r>
      <w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr><w:t xml:space="preserve">{texto}</w:t></w:r>
    </w:p>
  </w:footnote>
</w:footnotes>"""

_CT_OVERRIDE = ('<Override PartName="/word/footnotes.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>')

_REL_FOOTNOTES = ('<Relationship Id="rIdFootnotesGen" '
                   'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" '
                   'Target="footnotes.xml"/>')


def _inject_real_footnote(docx_bytes: bytes, nota_texto: str) -> bytes:
    """Post-procesa el .docx ya generado por python-docx para agregarle una
    nota al pie NATIVA de Word (word/footnotes.xml + relaciones + content types).
    python-docx no tiene soporte nativo para esto, así que se hace a mano
    directo sobre el .zip del .docx."""
    import zipfile
    import re as _re

    zin = zipfile.ZipFile(BytesIO(docx_bytes), 'r')
    names = zin.namelist()

    # 1) Content types: declarar la nueva parte footnotes.xml
    ct = zin.read('[Content_Types].xml').decode('utf-8')
    if 'footnotes.xml' not in ct:
        ct = ct.replace('</Types>', _CT_OVERRIDE + '</Types>')

    # 2) Relaciones de document.xml: agregar relación hacia footnotes.xml
    rels_path = 'word/_rels/document.xml.rels'
    rels = zin.read(rels_path).decode('utf-8')
    if 'footnotes.xml' not in rels:
        rels = rels.replace('</Relationships>', _REL_FOOTNOTES + '</Relationships>')

    # 3) Contenido de la nota al pie
    footnotes_xml = _FOOTNOTES_XML_TEMPLATE.format(texto=_xml_escape(nota_texto))

    zout_buf = BytesIO()
    zout = zipfile.ZipFile(zout_buf, 'w', zipfile.ZIP_DEFLATED)
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == '[Content_Types].xml':
            data = ct.encode('utf-8')
        elif item.filename == rels_path:
            data = rels.encode('utf-8')
        zout.writestr(item, data)
    zout.writestr('word/footnotes.xml', footnotes_xml.encode('utf-8'))
    zout.close()

    zin.close()
    zout_buf.seek(0)
    return zout_buf.getvalue()


def _xml_escape(s: str) -> str:
    return (s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
             .replace('"', '&quot;'))


NOTA_TEXT = (
    'Monto determinado al aplicar el descuento de 20% por pronto pago al monto original, '
    'de conformidad con el artículo 67, segundo párrafo, de la Ley del Banco de México, '
    'en virtud de que el escrito fue recibido dentro del plazo de quince días hábiles '
    'siguientes a la fecha de notificación de la resolución.'
)


def generate_word(data: dict) -> BytesIO:
    """
    Genera el memorando de solicitud de cobro (.docx) idéntico al que
    producía generateWord() en app2.js.

    data debe incluir las llaves:
      inst, importe (float), memo, f_memo (ISO), f_escrito (ISO),
      f_recep (ISO), no_res, casfim
    """
    inst = data['inst'].strip()
    imp = float(data['importe'])
    imp_fmt = fmt_money(imp)
    imp_words = num_to_words(imp)
    memo = data['memo'].strip()
    fmemo_str = fmt_date(data['f_memo'])
    fescrito_str = fmt_date(data['f_escrito'])
    dia_recep = int(data['f_recep'].split('-')[2])

    doc = Document()

    # Página tamaño carta y márgenes idénticos al original (en DXA/twips)
    sec = doc.sections[0]
    sec.page_width = Twips(12240)
    sec.page_height = Twips(15840)
    sec.top_margin = Twips(1440)
    sec.right_margin = Twips(1701)
    sec.bottom_margin = Twips(720)
    sec.left_margin = Twips(1701)
    sec.header_distance = Twips(709)
    sec.footer_distance = Twips(709)

    # ── Encabezado ──
    p = _p(doc, WD_ALIGN_PARAGRAPH.CENTER)
    _add_run(p, '“2026, Año de Margarita Maza Parada”', size=10, bold=True)

    _p(doc, WD_ALIGN_PARAGRAPH.CENTER)  # línea vacía

    p = _p(doc, WD_ALIGN_PARAGRAPH.CENTER)
    _add_run(p, 'M E M O R A N D O', size=11, bold=True)

    _p(doc, WD_ALIGN_PARAGRAPH.CENTER)
    _p(doc)  # línea vacía justificada (align por defecto)

    p = _p(doc, indent_twips=4300)
    _add_run(p, f'Ciudad de México, a {fmemo_str}.')

    p = _p(doc, indent_twips=4300)
    _add_run(p, f'Ref.: {memo}')

    _p(doc)
    _p(doc)

    p = _p(doc)
    _add_run(p, 'MARY CARMEN CABRERA RUEDA', bold=True)

    p = _p(doc)
    _add_run(p, 'Gerente de Gestión de Operaciones')

    _p(doc)

    # ── Cuerpo: párrafo 1 ──
    p = _p(doc)
    _add_run(p, f'Nos referimos al escrito de fecha {fescrito_str}, recibido por este '
                f'Banco Central el día {dia_recep} del mismo mes y año, mediante el cual ')
    _add_run(p, inst, bold=True)
    _add_run(p, ', autorizó el cargo en la cuenta que le lleva Banco de México, para '
                'cubrir el importe de la multa que le fue impuesta por este Instituto Central.')

    _p(doc)

    # ── Cuerpo: párrafo 2 ──
    p = _p(doc)
    _add_run(p, 'Sobre el particular, y con la finalidad de concluir con el procedimiento '
                'de imposición de sanción, les solicitamos que efectúen el cargo por ')
    _add_run(p, f'{imp_fmt} ({imp_words})', bold=True)
    _add_footnote_reference(p, footnote_id=1)
    _add_run(p, ', monto actualizado de conformidad con el artículo 67, de la Ley del '
                'Banco de México, a la cuenta que le lleva Banco de México a ')
    _add_run(p, f'{inst},', bold=True)
    _add_run(p, ' y los fondos sean acreditados en la cuenta ')
    _add_run(p, '385.05.03.11-5', bold=True)
    _add_run(p, ' “Multas impuestas conforme al Art. 36 Bis de la L.B.M. – DGSPIM.”', bold=True)

    _p(doc)

    p = _p(doc)
    _add_run(p, 'Agradeceremos a ustedes realizar el trámite respectivo tomando en cuenta '
                'el archivo que se adjunta y les solicitamos nos envíen copia del documento '
                'contable que se genere.')

    _p(doc)
    _p(doc)

    p = _p(doc, WD_ALIGN_PARAGRAPH.CENTER)
    _add_run(p, 'A t e n t a m e n t e ,', bold=True)

    for _ in range(4):
        _p(doc, WD_ALIGN_PARAGRAPH.CENTER)

    p = _p(doc, WD_ALIGN_PARAGRAPH.CENTER)
    _add_run(p, 'Gerencia de Supervisión de Sistemas de Pagos', bold=True)

    p = _p(doc, WD_ALIGN_PARAGRAPH.CENTER)
    _add_run(p, 'e Infraestructuras de Mercado', bold=True)

    # NOTA: la línea separadora + el texto de la nota al pie YA NO se dibujan
    # a mano aquí. Se insertan como una nota al pie NATIVA de Word más abajo
    # (_agregar_nota_al_pie_real), que es lo que produce el espaciado idéntico
    # al de Word (la línea la dibuja Word mismo, no nosotros).

    # ── Salto de página + leyenda de firma digital ──
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    _add_run(p, 'Documento firmado digitalmente, su validación requiere hacerse electrónicamente.',
             font='Times New Roman', size=12)

    # ── Pie de página (todas las páginas): "Uso Limitado" ──
    footer = sec.footer
    footer.is_linked_to_previous = False
    fp1 = footer.paragraphs[0]
    fp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp1.paragraph_format.space_before = Pt(0)
    fp1.paragraph_format.space_after = Pt(0)
    _add_run(fp1, 'Uso Limitado', font='Calibri', size=11, bold=True, color='C00000')

    fp2 = footer.add_paragraph()
    fp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fp2.paragraph_format.space_before = Pt(0)
    fp2.paragraph_format.space_after = Pt(0)
    _add_run(fp2, 'Información cuyo acceso está restringido a un grupo limitado de personas '
                  'empleadas por el Banco de México y, en su caso, personas ajenas al mismo.',
             font='Arial', size=6)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)

    # Inyectamos la nota al pie NATIVA de Word (línea + espaciado los controla Word)
    final_bytes = _inject_real_footnote(buf.getvalue(), NOTA_TEXT)
    return BytesIO(final_bytes)