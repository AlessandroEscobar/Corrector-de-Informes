import io
import os
import re
import unicodedata
from docx import Document
from docx.shared import Inches, Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.text.paragraph import Paragraph
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# Fuentes permitidas oficialmente por APA 7.ª edición y UNJBG
APA_FONTS = {
    "Times New Roman": 12,
    "Arial": 11,
    "Calibri": 11,
    "Georgia": 11,
    "Lucida Sans Unicode": 10,
}

# Encabezados normalizados (sin tildes, minúsculas)
REFERENCE_HEADERS = {
    "referencias",
    "referencia",
    "referencias bibliograficas",
    "referencia bibliografica",
    "bibliografia",
    "fuentes bibliograficas",
    "fuentes de informacion",
    "fuentes consultadas",
    "referencias web",
    "webgrafia",
    "linkografia",
    "references",
}

CONCLUSION_HEADERS = {
    "conclusiones",
    "conclusion",
    "conclusiones y recomendaciones",
    "conclusiones finales",
    "conclusiones generales",
    "conclusions",
}

ANNEX_HEADERS = {
    "anexos",
    "anexo",
    "apendice",
    "apendices",
}

BODY_START_KEYWORDS = (
    "indice",
    "tabla de contenido",
    "contenido",
    "resumen",
    "abstract",
    "introduccion",
    "objetivos",
    "objetivo",
    "marco teorico",
    "fundamento teorico",
    "materiales",
    "metodologia",
    "desarrollo",
    "planteamiento",
)

COVER_DETECT_KEYWORDS = (
    "universidad",
    "facultad",
    "escuela profesional",
    "informe",
    "monografia",
    "ensayo",
    "docente",
    "asignatura",
    "curso",
    "alumno",
    "estudiante",
    "integrantes",
    "tacna",
    "peru",
)

# Prefijos de sección: "I.", "V.-", "5.", "5.1.", "5.1)", "CAPÍTULO V:", "SECCIÓN 6 -"
SECTION_PREFIX_RE = re.compile(
    r"^(?:(?:cap[ií]tulo|secci[oó]n|parte)\s+)?(?:[IVXLCDM]+|\d+(?:\.\d+)*)\s*[\.\-\):–—]*\s*(.+)$",
    re.IGNORECASE,
)

# Líneas de Índice / Tabla de Contenido (ej. "V. CONCLUSIONES ...... 12" o "V. CONCLUSIONES\t12")
TOC_LINE_RE = re.compile(r"(?:\.{3,}\s*\d+|\t\s*\d+)\s*$")

# Orden estricto del esquema OOXML (ECMA-376) para evitar que Word ignore propiedades
SECTPR_ORDER = [
    "headerReference", "footerReference", "footnotePr", "endnotePr",
    "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType",
    "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg",
    "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings",
    "sectPrChange",
]

TRPR_ORDER = [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
    "ins", "del", "trPrChange",
]

TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual",
    "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc",
    "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout",
    "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange",
]


def _find_default_logo_path() -> str | None:
    """Busca el escudo UNJBG tanto en assets/ como en la raíz del repositorio."""
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(base_dir, "assets", "escudo_unjbg.png"),
        os.path.join(base_dir, "escudo_unjbg.png"),
        os.path.join(os.getcwd(), "assets", "escudo_unjbg.png"),
        os.path.join(os.getcwd(), "escudo_unjbg.png"),
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


DEFAULT_LOGO_PATH = _find_default_logo_path() or os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "assets", "escudo_unjbg.png"
)


def _normalize_text(text: str) -> str:
    """Elimina tildes, espacios múltiples, espacios duros y signos finales para comparar títulos."""
    cleaned = text.replace("\xa0", " ").replace("\t", " ").strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    nfkd = unicodedata.normalize("NFKD", cleaned)
    no_accents = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return no_accents.lower().strip(" .:-–—•*")


def _strip_section_prefix(text: str) -> str:
    clean = text.replace("\xa0", " ").strip().strip(" .:-–—")
    m = SECTION_PREFIX_RE.match(clean)
    if m:
        return m.group(1).strip(" .:-–—")
    return clean


def _is_toc_paragraph(paragraph) -> bool:
    style_name = (paragraph.style.name if paragraph.style else "").lower()
    if any(k in style_name for k in ("toc", "tdc", "índice", "indice", "contenido")):
        return True
    if TOC_LINE_RE.search(paragraph.text):
        return True
    return False


def _is_reference_header(text: str, paragraph=None) -> bool:
    if paragraph is not None and _is_toc_paragraph(paragraph):
        return False
    stripped = text.replace("\xa0", " ").strip()
    if not stripped or len(stripped.split()) > 7 or len(stripped) > 70:
        return False
    core_norm = _normalize_text(_strip_section_prefix(stripped))
    full_norm = _normalize_text(stripped)
    return (
        core_norm in REFERENCE_HEADERS
        or full_norm in REFERENCE_HEADERS
        or core_norm.startswith("referencias bibliograficas")
    )


def _is_conclusion_header(text: str, paragraph=None) -> bool:
    if paragraph is not None and _is_toc_paragraph(paragraph):
        return False
    stripped = text.replace("\xa0", " ").strip()
    if not stripped or len(stripped.split()) > 7 or len(stripped) > 70:
        return False
    core_norm = _normalize_text(_strip_section_prefix(stripped))
    full_norm = _normalize_text(stripped)
    return (
        core_norm in CONCLUSION_HEADERS
        or full_norm in CONCLUSION_HEADERS
        or core_norm.startswith("conclusiones y recomendaciones")
    )


def _is_annex_header(text: str, paragraph=None) -> bool:
    if paragraph is not None and _is_toc_paragraph(paragraph):
        return False
    stripped = text.replace("\xa0", " ").strip()
    if not stripped or len(stripped.split()) > 6 or len(stripped) > 60:
        return False
    core_norm = _normalize_text(_strip_section_prefix(stripped))
    return core_norm in ANNEX_HEADERS


def _is_unjbg_numbered_heading(text: str) -> bool:
    stripped = text.replace("\xa0", " ").strip()
    if not stripped or len(stripped.split()) > 12 or len(stripped) > 90:
        return False
    if TOC_LINE_RE.search(stripped):
        return False
    m = SECTION_PREFIX_RE.match(stripped)
    if not m:
        return False
    title_part = m.group(1).strip(" .:-–—")
    return bool(title_part) and (title_part.isupper() or len(title_part.split()) <= 7)


def _is_close(value_inches, target, tol=0.08):
    if value_inches is None:
        return False
    return abs(value_inches - target) <= tol


def _insert_child_in_schema_order(parent, new_el, order_list):
    """Inserta un elemento XML respetando el orden estricto del esquema OOXML."""
    new_local = new_el.tag.split("}")[-1]
    # Eliminar si ya existía el mismo elemento
    for existing in list(parent):
        if existing.tag.split("}")[-1] == new_local:
            parent.remove(existing)

    if new_local not in order_list:
        parent.append(new_el)
        return

    target_idx = order_list.index(new_local)
    for child in list(parent):
        child_local = child.tag.split("}")[-1]
        if child_local in order_list and order_list.index(child_local) > target_idx:
            child.addprevious(new_el)
            return
    parent.append(new_el)


def _has_page_break_before(paragraph) -> bool:
    """Verifica si un párrafo inicia en nueva página (page_break_before o salto de página previo)."""
    if paragraph.paragraph_format.page_break_before:
        return True
    p_xml = paragraph._p.xml
    if 'w:type="page"' in p_xml or "<w:pageBreakBefore" in p_xml:
        return True

    prev_el = paragraph._p.getprevious()
    while prev_el is not None and prev_el.tag.endswith("p"):
        prev_xml = prev_el.xml
        if 'w:type="page"' in prev_xml or "<w:sectPr" in prev_xml:
            return True
        prev_text = "".join(prev_el.itertext()).strip()
        if prev_text:
            break
        prev_el = prev_el.getprevious()
    return False


def _remove_manual_page_breaks_before(paragraph):
    """Elimina saltos de página manuales en párrafos vacíos previos para evitar hojas en blanco."""
    prev_el = paragraph._p.getprevious()
    while prev_el is not None and prev_el.tag.endswith("p"):
        prev_text = "".join(prev_el.itertext()).strip()
        if prev_text:
            break
        # Si es un párrafo vacío con un salto de página manual, eliminarlo
        if 'w:type="page"' in prev_el.xml:
            to_remove = prev_el
            prev_el = prev_el.getprevious()
            parent = to_remove.getparent()
            if parent is not None:
                parent.remove(to_remove)
            continue
        prev_el = prev_el.getprevious()


def _add_page_number_to_run(run):
    """Inserta el campo XML dinámico de número de página en Word."""
    fld_begin = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instr_text = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fld_sep = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fld_end = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fld_begin)
    run._r.append(instr_text)
    run._r.append(fld_sep)
    run._r.append(fld_end)


def _set_first_page_double_border(section):
    """Aplica el borde doble negro únicamente en la primera página (carátula UNJBG) en orden OOXML válido."""
    sectPr = section._sectPr
    pgBorders = parse_xml(
        f"""
        <w:pgBorders {nsdecls("w")} w:offsetFrom="page" w:display="firstPage">
            <w:top w:val="thickThinLargeGap" w:sz="24" w:space="24" w:color="000000"/>
            <w:left w:val="thickThinLargeGap" w:sz="24" w:space="24" w:color="000000"/>
            <w:bottom w:val="thickThinLargeGap" w:sz="24" w:space="24" w:color="000000"/>
            <w:right w:val="thickThinLargeGap" w:sz="24" w:space="24" w:color="000000"/>
        </w:pgBorders>
        """
    )
    _insert_child_in_schema_order(sectPr, pgBorders, SECTPR_ORDER)


def _clear_table_borders(table):
    """Elimina todos los bordes de una tabla (usado en los datos de la carátula UNJBG)."""
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        </w:tblBorders>
        """
    )
    _insert_child_in_schema_order(tblPr, borders, TBLPR_ORDER)


def _make_table_inline(table):
    """Convierte tablas flotantes (<w:tblpPr>) a tablas en línea para que Word respete paginación y encabezados."""
    tblPr = table._tbl.tblPr
    for tag in ("w:tblpPr", "w:tblOverlap"):
        for el in tblPr.findall(qn(tag)):
            tblPr.remove(el)


def _set_row_cant_split(row):
    """Evita que una fila de tabla se parta entre dos páginas (en orden OOXML válido)."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        _insert_child_in_schema_order(trPr, OxmlElement("w:cantSplit"), TRPR_ORDER)


def _set_row_tbl_header(row):
    """Marca la fila como encabezado repetible cuando la tabla continúa en la siguiente página."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        _insert_child_in_schema_order(trPr, OxmlElement("w:tblHeader"), TRPR_ORDER)


def _has_row_cant_split(row) -> bool:
    trPr = row._tr.trPr
    return trPr is not None and trPr.find(qn("w:cantSplit")) is not None


def _has_row_tbl_header(row) -> bool:
    trPr = row._tr.trPr
    return trPr is not None and trPr.find(qn("w:tblHeader")) is not None


def _detect_header_row_count(table) -> int:
    """Detecta si el encabezado de criterios ocupa 1 fila o 2 filas (celdas combinadas verticalmente)."""
    if len(table.rows) < 2:
        return 1
    row1_xml = table.rows[1]._tr.xml
    # Si la fila 1 tiene continuación de fusión vertical (<w:vMerge/> sin val="restart")
    if "<w:vMerge/>" in row1_xml or 'w:val="continue"' in row1_xml:
        return 2
    return 1


def _detect_existing_cover_cut_index(body) -> int | None:
    """
    Detecta de forma segura dónde termina una carátula existente al inicio del documento.
    Devuelve el índice de corte o None si el documento no tiene carátula previa.
    """
    children = [el for el in body if not el.tag.endswith("sectPr")]
    if not children:
        return None

    # Analizar los primeros bloques (hasta 35 elementos)
    scan_limit = min(len(children), 35)
    collected_text = []

    for idx in range(scan_limit):
        el = children[idx]
        el_text = "".join(el.itertext()).strip()
        norm_text = _normalize_text(_strip_section_prefix(el_text)) if el_text else ""

        # Si el primer texto real ya es un título de cuerpo (sin señales de carátula), NO cortar nada
        if norm_text and any(norm_text.startswith(k) for k in BODY_START_KEYWORDS):
            if idx == 0:
                return None
            prior_blob = _normalize_text(" ".join(collected_text))
            has_cover_signal = any(k in prior_blob for k in COVER_DETECT_KEYWORDS)
            if has_cover_signal:
                return idx
            return None

        if el_text:
            collected_text.append(el_text)

        # Si hay salto de página explícito o pageBreakBefore tras contenido de carátula
        el_xml = el.xml
        if el.tag.endswith("p"):
            has_br = 'w:type="page"' in el_xml
            has_pb_before = "<w:pageBreakBefore" in el_xml
            if has_pb_before and idx > 0:
                prior_blob = _normalize_text(" ".join(collected_text[:-1] if el_text else collected_text))
                if any(k in prior_blob for k in COVER_DETECT_KEYWORDS):
                    return idx
            if has_br:
                prior_blob = _normalize_text(" ".join(collected_text))
                if any(k in prior_blob for k in COVER_DETECT_KEYWORDS):
                    return idx + 1

    return None


def _create_formatted_paragraph(doc, text="", align=WD_ALIGN_PARAGRAPH.LEFT,
                                font_name="Times New Roman", font_size=12,
                                bold=False, italic=False, space_before=0,
                                space_after=0, line_spacing=1.15):
    """Crea un párrafo formateado desacoplado (se insertará al inicio del body)."""
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Inches(0)
    pf.left_indent = Inches(0)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    pf.page_break_before = False
    if text:
        run = p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(0, 0, 0)
    return p


def build_unjbg_cover_page(doc, cover_data: dict, replace_existing: bool = True):
    """
    Inserta la carátula institucional oficial de la UNJBG al inicio real del documento
    (incluso si el documento comienza con una tabla), garantizando ajuste en 1 página,
    borde doble exclusivo en página 1 y transición limpia a la página 2 sin hojas en blanco.
    """
    body = doc._body._body

    # 1. Reemplazar carátula previa de forma segura si existe
    if replace_existing:
        cut_idx = _detect_existing_cover_cut_index(body)
        if cut_idx is not None and cut_idx > 0:
            children = [el for el in body if not el.tag.endswith("sectPr")]
            for el in children[:cut_idx]:
                body.remove(el)

    # Eliminar párrafos vacíos iniciales del cuerpo para evitar espacios o páginas en blanco tras la carátula
    while True:
        non_sect = [el for el in body if not el.tag.endswith("sectPr")]
        if non_sect and non_sect[0].tag.endswith("p") and not "".join(non_sect[0].itertext()).strip():
            # No eliminar si contiene una imagen/dibujo
            if "<w:drawing" in non_sect[0].xml or "<w:pict" in non_sect[0].xml:
                break
            body.remove(non_sect[0])
        else:
            break

    # Referencia al primer elemento actual del cuerpo (párrafo, tabla, etc. o sectPr)
    first_body_el = body[0]

    # 2. Aplicar borde doble negro únicamente a la primera página (orden OOXML válido)
    if doc.sections:
        _set_first_page_double_border(doc.sections[0])

    # Preparar datos de carátula y adaptar espaciado según cantidad de estudiantes
    univ = cover_data.get("universidad", "UNIVERSIDAD NACIONAL JORGE BASADRE GROHMANN").strip().upper()
    facultad = cover_data.get("facultad", "FACULTAD DE INGENIERÍAS").strip().upper()
    escuela = cover_data.get("escuela", "ESCUELA PROFESIONAL DE MINAS").strip().upper()
    tipo_informe = cover_data.get("tipo_informe", "INFORME DE LABORATORIO N°01").strip().upper()
    titulo_raw = cover_data.get("titulo_informe", "MATERIALES DE LABORATORIO").strip().strip('"“”')
    titulo_formatted = f'"{titulo_raw.upper()}"'
    docente = cover_data.get("docente", "Ing. César Abel Flores Tuso").strip()
    asignatura = cover_data.get("asignatura", "Química").strip()
    ciudad_pais = cover_data.get("ciudad_pais", "TACNA - PERÚ").strip().upper()
    anio = str(cover_data.get("anio", "2026")).strip()

    estudiantes_raw = cover_data.get("estudiantes", "Estudiante / Código").strip()
    estudiantes_lines = [line.strip() for line in estudiantes_raw.splitlines() if line.strip()]
    if not estudiantes_lines:
        estudiantes_lines = ["Estudiante / Código"]

    compact = len(estudiantes_lines) >= 4
    logo_width = Inches(1.55 if compact else 1.85)
    after_escuela = 10 if compact else 16
    after_logo = 12 if compact else 20
    after_titulo = 14 if compact else 22
    before_ciudad = 18 if compact else 32

    cover_elements = []

    # Encabezado institucional
    cover_elements.append(_create_formatted_paragraph(
        doc, univ, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Arial", font_size=14 if compact else 15, bold=True,
        space_before=4, space_after=5, line_spacing=1.15
    )._p)
    cover_elements.append(_create_formatted_paragraph(
        doc, facultad, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Arial", font_size=12.5 if compact else 13, bold=True,
        space_before=0, space_after=5, line_spacing=1.15
    )._p)
    cover_elements.append(_create_formatted_paragraph(
        doc, escuela, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Arial", font_size=12.5 if compact else 13, bold=True,
        space_before=0, space_after=after_escuela, line_spacing=1.15
    )._p)

    # Escudo UNJBG centrado
    logo_p = _create_formatted_paragraph(
        doc, "", align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=4, space_after=after_logo, line_spacing=1.0
    )
    logo_bytes = cover_data.get("logo_bytes")
    logo_stream = None
    if logo_bytes:
        logo_stream = io.BytesIO(logo_bytes)
    else:
        found_logo = _find_default_logo_path()
        if found_logo:
            logo_stream = found_logo

    if logo_stream is not None:
        logo_run = logo_p.add_run()
        logo_run.add_picture(logo_stream, width=logo_width)
    cover_elements.append(logo_p._p)

    # Tipo/Número de informe y título entre comillas
    cover_elements.append(_create_formatted_paragraph(
        doc, tipo_informe, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True,
        space_before=6, space_after=6, line_spacing=1.2
    )._p)
    cover_elements.append(_create_formatted_paragraph(
        doc, titulo_formatted, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True,
        space_before=0, space_after=after_titulo, line_spacing=1.2
    )._p)

    # Tabla invisible de metadatos (Docente, Nombre(s), Asignatura)
    label_est = "Nombres" if len(estudiantes_lines) > 1 else "Nombre"
    rows_spec = [
        ("Docente", ":", docente),
        (label_est, ":", estudiantes_lines[0]),
    ]
    for extra_student in estudiantes_lines[1:]:
        rows_spec.append(("", "", extra_student))
    rows_spec.append(("Asignatura", ":", asignatura))

    meta_table = doc.add_table(rows=len(rows_spec), cols=3)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_table.autofit = False
    _make_table_inline(meta_table)
    _clear_table_borders(meta_table)

    col_widths = [Inches(1.25), Inches(0.22), Inches(4.35)]
    for r_idx, (label, colon, val) in enumerate(rows_spec):
        row = meta_table.rows[r_idx]
        _set_row_cant_split(row)
        vals = [label, colon, val]
        is_bold_col = [True, True, False]
        for c_idx, cell_text in enumerate(vals):
            cell = row.cells[c_idx]
            cell.width = col_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = cell.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
            cp.paragraph_format.first_line_indent = Inches(0)
            cp.paragraph_format.left_indent = Inches(0)
            cp.paragraph_format.space_before = Pt(2 if compact else 3)
            cp.paragraph_format.space_after = Pt(2 if compact else 3)
            cp.paragraph_format.line_spacing = 1.15 if compact else 1.25
            if cell_text:
                r = cp.add_run(cell_text)
                r.bold = is_bold_col[c_idx]
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)
    cover_elements.append(meta_table._tbl)

    # Pie de carátula: TACNA - PERÚ y Año
    cover_elements.append(_create_formatted_paragraph(
        doc, ciudad_pais, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True,
        space_before=before_ciudad, space_after=4, line_spacing=1.15
    )._p)
    year_p = _create_formatted_paragraph(
        doc, anio, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True,
        space_before=0, space_after=0, line_spacing=1.15
    )
    cover_elements.append(year_p._p)

    # Mover todos los elementos de la carátula antes del primer elemento real del cuerpo
    for el in cover_elements:
        first_body_el.addprevious(el)

    # Transición limpia a página 2 sin crear hojas en blanco:
    # Si el primer elemento del cuerpo es un párrafo, usar page_break_before=True;
    # si es una tabla u otro elemento, agregar un salto de página al final de year_p.
    if first_body_el.tag.endswith("p"):
        first_body_p = Paragraph(first_body_el, doc)
        first_body_p.paragraph_format.page_break_before = True
    elif not first_body_el.tag.endswith("sectPr"):
        year_p.add_run().add_break(WD_BREAK.PAGE)


def _fix_tables(doc, font_name: str, font_size: int) -> int:
    """
    Protege todas las tablas del documento contra cortes al inicio:
    - Convierte tablas flotantes a en línea.
    - Vincula títulos/subtítulos previos (ej. 'Tabla 1' + título APA) al inicio de la tabla.
    - Evita que la fila de criterios (encabezado) se separe de los datos (keep_with_next).
    - Activa repetición de criterios (tblHeader) y evita filas partidas (cantSplit) en orden OOXML válido.
    - Mantiene completas las tablas compactas sin forzar cadenas > 1 página que Word rechazaría.
    """
    fixed_count = 0
    for table in doc.tables:
        num_rows = len(table.rows)
        if num_rows == 0:
            continue

        fixed_count += 1
        _make_table_inline(table)

        # 1. Vincular hasta 2 párrafos de título/número de tabla inmediatamente anteriores (+ vacíos intermedios)
        prev_el = table._tbl.getprevious()
        non_empty_linked = 0
        while prev_el is not None and non_empty_linked < 2:
            if prev_el.tag.endswith("p"):
                prev_p = Paragraph(prev_el, doc)
                prev_txt = prev_p.text.strip()
                if not prev_txt:
                    prev_p.paragraph_format.keep_with_next = True
                else:
                    # Vincular si es un título de tabla/cuadro o encabezado corto (< 28 palabras)
                    if len(prev_txt.split()) <= 28:
                        prev_p.paragraph_format.keep_with_next = True
                        non_empty_linked += 1
                    else:
                        break
            elif prev_el.tag.endswith("tbl"):
                break
            prev_el = prev_el.getprevious()

        # 2. Evaluar tamaño total de la tabla para decidir la estrategia segura de keep_with_next
        header_rows = _detect_header_row_count(table)
        total_chars = sum(
            len(p.text.strip())
            for row in table.rows
            for cell in row.cells
            for p in cell.paragraphs
        )
        is_compact_table = (num_rows <= 8 and total_chars <= 1800)

        # Para tablas largas: mantener el encabezado unido al menos con la primera fila de datos
        # (y hasta la segunda si no es excesivamente extensa) para nunca cortar al inicio.
        first_data_chars = 0
        if num_rows > header_rows:
            first_data_chars = sum(
                len(p.text.strip())
                for cell in table.rows[header_rows].cells
                for p in cell.paragraphs
            )
        min_keep_rows = header_rows
        if num_rows > header_rows + 1 and first_data_chars < 500:
            min_keep_rows = header_rows + 1

        # 3. Aplicar reglas a cada fila y celda
        for r_idx, row in enumerate(table.rows):
            _set_row_cant_split(row)
            is_header = r_idx < header_rows
            if is_header:
                _set_row_tbl_header(row)

            if r_idx == num_rows - 1:
                keep_this_row_with_next = False
            elif is_compact_table:
                keep_this_row_with_next = True
            else:
                keep_this_row_with_next = (r_idx < min_keep_rows)

            for cell in row.cells:
                for p in cell.paragraphs:
                    pf = p.paragraph_format
                    pf.first_line_indent = Inches(0)
                    pf.left_indent = Inches(0)
                    pf.space_before = Pt(2)
                    pf.space_after = Pt(2)
                    pf.line_spacing = 1.15
                    pf.keep_together = True
                    pf.keep_with_next = keep_this_row_with_next

                    for run in p.runs:
                        run.font.name = font_name
                        run.font.size = Pt(max(font_size - 1, 10))
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        if is_header:
                            run.bold = True

    return fixed_count


def analyze_document(file_bytes: bytes, standard_mode: str = "UNJBG + APA 7") -> dict:
    """Analiza un archivo .docx y devuelve el diagnóstico detallado de puntos a corregir."""
    doc = Document(io.BytesIO(file_bytes))
    issues = []
    stats = {
        "total_paragraphs": 0,
        "word_count": 0,
        "tables_count": len(doc.tables),
        "has_references": False,
        "has_conclusions": False,
        "citations_found": 0,
    }

    is_unjbg = "UNJBG" in standard_mode
    expected_left_margin = 1.18 if is_unjbg else 1.0  # 3.0 cm vs 2.54 cm
    expected_w = 8.27 if is_unjbg else 8.5            # A4 vs Carta
    expected_h = 11.69 if is_unjbg else 11.0

    # 1. Revisión de página y márgenes
    for idx, section in enumerate(doc.sections, start=1):
        w_in = section.page_width.inches if section.page_width else 0
        h_in = section.page_height.inches if section.page_height else 0
        if not (_is_close(w_in, expected_w, 0.12) and _is_close(h_in, expected_h, 0.12)):
            paper_label = "A4 (21.0 x 29.7 cm)" if is_unjbg else "Carta (21.59 x 27.94 cm)"
            issues.append({
                "categoria": "Configuración de página",
                "severidad": "Alta",
                "ubicacion": f"Sección {idx}",
                "problema": f"Tamaño de papel actual ({w_in*2.54:.1f} x {h_in*2.54:.1f} cm) no coincide con {paper_label}.",
                "sugerencia": f"Configurar el papel en formato {paper_label}.",
                "auto_corregible": True,
            })

        margins = {
            "superior": (section.top_margin.inches if section.top_margin else 0, 1.0),
            "inferior": (section.bottom_margin.inches if section.bottom_margin else 0, 1.0),
            "izquierdo": (section.left_margin.inches if section.left_margin else 0, expected_left_margin),
            "derecho": (section.right_margin.inches if section.right_margin else 0, 1.0),
        }
        bad_margins = [
            f"{k}: {val*2.54:.2f} cm (esperado {exp*2.54:.2f} cm)"
            for k, (val, exp) in margins.items()
            if not _is_close(val, exp, 0.08)
        ]
        if bad_margins:
            sug = (
                "Aplicar márgenes UNJBG (3.0 cm izquierdo; 2.54 cm superior, inferior y derecho)."
                if is_unjbg
                else "Ajustar los 4 márgenes a 2.54 cm (1 pulgada)."
            )
            issues.append({
                "categoria": "Márgenes",
                "severidad": "Alta",
                "ubicacion": f"Sección {idx}",
                "problema": f"Márgenes fuera de norma ({', '.join(bad_margins)}).",
                "sugerencia": sug,
                "auto_corregible": True,
            })

    # Verificar si ya existe carátula UNJBG (y borde en primera página)
    first_texts = _normalize_text(" ".join(p.text for p in doc.paragraphs[:15] if p.text.strip()))
    has_unjbg_border = bool(doc.sections) and ("pgBorders" in doc.sections[0]._sectPr.xml)
    if is_unjbg and ("jorge basadre grohmann" not in first_texts or not has_unjbg_border):
        issues.append({
            "categoria": "Carátula UNJBG",
            "severidad": "Alta",
            "ubicacion": "Página 1",
            "problema": "Falta la carátula institucional UNJBG o su borde doble oficial en la primera página.",
            "sugerencia": "Activar la carátula modelo UNJBG en las opciones de autocorrección.",
            "auto_corregible": True,
        })

    # 2. Revisión de tablas (corte al inicio, separación de criterios y contenido)
    tables_without_header_keep = 0
    tables_without_cant_split = 0
    tables_without_repeat_header = 0
    floating_tables = 0

    for table in doc.tables:
        if not table.rows:
            continue
        # Ignorar la tabla invisible de metadatos de carátula (3 columnas con ":" en col 1)
        if (
            len(table.columns) == 3
            and len(table.rows) <= 8
            and table.rows[0].cells[1].text.strip() == ":"
        ):
            continue

        if table._tbl.tblPr.find(qn("w:tblpPr")) is not None:
            floating_tables += 1

        header_row = table.rows[0]
        if not _has_row_tbl_header(header_row):
            tables_without_repeat_header += 1

        header_paragraphs = [p for cell in header_row.cells for p in cell.paragraphs]
        if len(table.rows) > 1 and not all(p.paragraph_format.keep_with_next for p in header_paragraphs):
            tables_without_header_keep += 1

        if any(not _has_row_cant_split(r) for r in table.rows):
            tables_without_cant_split += 1

    if tables_without_header_keep > 0 or floating_tables > 0:
        issues.append({
            "categoria": "Tablas (Corte al inicio)",
            "severidad": "Alta",
            "ubicacion": f"{max(tables_without_header_keep, floating_tables)} tabla(s)",
            "problema": "Los criterios de tabla no están vinculados a su contenido (o la tabla es flotante) y pueden cortarse al final de página.",
            "sugerencia": "Fijar las tablas en línea y activar 'Conservar con el siguiente' en los criterios y primeras filas.",
            "auto_corregible": True,
        })

    if tables_without_cant_split > 0 or tables_without_repeat_header > 0:
        issues.append({
            "categoria": "Tablas (Paginación)",
            "severidad": "Media",
            "ubicacion": f"{max(tables_without_cant_split, tables_without_repeat_header)} tabla(s)",
            "problema": "Las tablas permiten partir filas entre hojas o no repiten automáticamente su fila de criterios.",
            "sugerencia": "Activar bloqueo de división de filas (cantSplit) y repetición de encabezado (tblHeader).",
            "auto_corregible": True,
        })

    # 3. Revisión de párrafos, tipografía, interlineado, sangría, conclusiones y referencias
    in_references = False
    ref_entries = []
    non_apa_fonts = set()
    spacing_errors = 0
    indent_errors = 0
    justified_errors = 0
    double_space_errors = 0
    hanging_indent_errors = 0

    citation_pattern = re.compile(r"\([A-ZÁÉÍÓÚÑ][a-zA-ZÁÉÍÓÚÑáéíóúñ\s&.,-]+,\s*\d{4}[a-z]?\)")
    bad_etal_pattern = re.compile(r"\bet\s+al\b(?!\.)")
    expected_spacing = 1.5 if is_unjbg else 2.0

    for i, p in enumerate(doc.paragraphs, start=1):
        text = p.text.strip()
        if not text:
            continue

        stats["total_paragraphs"] += 1
        words = text.split()
        stats["word_count"] += len(words)

        if _is_toc_paragraph(p):
            continue

        style_name = p.style.name if p.style else ""

        # Salir de referencias si comienzan Anexos
        if in_references and _is_annex_header(text, p):
            in_references = False
            continue

        # Detectar sección de Conclusiones
        if _is_conclusion_header(text, p):
            stats["has_conclusions"] = True
            if not _has_page_break_before(p):
                issues.append({
                    "categoria": "Saltos de página (Norma UNJBG/APA)",
                    "severidad": "Alta",
                    "ubicacion": f"Párrafo {i} ('{text}')",
                    "problema": "La sección de Conclusiones no inicia en una página nueva.",
                    "sugerencia": "Insertar un salto de página obligatorio antes de Conclusiones.",
                    "auto_corregible": True,
                })
            continue

        # Detectar sección de Referencias Bibliográficas
        if _is_reference_header(text, p):
            in_references = True
            stats["has_references"] = True
            if not _has_page_break_before(p):
                issues.append({
                    "categoria": "Saltos de página (Norma UNJBG/APA)",
                    "severidad": "Alta",
                    "ubicacion": f"Párrafo {i} ('{text}')",
                    "problema": "La sección de Referencias Bibliográficas no inicia en una página nueva.",
                    "sugerencia": "Insertar un salto de página obligatorio antes de Referencias Bibliográficas.",
                    "auto_corregible": True,
                })
            continue

        for run in p.runs:
            if run.text.strip() and run.font.name and run.font.name not in APA_FONTS:
                non_apa_fonts.add(run.font.name)

        if "  " in text:
            double_space_errors += 1

        pf = p.paragraph_format
        if pf.line_spacing not in (1.5, 2.0, None) and not (i <= 12 and is_unjbg):
            spacing_errors += 1

        if not in_references:
            stats["citations_found"] += len(citation_pattern.findall(text))

            if bad_etal_pattern.search(text):
                issues.append({
                    "categoria": "Citas en texto",
                    "severidad": "Media",
                    "ubicacion": f"Párrafo {i}",
                    "problema": "Se detectó 'et al' sin punto final.",
                    "sugerencia": "Escribir siempre 'et al.' con punto después de 'al'.",
                    "auto_corregible": True,
                })

            if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY and not is_unjbg:
                justified_errors += 1

            is_heading = (
                style_name.startswith("Heading")
                or style_name.startswith("Título")
                or _is_unjbg_numbered_heading(text)
            )
            if not is_heading and len(words) > 12:
                first_indent = pf.first_line_indent.inches if pf.first_line_indent else 0
                if not _is_close(first_indent, 0.5, 0.08):
                    indent_errors += 1
        else:
            ref_entries.append((i, text))
            left_in = pf.left_indent.inches if pf.left_indent else 0
            first_in = pf.first_line_indent.inches if pf.first_line_indent else 0
            if not (_is_close(left_in, 0.5, 0.08) and _is_close(first_in, -0.5, 0.08)):
                hanging_indent_errors += 1

    if non_apa_fonts:
        issues.append({
            "categoria": "Tipografía",
            "severidad": "Alta",
            "ubicacion": "Múltiples párrafos",
            "problema": f"Fuentes no admitidas detectadas: {', '.join(sorted(non_apa_fonts))}.",
            "sugerencia": "Unificar con Times New Roman 12 pt o Arial 11 pt.",
            "auto_corregible": True,
        })

    if spacing_errors > 0:
        issues.append({
            "categoria": "Interlineado",
            "severidad": "Alta",
            "ubicacion": f"{spacing_errors} párrafos",
            "problema": f"El interlineado no coincide con el estándar ({expected_spacing}).",
            "sugerencia": f"Aplicar interlineado {expected_spacing} y espaciado anterior/posterior en 0 pt.",
            "auto_corregible": True,
        })

    if justified_errors > 0:
        issues.append({
            "categoria": "Alineación",
            "severidad": "Media",
            "ubicacion": f"{justified_errors} párrafos",
            "problema": "Se detectó texto justificado (APA 7 estricto exige alineación a la izquierda).",
            "sugerencia": "Alinear los párrafos del cuerpo a la izquierda.",
            "auto_corregible": True,
        })

    if indent_errors > 0:
        issues.append({
            "categoria": "Sangría",
            "severidad": "Alta",
            "ubicacion": f"{indent_errors} párrafos",
            "problema": "Párrafos de cuerpo sin sangría de primera línea de 1.27 cm (0.5 pulg.).",
            "sugerencia": "Aplicar sangría de primera línea de 1.27 cm en los párrafos del cuerpo.",
            "auto_corregible": True,
        })

    if double_space_errors > 0:
        issues.append({
            "categoria": "Limpieza de texto",
            "severidad": "Baja",
            "ubicacion": f"{double_space_errors} párrafos",
            "problema": "Existen espacios dobles consecutivos entre palabras.",
            "sugerencia": "Eliminar espacios dobles para mantener un formato limpio.",
            "auto_corregible": True,
        })

    if not stats["has_references"]:
        issues.append({
            "categoria": "Estructura",
            "severidad": "Alta",
            "ubicacion": "Documento completo",
            "problema": "No se encontró una sección titulada 'Referencias' o 'Referencias Bibliográficas'.",
            "sugerencia": "Agregar la sección de Referencias en una página nueva al final del informe.",
            "auto_corregible": False,
        })
    else:
        if hanging_indent_errors > 0:
            issues.append({
                "categoria": "Referencias",
                "severidad": "Alta",
                "ubicacion": f"{hanging_indent_errors} entradas",
                "problema": "Las referencias no tienen sangría francesa de 1.27 cm (0.5 pulg.).",
                "sugerencia": "Aplicar sangría francesa a todas las entradas bibliográficas.",
                "auto_corregible": True,
            })

        ref_texts = [_normalize_text(t) for _, t in ref_entries]
        if ref_texts != sorted(ref_texts):
            issues.append({
                "categoria": "Referencias",
                "severidad": "Media",
                "ubicacion": "Sección Referencias",
                "problema": "Las referencias no están ordenadas alfabéticamente.",
                "sugerencia": "Ordenar alfabéticamente por el apellido del primer autor.",
                "auto_corregible": True,
            })

    return {"issues": issues, "stats": stats}


def fix_document(file_bytes: bytes, options: dict) -> tuple[bytes, dict]:
    """
    Aplica las correcciones automáticas UNJBG + APA 7 y devuelve:
    (bytes_del_docx_corregido, resumen_de_acciones_aplicadas).
    """
    doc = Document(io.BytesIO(file_bytes))
    font_name = options.get("font_name", "Times New Roman")
    font_size = APA_FONTS.get(font_name, 12)
    standard_mode = options.get("standard_mode", "UNJBG + APA 7")
    is_unjbg = "UNJBG" in standard_mode
    line_spacing_val = options.get("line_spacing", 1.5 if is_unjbg else 2.0)
    paper_size = options.get("paper_size", "A4" if is_unjbg else "Carta")
    body_alignment = (
        WD_ALIGN_PARAGRAPH.JUSTIFY
        if options.get("justify_body_unjbg", False)
        else WD_ALIGN_PARAGRAPH.LEFT
    )

    actions = {
        "cover_applied": False,
        "tables_protected": 0,
        "conclusions_breaks": 0,
        "references_breaks": 0,
        "annex_breaks": 0,
        "references_formatted": 0,
    }

    # 1. Configurar estilo Normal base
    normal_style = doc.styles["Normal"]
    normal_style.font.name = font_name
    normal_style.font.size = Pt(font_size)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)

    # 2. Configurar papel, márgenes y numeración superior derecha (omitida en carátula)
    left_margin = Cm(3.0) if (is_unjbg and options.get("unjbg_left_margin", True)) else Inches(1.0)
    p_width = Cm(21.0) if paper_size == "A4" else Inches(8.5)
    p_height = Cm(29.7) if paper_size == "A4" else Inches(11.0)

    for s_idx, section in enumerate(doc.sections):
        if options.get("fix_margins", True):
            section.page_width = p_width
            section.page_height = p_height
            section.top_margin = Inches(1.0)
            section.bottom_margin = Inches(1.0)
            section.left_margin = left_margin
            section.right_margin = Inches(1.0)

        if options.get("add_page_numbers", True):
            if s_idx == 0 and options.get("add_cover_page", True):
                section.different_first_page_header_footer = True
                fp_header = section.first_page_header
                if fp_header.paragraphs:
                    fp_header.paragraphs[0].text = ""

            header = section.header
            header.is_linked_to_previous = False
            hp = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            hp.text = ""
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            run = hp.add_run()
            run.font.name = font_name
            run.font.size = Pt(font_size)
            run.font.color.rgb = RGBColor(0, 0, 0)
            _add_page_number_to_run(run)

    # 3. Proteger tablas contra cortes ANTES de insertar la tabla invisible de la carátula
    if options.get("fix_tables", True):
        actions["tables_protected"] = _fix_tables(doc, font_name, font_size)

    # 4. Corregir párrafos, saltos de página obligatorios y referencias
    in_references = False
    ref_paragraphs = []

    for p in doc.paragraphs:
        stripped = p.text.strip()
        if not stripped:
            continue

        if _is_toc_paragraph(p):
            continue

        style_name = p.style.name if p.style else ""

        # Limpieza de dobles espacios y 'et al.'
        if options.get("fix_text_details", True):
            for run in p.runs:
                if "  " in run.text:
                    run.text = re.sub(r" {2,}", " ", run.text)
                if re.search(r"\bet\s+al\b(?!\.)", run.text):
                    run.text = re.sub(r"\bet\s+al\b(?!\.)", "et al.", run.text)

        # Detectar inicio de ANEXOS (cierra sección de referencias y aplica salto de página)
        if _is_annex_header(stripped, p):
            in_references = False
            if options.get("page_break_references", True):
                _remove_manual_page_breaks_before(p)
                p.paragraph_format.page_break_before = True
                actions["annex_breaks"] += 1
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.first_line_indent = Inches(0)
            p.paragraph_format.left_indent = Inches(0)
            p.paragraph_format.line_spacing = line_spacing_val
            for run in p.runs:
                run.bold = True
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(0, 0, 0)
            continue

        # Detectar inicio de CONCLUSIONES -> salto de página obligatorio
        if _is_conclusion_header(stripped, p):
            in_references = False
            if options.get("page_break_conclusions", True):
                _remove_manual_page_breaks_before(p)
                p.paragraph_format.page_break_before = True
                actions["conclusions_breaks"] += 1
            p.paragraph_format.keep_with_next = True
            p.paragraph_format.first_line_indent = Inches(0)
            p.paragraph_format.left_indent = Inches(0)
            p.paragraph_format.line_spacing = line_spacing_val
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            p.alignment = (
                WD_ALIGN_PARAGRAPH.LEFT
                if _is_unjbg_numbered_heading(stripped)
                else WD_ALIGN_PARAGRAPH.CENTER
            )
            for run in p.runs:
                run.bold = True
                run.italic = False
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(0, 0, 0)
            continue

        # Detectar inicio de REFERENCIAS BIBLIOGRÁFICAS -> salto de página obligatorio
        if _is_reference_header(stripped, p):
            in_references = True
            if options.get("page_break_references", True):
                _remove_manual_page_breaks_before(p)
                p.paragraph_format.page_break_before = True
                actions["references_breaks"] += 1
            p.paragraph_format.keep_with_next = True
            p.alignment = (
                WD_ALIGN_PARAGRAPH.LEFT
                if _is_unjbg_numbered_heading(stripped)
                else WD_ALIGN_PARAGRAPH.CENTER
            )
            p.paragraph_format.first_line_indent = Inches(0)
            p.paragraph_format.left_indent = Inches(0)
            p.paragraph_format.line_spacing = line_spacing_val
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(6)
            for run in p.runs:
                run.bold = True
                run.italic = False
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(0, 0, 0)
            continue

        # Tipografía uniforme
        if options.get("fix_font", True):
            for run in p.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(0, 0, 0)

        pf = p.paragraph_format
        if options.get("fix_spacing", True):
            pf.line_spacing = line_spacing_val
            pf.space_before = Pt(0)
            pf.space_after = Pt(0)

        if in_references:
            if options.get("fix_references", True):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.left_indent = Inches(0.5)
                pf.first_line_indent = Inches(-0.5)
                ref_paragraphs.append(p)
                actions["references_formatted"] += 1
        else:
            if _is_unjbg_numbered_heading(stripped):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.first_line_indent = Inches(0)
                pf.left_indent = Inches(0)
                pf.keep_with_next = True
                pf.space_before = Pt(6)
                pf.space_after = Pt(4)
                for run in p.runs:
                    run.bold = True
                    run.italic = False
            elif style_name in ("Heading 1", "Título 1"):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf.first_line_indent = Inches(0)
                pf.keep_with_next = True
                for run in p.runs:
                    run.bold = True
                    run.italic = False
            elif style_name in ("Heading 2", "Título 2"):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.first_line_indent = Inches(0)
                pf.keep_with_next = True
                for run in p.runs:
                    run.bold = True
                    run.italic = False
            elif style_name in ("Heading 3", "Título 3"):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.first_line_indent = Inches(0)
                pf.keep_with_next = True
                for run in p.runs:
                    run.bold = True
                    run.italic = True
            else:
                if options.get("fix_alignment", True):
                    p.alignment = body_alignment
                if options.get("fix_indent", True) and len(stripped.split()) > 12:
                    pf.left_indent = Inches(0)
                    pf.first_line_indent = Inches(0.5)

    # 5. Ordenar referencias alfabéticamente si se seleccionó
    if options.get("sort_references", False) and len(ref_paragraphs) > 1:
        sorted_texts = sorted(
            [p.text.strip() for p in ref_paragraphs],
            key=lambda s: _normalize_text(s),
        )
        for p, new_text in zip(ref_paragraphs, sorted_texts):
            p.text = new_text
            for run in p.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(0, 0, 0)

    # 6. Insertar carátula oficial UNJBG al principio
    if options.get("add_cover_page", True):
        build_unjbg_cover_page(
            doc,
            cover_data=options.get("cover_data", {}),
            replace_existing=options.get("replace_existing_cover", True),
        )
        actions["cover_applied"] = True

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue(), actions
