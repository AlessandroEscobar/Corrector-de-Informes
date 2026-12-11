import io
import os
import re
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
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

REFERENCE_HEADERS = {
    "referencias",
    "referencias bibliográficas",
    "referencias bibliograficas",
    "bibliografía",
    "bibliografia",
    "references",
}

CONCLUSION_HEADERS = {
    "conclusiones",
    "conclusión",
    "conclusion",
    "conclusiones y recomendaciones",
}

# Detecta encabezados numerados estilo UNJBG (ej. "I. INTRODUCCIÓN", "V. CONCLUSIONES", "6. Referencias")
SECTION_PREFIX_RE = re.compile(
    r"^(?:[IVXLCDM]+|\d+)[\.\-\)]\s*(.+)$",
    re.IGNORECASE,
)

DEFAULT_LOGO_PATH = os.path.join(os.path.dirname(__file__), "assets", "escudo_unjbg.png")


def _strip_section_prefix(text: str) -> str:
    clean = text.strip().rstrip(":").strip()
    m = SECTION_PREFIX_RE.match(clean)
    if m:
        return m.group(1).strip()
    return clean


def _is_reference_header(text: str) -> bool:
    words = text.strip().split()
    if not words or len(words) > 5:
        return False
    core = _strip_section_prefix(text).lower()
    return core in REFERENCE_HEADERS


def _is_conclusion_header(text: str) -> bool:
    words = text.strip().split()
    if not words or len(words) > 5:
        return False
    core = _strip_section_prefix(text).lower()
    return core in CONCLUSION_HEADERS


def _is_unjbg_numbered_heading(text: str) -> bool:
    stripped = text.strip()
    if not stripped or len(stripped.split()) > 12:
        return False
    m = SECTION_PREFIX_RE.match(stripped)
    if not m:
        return False
    # Suele estar en mayúsculas o ser un título corto de sección
    title_part = m.group(1).strip()
    return title_part.isupper() or len(title_part.split()) <= 6


def _is_close(value_inches, target, tol=0.06):
    if value_inches is None:
        return False
    return abs(value_inches - target) <= tol


def _has_page_break_before(paragraph) -> bool:
    """Verifica si un párrafo fuerza inicio en nueva página (page_break_before o <w:br w:type='page'/>)."""
    if paragraph.paragraph_format.page_break_before:
        return True
    # Revisar runs del propio párrafo al inicio
    xml_str = paragraph._p.xml
    if 'w:type="page"' in xml_str:
        return True
    # Revisar el párrafo anterior inmediato por si contiene un salto de página al final
    prev_el = paragraph._p.getprevious()
    while prev_el is not None and prev_el.tag.endswith("p"):
        prev_xml = prev_el.xml
        if 'w:type="page"' in prev_xml:
            return True
        # Si el párrafo anterior tiene texto no vacío y no tiene salto de página, detener búsqueda
        prev_text = "".join(prev_el.itertext()).strip()
        if prev_text:
            break
        prev_el = prev_el.getprevious()
    return False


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
    """Aplica el borde doble negro únicamente en la primera página (carátula UNJBG)."""
    sectPr = section._sectPr
    for existing in sectPr.findall(qn("w:pgBorders")):
        sectPr.remove(existing)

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
    sectPr.append(pgBorders)


def _clear_table_borders(table):
    """Elimina todos los bordes de una tabla (para alinear datos de la carátula UNJBG)."""
    tblPr = table._tbl.tblPr
    for existing in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(existing)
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
    tblPr.append(borders)


def _set_row_cant_split(row):
    """Evita que una fila de tabla se parta por la mitad entre dos páginas."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def _set_row_tbl_header(row):
    """Marca la fila como encabezado repetible si la tabla abarca más de una página."""
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def _has_row_cant_split(row) -> bool:
    trPr = row._tr.trPr
    return trPr is not None and trPr.find(qn("w:cantSplit")) is not None


def _has_row_tbl_header(row) -> bool:
    trPr = row._tr.trPr
    return trPr is not None and trPr.find(qn("w:tblHeader")) is not None


def _insert_paragraph_before(anchor_p, text="", align=WD_ALIGN_PARAGRAPH.LEFT,
                             font_name="Times New Roman", font_size=12,
                             bold=False, italic=False, space_before=0,
                             space_after=0, line_spacing=1.15):
    """Inserta un párrafo formateado inmediatamente antes de `anchor_p`."""
    new_p = anchor_p.insert_paragraph_before()
    new_p.alignment = align
    pf = new_p.paragraph_format
    pf.first_line_indent = Inches(0)
    pf.left_indent = Inches(0)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    if text:
        run = new_p.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.name = font_name
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(0, 0, 0)
    return new_p


def _remove_existing_cover_until_body(doc):
    """
    Si el usuario elige reemplazar la carátula existente, elimina los párrafos
    y tablas previos al primer salto de página o al primer encabezado de contenido.
    """
    body = doc._body._body
    children = list(body)
    cut_index = None

    for idx, el in enumerate(children):
        if el.tag.endswith("sectPr"):
            break
        if el.tag.endswith("p"):
            txt = "".join(el.itertext()).strip()
            # Si encontramos salto de página explícito, cortamos justo después de él
            if 'w:type="page"' in el.xml:
                cut_index = idx + 1
                break
            # Si encontramos un encabezado de contenido real (ej. I. INTRODUCCIÓN, OBJETIVOS, RESUMEN)
            if txt:
                upper_txt = _strip_section_prefix(txt).upper()
                if any(
                    upper_txt.startswith(k)
                    for k in (
                        "INTRODUCCIÓN",
                        "INTRODUCCION",
                        "OBJETIVOS",
                        "OBJETIVO",
                        "RESUMEN",
                        "MARCO TEÓRICO",
                        "MARCO TEORICO",
                        "FUNDAMENTO TEÓRICO",
                        "FUNDAMENTO TEORICO",
                        "MATERIALES Y MÉTODOS",
                        "MATERIALES Y METODOS",
                        "DESARROLLO",
                    )
                ):
                    cut_index = idx
                    break

    if cut_index is not None and cut_index > 0:
        for el in children[:cut_index]:
            if not el.tag.endswith("sectPr"):
                body.remove(el)


def build_unjbg_cover_page(doc, cover_data: dict, replace_existing: bool = False):
    """
    Inserta la carátula institucional de la Universidad Nacional Jorge Basadre Grohmann
    siguiendo exactamente el modelo proporcionado (borde doble, encabezado universitario,
    escudo centrado, título entre comillas, bloque Docente/Nombre/Asignatura, TACNA - PERÚ y año).
    """
    if replace_existing:
        _remove_existing_cover_until_body(doc)

    # Asegurar que exista al menos un párrafo ancla al inicio del documento
    if not doc.paragraphs:
        doc.add_paragraph("")
    anchor_p = doc.paragraphs[0]

    # Aplicar borde doble en la primera página
    if doc.sections:
        _set_first_page_double_border(doc.sections[0])

    # 1. Encabezado Institucional (Arial Black / Arial Bold, centrado, mayúsculas)
    univ = cover_data.get("universidad", "UNIVERSIDAD NACIONAL JORGE BASADRE GROHMANN").strip().upper()
    facultad = cover_data.get("facultad", "FACULTAD DE INGENIERÍAS").strip().upper()
    escuela = cover_data.get("escuela", "ESCUELA PROFESIONAL DE MINAS").strip().upper()

    _insert_paragraph_before(
        anchor_p, univ, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Arial", font_size=15, bold=True, space_before=6, space_after=6, line_spacing=1.15
    )
    _insert_paragraph_before(
        anchor_p, facultad, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Arial", font_size=13, bold=True, space_before=0, space_after=6, line_spacing=1.15
    )
    _insert_paragraph_before(
        anchor_p, escuela, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Arial", font_size=13, bold=True, space_before=0, space_after=18, line_spacing=1.15
    )

    # 2. Escudo UNJBG centrado
    logo_p = _insert_paragraph_before(
        anchor_p, "", align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=6, space_after=22, line_spacing=1.0
    )
    logo_bytes = cover_data.get("logo_bytes")
    logo_stream = None
    if logo_bytes:
        logo_stream = io.BytesIO(logo_bytes)
    elif os.path.exists(DEFAULT_LOGO_PATH):
        logo_stream = DEFAULT_LOGO_PATH

    if logo_stream is not None:
        logo_run = logo_p.add_run()
        logo_run.add_picture(logo_stream, width=Inches(1.85))

    # 3. Tipo/Número de Informe y Título entre comillas
    tipo_informe = cover_data.get("tipo_informe", "INFORME DE LABORATORIO N°01").strip().upper()
    titulo_raw = cover_data.get("titulo_informe", "MATERIALES DE LABORATORIO").strip().strip('"“”')
    titulo_formatted = f'"{titulo_raw.upper()}"'

    _insert_paragraph_before(
        anchor_p, tipo_informe, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True, space_before=8, space_after=6, line_spacing=1.2
    )
    _insert_paragraph_before(
        anchor_p, titulo_formatted, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True, space_before=0, space_after=24, line_spacing=1.2
    )

    # 4. Tabla invisible perfectamente alineada para Docente / Nombre(s) / Asignatura
    docente = cover_data.get("docente", "Ing. César Abel Flores Tuso").strip()
    asignatura = cover_data.get("asignatura", "Química").strip()
    estudiantes_raw = cover_data.get("estudiantes", "Alex Junior Mamani Puma / 2022-101071").strip()
    estudiantes_lines = [line.strip() for line in estudiantes_raw.splitlines() if line.strip()]
    if not estudiantes_lines:
        estudiantes_lines = ["Estudiante / Código"]

    rows_spec = [
        ("Docente", ":", docente),
        ("Nombre", ":", estudiantes_lines[0]),
    ]
    for extra_student in estudiantes_lines[1:]:
        rows_spec.append(("", "", extra_student))
    rows_spec.append(("Asignatura", ":", asignatura))

    meta_table = doc.add_table(rows=len(rows_spec), cols=3)
    meta_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    meta_table.autofit = False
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
            cp.paragraph_format.space_before = Pt(3)
            cp.paragraph_format.space_after = Pt(3)
            cp.paragraph_format.line_spacing = 1.25
            if cell_text:
                r = cp.add_run(cell_text)
                r.bold = is_bold_col[c_idx]
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)

    # Mover la tabla de metadatos justo antes del anchor_p (antes del cuerpo del informe)
    anchor_p._p.addprevious(meta_table._tbl)

    # 5. Pie de carátula: TACNA - PERÚ y Año + Salto de página
    ciudad_pais = cover_data.get("ciudad_pais", "TACNA - PERÚ").strip().upper()
    anio = str(cover_data.get("anio", "2026")).strip()

    _insert_paragraph_before(
        anchor_p, ciudad_pais, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True, space_before=36, space_after=4, line_spacing=1.15
    )
    year_p = _insert_paragraph_before(
        anchor_p, anio, align=WD_ALIGN_PARAGRAPH.CENTER,
        font_name="Times New Roman", font_size=12, bold=True, space_before=0, space_after=0, line_spacing=1.15
    )
    # Salto de página al final de la carátula para que el contenido inicie en la pág. 2
    break_run = year_p.add_run()
    break_run.add_break(WD_BREAK.PAGE)


def analyze_document(file_bytes: bytes, standard_mode: str = "UNJBG + APA 7") -> dict:
    """Analiza un archivo .docx y devuelve un reporte detallado de puntos a corregir."""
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

    expected_left_margin = 1.18 if "UNJBG" in standard_mode else 1.0  # 3.0 cm vs 2.54 cm

    # 1. Revisión de página y márgenes
    for idx, section in enumerate(doc.sections, start=1):
        w_in = section.page_width.inches if section.page_width else 0
        h_in = section.page_height.inches if section.page_height else 0
        if not (_is_close(w_in, 8.5, 0.1) and _is_close(h_in, 11.0, 0.1)):
            issues.append({
                "categoria": "Configuración de página",
                "severidad": "Alta",
                "ubicacion": f"Sección {idx}",
                "problema": f"Tamaño de papel actual ({w_in:.2f} x {h_in:.2f} pulg.) no es Carta (8.5 x 11 pulg.).",
                "sugerencia": "Cambiar el tamaño de papel a Carta (US Letter) según normas UNJBG / APA 7.",
                "auto_corregible": True,
            })

        margins = {
            "superior": (section.top_margin.inches if section.top_margin else 0, 1.0),
            "inferior": (section.bottom_margin.inches if section.bottom_margin else 0, 1.0),
            "izquierdo": (section.left_margin.inches if section.left_margin else 0, expected_left_margin),
            "derecho": (section.right_margin.inches if section.right_margin else 0, 1.0),
        }
        bad_margins = [
            f'{k}: {val:.2f}" (esperado {exp:.2f}")'
            for k, (val, exp) in margins.items()
            if not _is_close(val, exp, 0.08)
        ]
        if bad_margins:
            sug = (
                "Aplicar márgenes UNJBG (3.0 cm izquierdo; 2.54 cm superior, inferior y derecho)."
                if "UNJBG" in standard_mode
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

    # Verificar si ya existe carátula UNJBG
    first_texts = " ".join(p.text.upper() for p in doc.paragraphs[:15] if p.text.strip())
    if "JORGE BASADRE GROHMANN" not in first_texts:
        issues.append({
            "categoria": "Carátula UNJBG",
            "severidad": "Alta",
            "ubicacion": "Página 1",
            "problema": "No se detectó la carátula institucional de la Universidad Nacional Jorge Basadre Grohmann.",
            "sugerencia": "Activar la generación/inserción de la carátula oficial UNJBG en el panel de corrección.",
            "auto_corregible": True,
        })

    # 2. Revisión de tablas (corte al inicio, separación de criterios y contenido)
    tables_without_header_keep = 0
    tables_without_cant_split = 0
    tables_without_repeat_header = 0

    for t_idx, table in enumerate(doc.tables, start=1):
        if not table.rows:
            continue
        header_row = table.rows[0]
        if not _has_row_tbl_header(header_row):
            tables_without_repeat_header += 1

        # Revisar si los criterios (fila 0) están protegidos contra separación de la fila 1
        header_keeps_next = all(
            p.paragraph_format.keep_with_next
            for cell in header_row.cells
            for p in cell.paragraphs
            if p.text.strip()
        )
        if not header_keeps_next:
            tables_without_header_keep += 1

        if any(not _has_row_cant_split(r) for r in table.rows):
            tables_without_cant_split += 1

    if tables_without_header_keep > 0:
        issues.append({
            "categoria": "Tablas (Corte al inicio)",
            "severidad": "Alta",
            "ubicacion": f"{tables_without_header_keep} tabla(s)",
            "problema": "Los criterios/encabezados de tabla no están vinculados a su contenido y pueden cortarse al final de página.",
            "sugerencia": "Activar 'Conservar con el siguiente' en los criterios y mantener unidas las filas iniciales de la tabla.",
            "auto_corregible": True,
        })

    if tables_without_cant_split > 0 or tables_without_repeat_header > 0:
        issues.append({
            "categoria": "Tablas (Paginación)",
            "severidad": "Media",
            "ubicacion": f"{max(tables_without_cant_split, tables_without_repeat_header)} tabla(s)",
            "problema": "Las tablas permiten dividir filas a la mitad entre páginas o no repiten su fila de criterios.",
            "sugerencia": "Bloquear división de filas (cantSplit) y repetir encabezados (tblHeader) automáticamente.",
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
    bad_etal_pattern = re.compile(r"et\s+al(?!\.)")
    expected_spacing = 1.5 if "UNJBG" in standard_mode else 2.0

    for i, p in enumerate(doc.paragraphs, start=1):
        text = p.text.strip()
        if not text:
            continue

        stats["total_paragraphs"] += 1
        words = text.split()
        stats["word_count"] += len(words)

        style_name = p.style.name if p.style else ""

        # Detectar sección de Conclusiones
        if _is_conclusion_header(text):
            stats["has_conclusions"] = True
            if not _has_page_break_before(p):
                issues.append({
                    "categoria": "Saltos de página (Norma UNJBG/APA)",
                    "severidad": "Alta",
                    "ubicacion": f"Párrafo {i} ('{text}')",
                    "problema": "La sección de Conclusiones no inicia en una página nueva.",
                    "sugerencia": "Insertar un salto de página obligatorio antes del título de Conclusiones.",
                    "auto_corregible": True,
                })
            continue

        # Detectar sección de Referencias Bibliográficas
        if _is_reference_header(text):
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

        # Revisar fuentes en los runs
        for run in p.runs:
            if run.text.strip() and run.font.name and run.font.name not in APA_FONTS:
                non_apa_fonts.add(run.font.name)

        # Revisar dobles espacios
        if "  " in text:
            double_space_errors += 1

        # Revisar interlineado
        pf = p.paragraph_format
        if pf.line_spacing not in (1.5, 2.0, None):
            spacing_errors += 1

        # Revisar cuerpo vs referencias
        if not in_references:
            citations = citation_pattern.findall(text)
            stats["citations_found"] += len(citations)

            if bad_etal_pattern.search(text):
                issues.append({
                    "categoria": "Citas en texto",
                    "severidad": "Media",
                    "ubicacion": f"Párrafo {i}",
                    "problema": "Se detectó 'et al' sin punto final.",
                    "sugerencia": "Escribir siempre 'et al.' con punto después de 'al'.",
                    "auto_corregible": True,
                })

            if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY and "APA 7" in standard_mode and "UNJBG" not in standard_mode:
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

        ref_texts = [t.lower() for _, t in ref_entries]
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


def _fix_tables(doc, font_name: str, font_size: int):
    """
    Evita que las tablas se corten al inicio separando los criterios (fila de encabezado)
    de su contenido, evita filas partidas entre páginas y aplica formato limpio.
    """
    for table in doc.tables:
        num_rows = len(table.rows)
        if num_rows == 0:
            continue

        # 1. Evitar que el párrafo anterior (ej. "Tabla 1. ...") se separe del inicio de la tabla
        prev_el = table._tbl.getprevious()
        while prev_el is not None:
            if prev_el.tag.endswith("p"):
                prev_text = "".join(prev_el.itertext()).strip()
                if prev_text:
                    pPr = prev_el.get_or_add_pPr()
                    if pPr.find(qn("w:keepNext")) is None:
                        pPr.append(OxmlElement("w:keepNext"))
                    break
            elif prev_el.tag.endswith("tbl"):
                break
            prev_el = prev_el.getprevious()

        # 2. Configurar filas para evitar cortes entre criterios y contenido
        for r_idx, row in enumerate(table.rows):
            _set_row_cant_split(row)
            if r_idx == 0:
                _set_row_tbl_header(row)

            # Si es la fila de criterios (fila 0) O si es una tabla compacta (<= 15 filas),
            # vincular cada fila con la siguiente para que no se corte ni al inicio ni en bloques pequeños.
            keep_row_with_next = (r_idx == 0 and num_rows > 1) or (num_rows <= 15 and r_idx < num_rows - 1)

            for cell in row.cells:
                for p in cell.paragraphs:
                    pf = p.paragraph_format
                    pf.first_line_indent = Inches(0)
                    pf.left_indent = Inches(0)
                    pf.space_before = Pt(2)
                    pf.space_after = Pt(2)
                    pf.line_spacing = 1.15
                    if keep_row_with_next:
                        pf.keep_with_next = True
                    for run in p.runs:
                        run.font.name = font_name
                        run.font.size = Pt(max(font_size - 1, 10))
                        run.font.color.rgb = RGBColor(0, 0, 0)
                        if r_idx == 0:
                            run.bold = True


def fix_document(file_bytes: bytes, options: dict) -> bytes:
    """Aplica las correcciones automáticas UNJBG + APA 7 y devuelve el .docx corregido."""
    doc = Document(io.BytesIO(file_bytes))
    font_name = options.get("font_name", "Times New Roman")
    font_size = APA_FONTS.get(font_name, 12)
    standard_mode = options.get("standard_mode", "UNJBG + APA 7")
    line_spacing_val = options.get("line_spacing", 1.5 if "UNJBG" in standard_mode else 2.0)
    body_alignment = (
        WD_ALIGN_PARAGRAPH.JUSTIFY
        if options.get("justify_body_unjbg", False)
        else WD_ALIGN_PARAGRAPH.LEFT
    )

    # 1. Configurar estilo Normal base
    normal_style = doc.styles["Normal"]
    normal_style.font.name = font_name
    normal_style.font.size = Pt(font_size)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)

    # 2. Configurar página, márgenes y numeración (omitiendo numeración en carátula)
    left_margin_in = Inches(1.18) if ("UNJBG" in standard_mode and options.get("unjbg_left_margin", True)) else Inches(1.0)

    for s_idx, section in enumerate(doc.sections):
        if options.get("fix_margins", True):
            section.page_width = Inches(8.5)
            section.page_height = Inches(11.0)
            section.top_margin = Inches(1.0)
            section.bottom_margin = Inches(1.0)
            section.left_margin = left_margin_in
            section.right_margin = Inches(1.0)

        if options.get("add_page_numbers", True):
            if s_idx == 0 and options.get("add_cover_page", True):
                section.different_first_page_header_footer = True
                # Limpiar encabezado de primera página (carátula sin número)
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

    # 3. Corregir tablas (antes de insertar la tabla de metadatos de la carátula)
    if options.get("fix_tables", True):
        _fix_tables(doc, font_name, font_size)

    # 4. Corregir párrafos del cuerpo, saltos de página y referencias
    in_references = False
    ref_paragraphs = []

    for p in doc.paragraphs:
        raw_text = p.text
        stripped = raw_text.strip()
        if not stripped:
            continue

        style_name = p.style.name if p.style else ""

        # Limpieza básica de texto (dobles espacios y 'et al.')
        if options.get("fix_text_details", True):
            for run in p.runs:
                if "  " in run.text:
                    run.text = re.sub(r" {2,}", " ", run.text)
                if re.search(r"et\s+al(?!\.)", run.text):
                    run.text = re.sub(r"et\s+al(?!\.)", "et al.", run.text)

        # Detectar inicio de CONCLUSIONES -> salto de página obligatorio
        if _is_conclusion_header(stripped):
            if options.get("page_break_conclusions", True):
                p.paragraph_format.page_break_before = True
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
        if _is_reference_header(stripped):
            in_references = True
            if options.get("page_break_references", True):
                p.paragraph_format.page_break_before = True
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

        # Aplicar tipografía uniforme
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

        # Formato según tipo de párrafo
        if in_references:
            if options.get("fix_references", True):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.left_indent = Inches(0.5)
                pf.first_line_indent = Inches(-0.5)
                ref_paragraphs.append(p)
        else:
            # Encabezados numerados UNJBG (ej. "I. INTRODUCCIÓN", "II. OBJETIVOS")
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
                # Cuerpo de texto normal
                if options.get("fix_alignment", True):
                    p.alignment = body_alignment
                if options.get("fix_indent", True) and len(stripped.split()) > 12:
                    pf.left_indent = Inches(0)
                    pf.first_line_indent = Inches(0.5)

    # 5. Ordenar referencias alfabéticamente si está marcado
    if options.get("sort_references", False) and len(ref_paragraphs) > 1:
        sorted_texts = sorted([p.text.strip() for p in ref_paragraphs], key=lambda s: s.lower())
        for p, new_text in zip(ref_paragraphs, sorted_texts):
            p.text = new_text
            for run in p.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(0, 0, 0)

    # 6. Insertar carátula oficial UNJBG al inicio si está activada
    if options.get("add_cover_page", True):
        build_unjbg_cover_page(
            doc,
            cover_data=options.get("cover_data", {}),
            replace_existing=options.get("replace_existing_cover", False),
        )

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue()
