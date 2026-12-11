import io
import re
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

# Fuentes permitidas oficialmente por APA 7.ª edición y sus tamaños recomendados
APA_FONTS = {
    "Times New Roman": 12,
    "Arial": 11,
    "Calibri": 11,
    "Georgia": 11,
    "Lucida Sans Unicode": 10,
}

REFERENCE_HEADERS = {"referencias", "referencias bibliográficas", "bibliografía", "references"}


def _is_close(value_inches, target, tol=0.05):
    if value_inches is None:
        return False
    return abs(value_inches - target) <= tol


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


def analyze_document(file_bytes: bytes) -> dict:
    """Analiza un archivo .docx y devuelve un reporte detallado de puntos a corregir."""
    doc = Document(io.BytesIO(file_bytes))
    issues = []
    stats = {
        "total_paragraphs": 0,
        "word_count": 0,
        "has_references": False,
        "citations_found": 0,
    }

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
                "sugerencia": "Cambiar el tamaño de papel a Carta (US Letter).",
                "auto_corregible": True,
            })

        margins = {
            "superior": section.top_margin.inches if section.top_margin else 0,
            "inferior": section.bottom_margin.inches if section.bottom_margin else 0,
            "izquierdo": section.left_margin.inches if section.left_margin else 0,
            "derecho": section.right_margin.inches if section.right_margin else 0,
        }
        bad_margins = [f'{k}: {v:.2f}"' for k, v in margins.items() if not _is_close(v, 1.0)]
        if bad_margins:
            issues.append({
                "categoria": "Márgenes",
                "severidad": "Alta",
                "ubicacion": f"Sección {idx}",
                "problema": f"Márgenes fuera de norma ({', '.join(bad_margins)}).",
                "sugerencia": "Ajustar los 4 márgenes a 2.54 cm (1 pulgada).",
                "auto_corregible": True,
            })

    # 2. Revisión de párrafos, tipografía, interlineado, sangría y citas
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

    for i, p in enumerate(doc.paragraphs, start=1):
        text = p.text.strip()
        if not text:
            continue

        stats["total_paragraphs"] += 1
        words = text.split()
        stats["word_count"] += len(words)

        lower_text = text.lower().rstrip(":")
        style_name = p.style.name if p.style else ""

        # Detectar sección de referencias
        if lower_text in REFERENCE_HEADERS and len(words) <= 3:
            in_references = True
            stats["has_references"] = True
            if lower_text != "referencias":
                issues.append({
                    "categoria": "Estructura",
                    "severidad": "Media",
                    "ubicacion": f"Párrafo {i}",
                    "problema": f"Se utilizó el título '{text}' en lugar de 'Referencias'.",
                    "sugerencia": "En APA 7 el título correcto es 'Referencias' (centrado y en negrita).",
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
        if pf.line_spacing not in (2.0, None):
            spacing_errors += 1

        # Revisar citas en el cuerpo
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

            # Alineación justificada (APA 7 exige alineación a la izquierda)
            if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                justified_errors += 1

            # Sangría de primera línea en párrafos normales (no títulos)
            is_heading = style_name.startswith("Heading") or style_name.startswith("Título")
            if not is_heading and len(words) > 12:
                first_indent = pf.first_line_indent.inches if pf.first_line_indent else 0
                if not _is_close(first_indent, 0.5, 0.08):
                    indent_errors += 1
        else:
            # Estamos en la sección de Referencias
            ref_entries.append((i, text))
            left_in = pf.left_indent.inches if pf.left_indent else 0
            first_in = pf.first_line_indent.inches if pf.first_line_indent else 0
            if not (_is_close(left_in, 0.5, 0.08) and _is_close(first_in, -0.5, 0.08)):
                hanging_indent_errors += 1

    # Consolidar errores repetitivos para no saturar el reporte
    if non_apa_fonts:
        issues.append({
            "categoria": "Tipografía",
            "severidad": "Alta",
            "ubicacion": "Múltiples párrafos",
            "problema": f"Fuentes no admitidas por APA 7 detectadas: {', '.join(sorted(non_apa_fonts))}.",
            "sugerencia": "Unificar todo el documento con una fuente APA 7 (ej. Times New Roman 12 pt o Arial 11 pt).",
            "auto_corregible": True,
        })

    if spacing_errors > 0:
        issues.append({
            "categoria": "Interlineado",
            "severidad": "Alta",
            "ubicacion": f"{spacing_errors} párrafos",
            "problema": "El interlineado no está configurado explícitamente en doble espacio (2.0).",
            "sugerencia": "Aplicar interlineado doble (2.0) y espaciado anterior/posterior en 0 pt.",
            "auto_corregible": True,
        })

    if justified_errors > 0:
        issues.append({
            "categoria": "Alineación",
            "severidad": "Media",
            "ubicacion": f"{justified_errors} párrafos",
            "problema": "Se detectó texto justificado.",
            "sugerencia": "APA 7 establece alineación a la izquierda sin justificar.",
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
            "problema": "No se encontró una sección titulada 'Referencias'.",
            "sugerencia": "Agregar la sección 'Referencias' al final del trabajo con las fuentes citadas.",
            "auto_corregible": False,
        })
    else:
        if hanging_indent_errors > 0:
            issues.append({
                "categoria": "Referencias",
                "severidad": "Alta",
                "ubicacion": f"{hanging_indent_errors} entradas",
                "problema": "Las referencias no tienen sangría francesa de 1.27 cm (0.5 pulg.).",
                "sugerencia": "Aplicar sangría francesa a todas las entradas de la lista de referencias.",
                "auto_corregible": True,
            })

        # Verificar orden alfabético de referencias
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


def fix_document(file_bytes: bytes, options: dict) -> bytes:
    """Aplica las correcciones automáticas seleccionadas y devuelve el .docx corregido."""
    doc = Document(io.BytesIO(file_bytes))
    font_name = options.get("font_name", "Times New Roman")
    font_size = APA_FONTS.get(font_name, 12)

    # 1. Configurar estilo Normal base
    normal_style = doc.styles["Normal"]
    normal_style.font.name = font_name
    normal_style.font.size = Pt(font_size)
    normal_style.font.color.rgb = RGBColor(0, 0, 0)

    # 2. Configurar página, márgenes y numeración
    for section in doc.sections:
        if options.get("fix_margins", True):
            section.page_width = Inches(8.5)
            section.page_height = Inches(11.0)
            section.top_margin = Inches(1.0)
            section.bottom_margin = Inches(1.0)
            section.left_margin = Inches(1.0)
            section.right_margin = Inches(1.0)

        if options.get("add_page_numbers", True):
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

    # 3. Corregir párrafos
    in_references = False
    ref_paragraphs = []

    for p in doc.paragraphs:
        raw_text = p.text
        stripped = raw_text.strip()
        if not stripped:
            continue

        lower_text = stripped.lower().rstrip(":")
        style_name = p.style.name if p.style else ""

        # Limpieza básica de texto (dobles espacios y 'et al.')
        if options.get("fix_text_details", True):
            for run in p.runs:
                if "  " in run.text:
                    run.text = re.sub(r" {2,}", " ", run.text)
                if re.search(r"\bet\s+al\b(?!\.)", run.text):
                    run.text = re.sub(r"\bet\s+al\b(?!\.)", "et al.", run.text)

        # Detectar inicio de Referencias
        if lower_text in REFERENCE_HEADERS and len(stripped.split()) <= 3:
            in_references = True
            p.text = "Referencias"
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.first_line_indent = Inches(0)
            p.paragraph_format.left_indent = Inches(0)
            p.paragraph_format.line_spacing = 2.0
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            for run in p.runs:
                run.bold = True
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

        # Aplicar interlineado doble y espaciado 0
        pf = p.paragraph_format
        if options.get("fix_spacing", True):
            pf.line_spacing = 2.0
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
            # Títulos (Niveles 1, 2 y 3 de APA 7)
            if style_name in ("Heading 1", "Título 1"):
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                pf.first_line_indent = Inches(0)
                for run in p.runs:
                    run.bold = True
                    run.italic = False
            elif style_name in ("Heading 2", "Título 2"):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.first_line_indent = Inches(0)
                for run in p.runs:
                    run.bold = True
                    run.italic = False
            elif style_name in ("Heading 3", "Título 3"):
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                pf.first_line_indent = Inches(0)
                for run in p.runs:
                    run.bold = True
                    run.italic = True
            else:
                # Cuerpo de texto normal
                if options.get("fix_alignment", True):
                    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                if options.get("fix_indent", True) and len(stripped.split()) > 12:
                    pf.left_indent = Inches(0)
                    pf.first_line_indent = Inches(0.5)

    # 4. Ordenar referencias alfabéticamente (conservando el texto plano de cada entrada)
    if options.get("sort_references", False) and len(ref_paragraphs) > 1:
        sorted_texts = sorted([p.text.strip() for p in ref_paragraphs], key=lambda s: s.lower())
        for p, new_text in zip(ref_paragraphs, sorted_texts):
            p.text = new_text
            for run in p.runs:
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(0, 0, 0)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)
    return output.getvalue()
