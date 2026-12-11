import os
import streamlit as st
from apa_engine import APA_FONTS, DEFAULT_LOGO_PATH, analyze_document, fix_document

st.set_page_config(
    page_title="Corrector UNJBG & APA 7.ª Edición",
    page_icon="🎓",
    layout="wide",
)

st.title("🎓 Corrector de Informes UNJBG & Formato APA 7.ª Edición")
st.markdown(
    "Sube tu **informe de laboratorio, informe académico, monografía o ensayo** en formato `.docx`. "
    "Audita el formato según las **normas de la Universidad Nacional Jorge Basadre Grohmann (UNJBG) y APA 7**, "
    "genera la **carátula oficial UNJBG**, evita que las **tablas se corten en sus criterios** e inserta "
    "**saltos de página obligatorios antes de Conclusiones y Referencias Bibliográficas**."
)

# Barra lateral con configuración de norma y reglas
with st.sidebar:
    st.header("⚙️ Configuración de Norma")
    standard_mode = st.selectbox(
        "Estándar a aplicar",
        options=["UNJBG + APA 7", "APA 7 Estricto"],
        index=0,
        help="UNJBG + APA 7 aplica márgenes de 3.0 cm izquierdo / 2.54 cm resto, carátula institucional y saltos normativos.",
    )
    selected_font = st.selectbox(
        "Tipografía",
        options=list(APA_FONTS.keys()),
        index=0,
    )
    st.caption(f"Tamaño de fuente aplicado: **{APA_FONTS[selected_font]} pt**")

    default_spacing = 1.5 if standard_mode == "UNJBG + APA 7" else 2.0
    line_spacing_opt = st.selectbox(
        "Interlineado del cuerpo",
        options=[1.5, 2.0],
        index=0 if default_spacing == 1.5 else 1,
        help="UNJBG admite 1.5 o 2.0; APA 7 estricto exige 2.0.",
    )

    st.divider()
    st.subheader("Reglas de Autocorrección")
    opt_cover = st.checkbox("Incluir carátula modelo UNJBG", value=True)
    opt_replace_cover = st.checkbox(
        "Reemplazar carátula previa si ya existe",
        value=False,
        help="Actívalo si tu documento ya tiene una carátula desordenada en la primera página.",
    )
    opt_margins = st.checkbox("Márgenes oficiales y papel Carta", value=True)
    opt_unjbg_left = st.checkbox(
        "Margen izquierdo 3.0 cm (encuadernado UNJBG)",
        value=(standard_mode == "UNJBG + APA 7"),
    )
    opt_tables = st.checkbox(
        "Evitar corte de tablas (criterios unidos al contenido)",
        value=True,
        help="Impide que el encabezado de la tabla quede solo al final de una hoja o que las filas se partan.",
    )
    opt_break_conc = st.checkbox("Salto de página antes de Conclusiones", value=True)
    opt_break_refs = st.checkbox("Salto de página antes de Referencias Bibliográficas", value=True)
    opt_font = st.checkbox("Unificar tipografía y color negro", value=True)
    opt_spacing = st.checkbox("Aplicar interlineado y espaciado 0 pt", value=True)
    opt_alignment = st.checkbox("Normalizar alineación de párrafos", value=True)
    opt_justify_unjbg = st.checkbox(
        "Justificar párrafos del cuerpo (estilo informe UNJBG)",
        value=False,
        help="Por defecto se alinea a la izquierda (APA 7). Márcalo si tu docente pide cuerpo justificado.",
    )
    opt_indent = st.checkbox("Sangría de primera línea (1.27 cm)", value=True)
    opt_page_num = st.checkbox("Numeración superior derecha (desde pág. 2)", value=True)
    opt_refs = st.checkbox("Sangría francesa en Referencias (1.27 cm)", value=True)
    opt_sort_refs = st.checkbox("Ordenar referencias alfabéticamente", value=False)
    opt_text = st.checkbox("Corregir dobles espacios y 'et al.'", value=True)

# Área de carga de archivo
uploaded_file = st.file_uploader(
    "Sube tu informe, monografía o ensayo en formato Word (.docx)",
    type=["docx"],
)

if uploaded_file is not None:
    file_bytes = uploaded_file.read()

    with st.spinner("Analizando documento bajo normas UNJBG y APA 7..."):
        report = analyze_document(file_bytes, standard_mode=standard_mode)

    issues = report["issues"]
    stats = report["stats"]

    # Métricas principales
    col1, col2, col3, col4, col5 = st.columns(5)
    col1.metric("Palabras", f"{stats['word_count']:,}")
    col2.metric("Párrafos", stats["total_paragraphs"])
    col3.metric("Tablas", stats["tables_count"])
    col4.metric("Citas", stats["citations_found"])
    col5.metric("Puntos a corregir", len(issues))

    st.divider()

    tab_diag, tab_cover, tab_fix = st.tabs([
        "🔍 Puntos a corregir",
        "🪪 Datos de Carátula UNJBG",
        "✨ Corrección automática",
    ])

    with tab_diag:
        if not issues:
            st.success("¡Excelente! No se detectaron errores de formato UNJBG / APA 7.")
        else:
            st.subheader(f"Se encontraron {len(issues)} aspectos por corregir")
            for item in issues:
                badge = "🔴" if item["severidad"] == "Alta" else ("🟡" if item["severidad"] == "Media" else "🔵")
                auto_tag = "✅ Auto-corregible" if item["auto_corregible"] else "✍️ Revisión manual"
                with st.expander(f"{badge} [{item['categoria']}] {item['problema']} — ({item['ubicacion']})"):
                    st.write(f"**Sugerencia normativa:** {item['sugerencia']}")
                    st.caption(f"Severidad: {item['severidad']} | Estado: {auto_tag}")

    with tab_cover:
        st.subheader("Personalizar Carátula Oficial UNJBG")
        st.caption("Sigue exactamente el modelo institucional con borde doble, escudo centrado y bloque de datos.")

        c_left, c_right = st.columns([2, 1])
        with c_left:
            univ_input = st.text_input(
                "Universidad",
                value="UNIVERSIDAD NACIONAL JORGE BASADRE GROHMANN",
            )
            fac_input = st.text_input(
                "Facultad",
                value="FACULTAD DE INGENIERÍAS",
            )
            esc_input = st.text_input(
                "Escuela Profesional",
                value="ESCUELA PROFESIONAL DE MINAS",
            )
            tipo_inf_input = st.text_input(
                "Tipo y número de informe",
                value="INFORME DE LABORATORIO N°01",
            )
            titulo_inf_input = st.text_input(
                "Título del trabajo (se encerrará automáticamente entre comillas)",
                value="MATERIALES DE LABORATORIO",
            )
            docente_input = st.text_input(
                "Docente",
                value="Ing. César Abel Flores Tuso",
            )
            estudiantes_input = st.text_area(
                "Estudiante(s) y Código(s) — un estudiante por línea",
                value="Alex Junior Mamani Puma  / 2022-101071\nKristhian Tacora Menéndez / 2022-101078",
                height=90,
            )
            asignatura_input = st.text_input("Asignatura", value="Química")
            c1, c2 = st.columns(2)
            ciudad_input = c1.text_input("Ciudad y País", value="TACNA - PERÚ")
            anio_input = c2.text_input("Año", value="2026")

        with c_right:
            st.markdown("**Escudo Institucional**")
            if os.path.exists(DEFAULT_LOGO_PATH):
                st.image(DEFAULT_LOGO_PATH, width=150, caption="Escudo UNJBG incluido")
            custom_logo = st.file_uploader(
                "Cambiar escudo (opcional, PNG/JPG)",
                type=["png", "jpg", "jpeg"],
            )

    with tab_fix:
        st.subheader("Aplicar correcciones UNJBG + APA 7 automáticamente")
        st.markdown(
            """Al presionar el botón se generará un nuevo archivo `.docx` con:
- **Carátula UNJBG** (si está activada en la barra lateral) con borde doble en primera página.
- **Tablas protegidas** para que nunca se separen los criterios (encabezado) de su contenido.
- **Saltos de página automáticos** al iniciar **Conclusiones** y **Referencias Bibliográficas**.
- **Márgenes, tipografía, interlineado, sangrías y numeración** según las normas."""
        )

        if st.button("🚀 Corregir documento ahora", type="primary", use_container_width=True):
            cover_payload = {
                "universidad": univ_input,
                "facultad": fac_input,
                "escuela": esc_input,
                "tipo_informe": tipo_inf_input,
                "titulo_informe": titulo_inf_input,
                "docente": docente_input,
                "estudiantes": estudiantes_input,
                "asignatura": asignatura_input,
                "ciudad_pais": ciudad_input,
                "anio": anio_input,
                "logo_bytes": custom_logo.read() if custom_logo is not None else None,
            }

            fix_options = {
                "standard_mode": standard_mode,
                "font_name": selected_font,
                "line_spacing": line_spacing_opt,
                "add_cover_page": opt_cover,
                "replace_existing_cover": opt_replace_cover,
                "cover_data": cover_payload,
                "fix_margins": opt_margins,
                "unjbg_left_margin": opt_unjbg_left,
                "fix_tables": opt_tables,
                "page_break_conclusions": opt_break_conc,
                "page_break_references": opt_break_refs,
                "fix_font": opt_font,
                "fix_spacing": opt_spacing,
                "fix_alignment": opt_alignment,
                "justify_body_unjbg": opt_justify_unjbg,
                "fix_indent": opt_indent,
                "add_page_numbers": opt_page_num,
                "fix_references": opt_refs,
                "sort_references": opt_sort_refs,
                "fix_text_details": opt_text,
            }

            with st.spinner("Generando informe corregido bajo normas UNJBG y APA 7..."):
                corrected_bytes = fix_document(file_bytes, fix_options)

            new_filename = uploaded_file.name.replace(".docx", "_UNJBG_APA7.docx")
            st.success("¡Informe corregido con éxito!")
            st.download_button(
                label="⬇️ Descargar informe corregido (.docx)",
                data=corrected_bytes,
                file_name=new_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
else:
    st.info("Sube un archivo `.docx` para auditarlo y aplicar automáticamente el formato UNJBG y APA 7.")
