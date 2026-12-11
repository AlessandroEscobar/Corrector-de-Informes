import streamlit as st
from apa_engine import (
    APA_FONTS,
    get_unjbg_logo_bytes,
    analyze_document,
    fix_document,
)

st.set_page_config(
    page_title="Corrector UNJBG & APA 7.ª Edición (v4)",
    page_icon="🎓",
    layout="wide",
)

st.title("🎓 Corrector de Informes UNJBG & Formato APA 7.ª Edición")
st.markdown(
    "Sube tu **informe de laboratorio, informe académico, monografía o ensayo** en formato `.docx`. "
    "Corrige y **centra automáticamente la carátula**, la **comprime para que quepa en 1 sola página**, "
    "**coloca el escudo oficial de la UNJBG si no lo tiene**, protege las **tablas contra cortes en sus criterios** "
    "e inserta **saltos de página obligatorios antes de Conclusiones y Referencias Bibliográficas**."
)

# Barra lateral con configuración de norma y reglas
with st.sidebar:
    st.header("⚙️ Configuración de Norma")
    standard_mode = st.selectbox(
        "Estándar a aplicar",
        options=["UNJBG + APA 7", "APA 7 Estricto"],
        index=0,
        help="UNJBG + APA 7 configura hoja A4, margen izquierdo 3.0 cm, carátula oficial UNJBG y saltos normativos.",
    )
    is_unjbg_mode = "UNJBG" in standard_mode

    paper_size_opt = st.selectbox(
        "Tamaño de papel",
        options=["A4", "Carta"],
        index=0 if is_unjbg_mode else 1,
        help="En Perú / UNJBG el estándar es A4 (21 x 29.7 cm); en APA 7 estricto es Carta.",
    )
    selected_font = st.selectbox(
        "Tipografía",
        options=list(APA_FONTS.keys()),
        index=0,
    )
    st.caption(f"Tamaño aplicado automáticamente: **{APA_FONTS[selected_font]} pt**")

    line_spacing_opt = st.selectbox(
        "Interlineado del cuerpo",
        options=[1.5, 2.0],
        index=0 if is_unjbg_mode else 1,
    )

    st.divider()
    st.subheader("🪪 Opciones de Carátula")
    cover_mode_choice = st.radio(
        "¿Cómo corregir la carátula?",
        options=[
            "Corregir carátula del archivo (mantener mis datos)",
            "Reemplazar con carátula UNJBG del formulario",
            "No modificar la carátula",
        ],
        index=0,
        help=(
            "La primera opción centra y comprime a 1 página tu carátula actual (poniendo el escudo UNJBG si falta); "
            "si tu archivo no tiene carátula, crea una automáticamente con el formulario."
        ),
    )
    cover_mode_map = {
        "Corregir carátula del archivo (mantener mis datos)": "fix_existing",
        "Reemplazar con carátula UNJBG del formulario": "replace_template",
        "No modificar la carátula": "none",
    }
    cover_mode_key = cover_mode_map[cover_mode_choice]

    opt_force_logo = st.checkbox(
        "Reemplazar imagen actual de carátula por escudo UNJBG",
        value=False,
        help="Si no tiene logo, el escudo UNJBG se inserta SIEMPRE de forma automática. Marca esto solo si ya tiene otra imagen y quieres cambiarla por el escudo UNJBG.",
    )
    opt_double_border = st.checkbox(
        "Borde doble UNJBG solo en página 1",
        value=is_unjbg_mode,
    )

    st.divider()
    st.subheader("Reglas de Autocorrección")
    opt_margins = st.checkbox("Corregir márgenes y tamaño de papel", value=True)
    opt_unjbg_left = st.checkbox(
        "Margen izquierdo 3.0 cm (norma UNJBG)",
        value=is_unjbg_mode,
    )
    opt_tables = st.checkbox(
        "Proteger tablas (criterios unidos al contenido)",
        value=True,
        help="Impide que el encabezado de la tabla quede separado al final de una hoja o que las filas se partan.",
    )
    opt_break_conc = st.checkbox("Salto de página antes de Conclusiones", value=True)
    opt_break_refs = st.checkbox("Salto de página antes de Referencias Bibliográficas", value=True)
    opt_font = st.checkbox("Unificar tipografía y color negro", value=True)
    opt_spacing = st.checkbox("Aplicar interlineado y espaciado 0 pt", value=True)
    opt_alignment = st.checkbox("Normalizar alineación de párrafos", value=True)
    opt_justify_unjbg = st.checkbox(
        "Justificar párrafos del cuerpo (estilo informe UNJBG)",
        value=is_unjbg_mode,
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

    if st.session_state.get("last_uploaded_name") != uploaded_file.name:
        st.session_state["last_uploaded_name"] = uploaded_file.name
        st.session_state.pop("corrected_bytes", None)
        st.session_state.pop("fix_actions", None)
        st.session_state.pop("post_report", None)

    with st.spinner("Analizando documento bajo normas UNJBG y APA 7..."):
        report = analyze_document(file_bytes, standard_mode=standard_mode)

    issues = report["issues"]
    stats = report["stats"]

    # Métricas principales
    col1, col2, col3, col4, col5 = st.columns(5)
    col1.metric("Palabras", f"{stats['word_count']:,}")
    col2.metric("Carátula", "Detectada" if stats["has_cover"] else "No detectada")
    col3.metric("Logo UNJBG", "Sí" if stats["has_cover_logo"] else "Falta")
    col4.metric("Tablas", stats["tables_count"])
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
        st.subheader("Carátula Oficial UNJBG (Centrada y Comprimida a 1 Página)")
        st.caption(
            "Estos datos se usan si eliges 'Reemplazar con carátula UNJBG del formulario' "
            "o si tu archivo subido no tiene carátula."
        )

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
            st.markdown("**Escudo Institucional UNJBG**")
            st.image(get_unjbg_logo_bytes(), width=150, caption="Escudo UNJBG listo (siempre disponible)")
            custom_logo = st.file_uploader(
                "Cambiar escudo (opcional, PNG/JPG)",
                type=["png", "jpg", "jpeg"],
            )

    with tab_fix:
        st.subheader("Aplicar correcciones UNJBG + APA 7 automáticamente")
        st.markdown(
            """Al presionar el botón se generará un nuevo archivo `.docx` con:
- **Carátula 100 % centrada y comprimida a 1 sola página** (elimina espacios sobrantes y ajusta tamaños automáticamente).
- **Escudo UNJBG garantizado** (si la carátula no tiene logo, se lo inserta automáticamente).
- **Borde doble institucional** solo en la página 1 y sin número de página en la carátula.
- **Tablas protegidas** (criterios unidos a su contenido, repetición de encabezado y filas sin cortes).
- **Saltos de página automáticos** al iniciar **Conclusiones** y **Referencias Bibliográficas**."""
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
                "paper_size": paper_size_opt,
                "font_name": selected_font,
                "line_spacing": line_spacing_opt,
                "cover_mode": cover_mode_key,
                "replace_existing_cover": True,
                "force_unjbg_logo": opt_force_logo,
                "cover_double_border": opt_double_border,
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

            with st.spinner("Corrigiendo carátula, tablas y normas UNJBG + APA 7..."):
                corrected_bytes, actions = fix_document(file_bytes, fix_options)
                post_report = analyze_document(corrected_bytes, standard_mode=standard_mode)

            st.session_state["corrected_bytes"] = corrected_bytes
            st.session_state["fix_actions"] = actions
            st.session_state["post_report"] = post_report

        if "corrected_bytes" in st.session_state:
            actions = st.session_state["fix_actions"]
            post_issues = st.session_state["post_report"]["issues"]
            new_filename = uploaded_file.name.replace(".docx", "_UNJBG_APA7.docx")

            st.success("¡Informe corregido y verificado con éxito!")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Carátula", actions["cover_mode_label"] if actions["cover_applied"] else "Omitida")
            m2.metric("Escudo UNJBG", "Insertado" if actions["cover_logo_inserted"] else "Conservado")
            m3.metric(
                "Ajuste 1 página",
                f"{actions['cover_height_pt']:.0f}/{actions['cover_budget_pt']:.0f} pt"
                if actions["cover_applied"]
                else "N/A",
            )
            m4.metric("Errores restantes", len(post_issues))

            if actions["cover_applied"]:
                st.caption(f"Compresión de carátula aplicada: **{actions['cover_compression_stage']}**")

            if actions["conclusions_breaks"] == 0 and opt_break_conc:
                st.info("Nota: No se encontró un subtítulo de 'Conclusiones' en tu archivo para insertar el salto de página.")
            if actions["references_breaks"] == 0 and opt_break_refs:
                st.info("Nota: No se encontró un subtítulo de 'Referencias' / 'Bibliografía' en tu archivo para insertar el salto de página.")

            st.download_button(
                label="⬇️ Descargar informe corregido (.docx)",
                data=st.session_state["corrected_bytes"],
                file_name=new_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
else:
    st.info("Sube un archivo `.docx` para auditarlo y aplicar automáticamente el formato UNJBG y APA 7.")
