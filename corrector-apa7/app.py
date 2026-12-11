import streamlit as st
from apa_engine import APA_FONTS, analyze_document, fix_document

st.set_page_config(
    page_title="Corrector APA 7.ª Edición",
    page_icon="📄",
    layout="wide",
)

st.title("📄 Corrector Automático de Formato APA 7.ª Edición")
st.markdown(
    "Sube tu **informe, monografía o ensayo** en formato `.docx`. "
    "La aplicación detectará los errores de formato APA 7, te indicará qué corregir y te permitirá aplicar las correcciones automáticamente."
)

# Barra lateral con configuración de corrección
with st.sidebar:
    st.header("⚙️ Opciones de Corrección")
    doc_type = st.selectbox("Tipo de documento", ["Informe", "Monografía", "Ensayo"])
    selected_font = st.selectbox(
        "Tipografía APA 7 deseada",
        options=list(APA_FONTS.keys()),
        index=0,
        help="Todas estas fuentes son aceptadas oficialmente por APA 7.ª edición.",
    )
    st.caption(f"Tamaño aplicado automáticamente: **{APA_FONTS[selected_font]} pt**")

    st.divider()
    st.subheader("Reglas a corregir automáticamente")
    opt_margins = st.checkbox("Márgenes (2.54 cm) y papel Carta", value=True)
    opt_font = st.checkbox("Unificar fuente y color negro", value=True)
    opt_spacing = st.checkbox("Interlineado doble (2.0) y espaciado 0 pt", value=True)
    opt_alignment = st.checkbox("Alineación a la izquierda (sin justificar)", value=True)
    opt_indent = st.checkbox("Sangría de primera línea (1.27 cm)", value=True)
    opt_page_num = st.checkbox("Numeración en esquina superior derecha", value=True)
    opt_refs = st.checkbox("Sangría francesa en Referencias", value=True)
    opt_sort_refs = st.checkbox(
        "Ordenar referencias alfabéticamente",
        value=False,
        help="Nota: Al reordenar automáticamente, las cursivas internas de las referencias pueden perderse y deberán revisarse.",
    )
    opt_text = st.checkbox("Corregir dobles espacios y 'et al.'", value=True)

# Área de carga de archivo
uploaded_file = st.file_uploader(
    f"Sube tu {doc_type.lower()} en formato Word (.docx)",
    type=["docx"],
)

if uploaded_file is not None:
    file_bytes = uploaded_file.read()

    with st.spinner("Analizando documento bajo normas APA 7.ª edición..."):
        report = analyze_document(file_bytes)

    issues = report["issues"]
    stats = report["stats"]

    # Métricas principales
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Palabras", f"{stats['word_count']:,}")
    col2.metric("Párrafos analizados", stats["total_paragraphs"])
    col3.metric("Citas detectadas", stats["citations_found"])
    col4.metric("Puntos a corregir", len(issues))

    st.divider()

    # Pestañas: Diagnóstico vs Autocorrección
    tab_diag, tab_fix = st.tabs(["🔍 Puntos a corregir", "✨ Corrección automática"])

    with tab_diag:
        if not issues:
            st.success("¡Excelente! No se detectaron errores de formato APA 7 en el análisis automático.")
        else:
            st.subheader(f"Se encontraron {len(issues)} aspectos por mejorar")
            for idx, item in enumerate(issues, start=1):
                badge = "🔴" if item["severidad"] == "Alta" else ("🟡" if item["severidad"] == "Media" else "🔵")
                auto_tag = "✅ Auto-corregible" if item["auto_corregible"] else "✍️ Revisión manual"
                with st.expander(f"{badge} [{item['categoria']}] {item['problema']} — ({item['ubicacion']})"):
                    st.write(f"**Sugerencia APA 7:** {item['sugerencia']}")
                    st.caption(f"Severidad: {item['severidad']} | Estado: {auto_tag}")

    with tab_fix:
        st.subheader("Aplicar formato APA 7 automáticamente")
        st.write(
            "Se aplicarán las reglas marcadas en el panel izquierdo y podrás descargar "
            "una copia corregida sin modificar tu archivo original."
        )

        if st.button("🚀 Corregir documento ahora", type="primary", use_container_width=True):
            fix_options = {
                "font_name": selected_font,
                "fix_margins": opt_margins,
                "fix_font": opt_font,
                "fix_spacing": opt_spacing,
                "fix_alignment": opt_alignment,
                "fix_indent": opt_indent,
                "add_page_numbers": opt_page_num,
                "fix_references": opt_refs,
                "sort_references": opt_sort_refs,
                "fix_text_details": opt_text,
            }

            with st.spinner("Aplicando formato APA 7..."):
                corrected_bytes = fix_document(file_bytes, fix_options)

            new_filename = uploaded_file.name.replace(".docx", "_APA7.docx")
            st.success("¡Documento corregido con éxito!")
            st.download_button(
                label="⬇️ Descargar documento en formato APA 7 (.docx)",
                data=corrected_bytes,
                file_name=new_filename,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
else:
    st.info("Sube un archivo `.docx` para comenzar la revisión.")
