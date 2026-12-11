# Corrector de Informes UNJBG & Formato APA 7.ª Edición (v4)

Aplicación web en Python y Streamlit para auditar y corregir automáticamente **informes de laboratorio, informes académicos, monografías y ensayos** en formato `.docx` bajo las **normas de la Universidad Nacional Jorge Basadre Grohmann (UNJBG)** y **APA 7.ª edición**.

## Novedades de la versión 4
- **Corrección inteligente de carátula existente o nueva:** Puedes corregir automáticamente la carátula que ya trae tu archivo (conservando tus datos reales) o reemplazarla con el formulario modelo UNJBG. Si tu archivo no tiene carátula, se genera automáticamente.
- **Centrado total de la carátula:** Centra todos los párrafos y celdas de la carátula, elimina tabulaciones o espacios falsos de centrado y quita sangrías accidentales.
- **Compresión matemática automática a 1 sola página:** Calcula la altura real en puntos de textos, líneas envueltas, tablas e imágenes de la carátula y ajusta progresivamente espaciados, interlineado, tamaño del escudo y fuentes para garantizar que **toda la carátula quepa en una sola hoja** sin desbordarse a la página 2.
- **Escudo oficial UNJBG garantizado siempre:** Si la carátula del documento no tiene logo, inserta automáticamente el escudo de la UNJBG. Además, el escudo está incrustado como respaldo interno en el motor (`apa_engine.py`), por lo que nunca falla aunque falte la carpeta `assets/`.
- **Normas UNJBG + APA 7 completas:** Borde doble solo en la página 1 (orden XML OOXML válido), hoja A4 o Carta, márgenes UNJBG/APA, tablas protegidas contra cortes de criterios (`keep_with_next`, `cantSplit`, `tblHeader`) y saltos de página obligatorios antes de **Conclusiones** y **Referencias Bibliográficas**.

## Despliegue en Streamlit Community Cloud (`streamlit.io`)
1. Sube todos los archivos y la carpeta `assets/` a tu repositorio en GitHub.
2. En [share.streamlit.io](https://share.streamlit.io/), conecta tu repositorio, selecciona `app.py` y haz clic en **Deploy** (o **Reboot app** si estás actualizando).
