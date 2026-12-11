# Corrector de Informes UNJBG & Formato APA 7.ª Edición (v3)

Aplicación web en Python y Streamlit para auditar y corregir automáticamente **informes de laboratorio, informes académicos, monografías y ensayos** en formato `.docx` bajo las **normas de la Universidad Nacional Jorge Basadre Grohmann (UNJBG)** y **APA 7.ª edición**.

## Funcionalidades principales
- **Carátula Oficial UNJBG (borde doble solo en pág. 1):** Genera o reemplaza inteligentemente la carátula institucional con orden XML 100 % válido para Microsoft Word, encabezado universitario, escudo oficial centrado, título entre comillas, tabla invisible alineada (Docente, Estudiante(s)/Código(s), Asignatura), `TACNA - PERÚ`, año y sin número de página en la carátula.
- **Normas UNJBG + APA 7:** Configuración de hoja (A4 para UNJBG o Carta para APA 7), márgenes (3.0 cm izquierdo / 2.54 cm resto, o 2.54 cm uniforme), tipografía (`Times New Roman 12 pt` / `Arial 11 pt`), interlineado (`1.5` o `2.0`), sangrías y numeración superior derecha desde la página 2.
- **Protección real de Tablas contra cortes:** Convierte tablas flotantes a en línea, vincula títulos/subtítulos previos (`Tabla 1...`), evita la separación entre los criterios (fila de encabezado) y sus datos (`keep_with_next`), bloquea filas partidas (`cantSplit`) y activa repetición automática de criterios en páginas siguientes (`tblHeader`) respetando el esquema OOXML de Word.
- **Saltos de página obligatorios:** Detecta títulos de **Conclusiones** y **Referencias Bibliográficas** (con o sin tildes, numeración romana, arábiga, decimal `5.1.`, `CAPÍTULO`, puntos o dos puntos finales) e inserta saltos de página limpios sin afectar el Índice ni la sección de Anexos.

## Despliegue en Streamlit Community Cloud (`streamlit.io`)
1. Sube todos los archivos y la carpeta `assets/` a tu repositorio en GitHub.
2. En [share.streamlit.io](https://share.streamlit.io/), conecta tu repositorio, selecciona `app.py` y haz clic en **Deploy**.
