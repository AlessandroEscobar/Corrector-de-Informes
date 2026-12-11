# Corrector de Formato APA 7.ª Edición

Aplicación web desarrollada en Python y Streamlit para auditar y corregir automáticamente informes, monografías y ensayos en formato `.docx` según las normas APA 7.

## Funcionalidades
- **Diagnóstico automático:** detecta errores de márgenes, papel, tipografía, interlineado, sangría, alineación, citas (`et al.`) y sección de referencias.
- **Autocorrección en un clic:** aplica formato APA 7 (márgenes de 2.54 cm, papel Carta, interlineado doble, sangría de 1.27 cm, numeración superior derecha, títulos Niveles 1-3 y sangría francesa en referencias).
- **Descarga directa:** genera un nuevo archivo `_APA7.docx` listo para entregar.

## Ejecución local
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Despliegue en Streamlit Community Cloud
1. Sube estos archivos a un repositorio en GitHub.
2. Ingresa a [share.streamlit.io](https://share.streamlit.io/).
3. Conecta tu repositorio, selecciona `app.py` como archivo principal y haz clic en **Deploy**.
