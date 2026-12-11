# Corrector de Informes UNJBG & Formato APA 7.ª Edición

Aplicación web desarrollada en Python y Streamlit para auditar y corregir automáticamente **informes de laboratorio, informes académicos, monografías y ensayos** en formato `.docx` bajo las **normas de informes de la Universidad Nacional Jorge Basadre Grohmann (UNJBG)** y **APA 7.ª edición**.

## Novedades y Funcionalidades
- **Carátula Oficial UNJBG Automática:** Genera o reemplaza la carátula siguiendo el modelo institucional de la UNJBG (borde doble negro en primera página, encabezado universitario, escudo oficial centrado, datos del informe, docente, estudiantes con código, asignatura, `TACNA - PERÚ` y año).
- **Normas UNJBG + APA 7.ª Edición:** Configura márgenes oficiales (3.0 cm izquierdo / 2.54 cm resto o 2.54 cm uniforme), tipografía (`Times New Roman 12 pt` o `Arial 11 pt`), interlineado (`1.5` o `2.0`), sangrías y numeración superior derecha omitida en la carátula.
- **Protección Inteligente de Tablas:** Corrige el corte de tablas al inicio (evita que la fila de criterios/encabezados quede separada de su contenido), activa repetición automática de encabezados (`tblHeader`), evita filas partidas (`cantSplit`) y mantiene unidas las tablas compactas y sus títulos.
- **Saltos de Página Normativos:** Inserta saltos de página automáticos antes de iniciar **Conclusiones** y **Referencias Bibliográficas**, además de aplicar sangría francesa y ordenamiento alfabético opcional.

## Estructura del Repositorio
```text
├── app.py                  # Interfaz web en Streamlit
├── apa_engine.py           # Motor de análisis, carátula UNJBG, tablas y formato APA 7
├── assets/
│   └── escudo_unjbg.png    # Escudo institucional UNJBG para la carátula
├── requirements.txt        # Dependencias para Streamlit Cloud
└── README.md               # Documentación
```

## Ejecución Local
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Despliegue en Streamlit Community Cloud (`streamlit.io`)
1. Sube todos los archivos (incluyendo la carpeta `assets/`) a un repositorio en GitHub.
2. Ingresa a [share.streamlit.io](https://share.streamlit.io/).
3. Selecciona tu repositorio, rama `main`, archivo principal `app.py` y haz clic en **Deploy**.
