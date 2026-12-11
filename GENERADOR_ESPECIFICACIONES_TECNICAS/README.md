# Generador de Especificaciones Técnicas de Actividades de Intervención Inmediata (AII)

**Programa Llamkasun Perú — Ministerio de Trabajo y Promoción del Empleo**

Aplicación web en Python y Streamlit para identificar partidas presupuestales a partir de presupuestos en Excel (`.xlsx`, `.xls`) o PDF (digital o escaneado con OCR), validarlas contra el catálogo maestro `PARTIDAS AII.xls`, calcular porcentajes de coincidencia (`RapidFuzz`), permitir selección manual de alternativas y generar automáticamente el documento Word (`.docx`) y el reporte Excel de control (`CONTROL_PARTIDAS`).

## Estructura del proyecto

```text
GENERADOR_ESPECIFICACIONES_TECNICAS/
├── app.py                              # Aplicación principal Streamlit
├── requirements.txt                    # Dependencias Python
├── packages.txt                        # Dependencias del sistema para OCR en Streamlit Cloud
├── .gitignore
├── .streamlit/
│   └── config.toml                     # Tema institucional claro
├── assets/
│   ├── logo_mtpe.png                   # Logotipo MTPE
│   └── logo_llamkasun.png              # Logotipo Llamkasun Perú
├── banco/
│   ├── Especificaciones_tecnicas3.docx # Banco permanente de especificaciones técnicas
│   └── PARTIDAS AII.xls                # Catálogo maestro permanente de partidas AII
├── modulos/
│   ├── __init__.py
│   ├── lector_word.py                  # Lectura del banco Word
│   ├── lector_catalogo.py              # Lectura del catálogo PARTIDAS AII
│   ├── lector_excel.py                 # Lectura de presupuestos Excel (.xlsx / .xls)
│   ├── lector_pdf.py                   # Lectura de PDF digital y escaneado (OCR)
│   ├── identificador_partidas.py       # Clasificación jerárquica (títulos, subtítulos, partidas)
│   ├── comparador.py                   # Motor RapidFuzz, top-3 alternativas y selección manual
│   ├── generador_word.py               # Generación y validación del documento Word
│   └── generador_control.py            # Generación del reporte Excel de control
├── pruebas/
│   ├── test_suite.py                   # Batería de pruebas integrales
│   ├── presupuesto_prueba.xlsx
│   ├── presupuesto_digital.pdf
│   └── presupuesto_escaneado.pdf
└── salidas/                            # Carpeta de salida local (ignorada en Git)
```

## Instalación y ejecución local

1. Crear y activar un entorno virtual (opcional, recomendado):
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```
2. Instalar dependencias:
   ```powershell
   pip install -r requirements.txt
   ```
3. Ejecutar la aplicación:
   ```powershell
   streamlit run app.py
   ```
4. Ejecutar pruebas automatizadas:
   ```powershell
   python pruebas/test_suite.py
   ```

## Despliegue en Streamlit Community Cloud

1. Subir la carpeta `GENERADOR_ESPECIFICACIONES_TECNICAS` a un repositorio en GitHub.
2. En Streamlit Community Cloud, seleccionar:
   - **Main file path:** `app.py` (o `GENERADOR_ESPECIFICACIONES_TECNICAS/app.py` si se sube desde la carpeta padre).
3. Streamlit Cloud instalará automáticamente `requirements.txt` y `packages.txt` (`tesseract-ocr` y `tesseract-ocr-spa`).
