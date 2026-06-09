# 📝 DocToMarkdown

Aplicación web creada con **Streamlit** que convierte documentos (PDF, Word, Excel, PowerPoint y más) a formato **Markdown**.

## 🚀 Inicio rápido

```bash
# 1. Instalar dependencias
pip install -r requirements.txt

# 2. Ejecutar la app
streamlit run app.py
```

## 🧰 Formatos soportados

| Categoría        | Extensiones                                        |
| ---------------- | -------------------------------------------------- |
| Documentos       | `.pdf`, `.docx`, `.doc`, `.epub`, `.txt`, `.md`, `.rst` |
| Presentaciones   | `.pptx`, `.ppt`                                    |
| Hojas de cálculo | `.xlsx`, `.xls`, `.csv`                            |
| Web / Datos      | `.html`, `.htm`, `.xml`, `.json`, `.yaml`, `.yml`  |
| Imágenes         | `.jpg`, `.jpeg`, `.png`, `.gif`, `.bmp`, `.tiff`, `.webp` |
| Audio            | `.mp3`, `.wav`, `.ogg`, `.flac`                    |
| Archivos         | `.zip`                                             |

## 📦 Estructura del proyecto

```
docpdfamd/
├── .streamlit/
│   └── config.toml      # Tema y configuración de Streamlit
├── app.py               # Interfaz Streamlit
├── converter.py          # Clases de conversión (DocumentConverter, ConversionResult, MarkdownExporter)
├── requirements.txt
└── README.md
```

## 🏗️ Arquitectura (clases)

- **`ConversionResult`** – Dataclass que almacena el resultado de cada archivo convertido (markdown, estadísticas, errores).
- **`DocumentConverter`** – Motor de conversión que usa MarkItDown de Microsoft para transformar archivos a Markdown.
- **`MarkdownExporter`** – Genera descargas individuales o un documento Markdown combinado.

## ⚙️ Tecnologías

- [Streamlit](https://streamlit.io/) – Interfaz web
- [MarkItDown](https://github.com/microsoft/markitdown) – Conversión de documentos a Markdown (Microsoft)
