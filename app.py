"""
app.py – Interfaz Streamlit para convertir documentos a Markdown.
Ejecutar con:  streamlit run app.py
"""

from __future__ import annotations

import streamlit as st

from converter import ConversionResult, DocumentConverter, MarkdownExporter

# ────────────────────────────────────────────────────────
#  Configuración de página
# ────────────────────────────────────────────────────────
st.set_page_config(
    page_title="DocToMarkdown – Convierte documentos a Markdown",
    page_icon="📝",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ────────────────────────────────────────────────────────
#  CSS personalizado
# ────────────────────────────────────────────────────────
st.markdown(
    """
<style>
/* ── Google Font ── */
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');

html, body, [class*="css"] {
    font-family: 'Inter', sans-serif;
}

/* ── Hero header ── */
.hero {
    text-align: center;
    padding: 2.5rem 1rem 1.5rem;
}
.hero h1 {
    font-size: 2.8rem;
    font-weight: 800;
    background: linear-gradient(135deg, #7C3AED 0%, #EC4899 50%, #F59E0B 100%);
    -webkit-background-clip: text;
    -webkit-text-fill-color: transparent;
    margin-bottom: .25rem;
}
.hero p {
    font-size: 1.1rem;
    color: #94A3B8;
    max-width: 600px;
    margin: 0 auto;
}

/* ── Cards ── */
.stat-card {
    background: linear-gradient(135deg, #1E293B 0%, #334155 100%);
    border: 1px solid #334155;
    border-radius: 16px;
    padding: 1.25rem 1.5rem;
    text-align: center;
    transition: transform .2s, box-shadow .2s;
}
.stat-card:hover {
    transform: translateY(-3px);
    box-shadow: 0 8px 24px rgba(124,58,237,.25);
}
.stat-card .number {
    font-size: 2rem;
    font-weight: 700;
    color: #7C3AED;
}
.stat-card .label {
    font-size: .85rem;
    color: #94A3B8;
    margin-top: .25rem;
}

/* ── Result card ── */
.result-header {
    display: flex;
    align-items: center;
    gap: .75rem;
    padding: .75rem 1rem;
    border-radius: 12px;
    margin-bottom: .5rem;
}
.result-header.success {
    background: linear-gradient(135deg, rgba(16,185,129,.15) 0%, rgba(16,185,129,.05) 100%);
    border-left: 4px solid #10B981;
}
.result-header.error {
    background: linear-gradient(135deg, rgba(239,68,68,.15) 0%, rgba(239,68,68,.05) 100%);
    border-left: 4px solid #EF4444;
}

/* ── Badges ── */
.badge {
    display: inline-block;
    padding: .2rem .65rem;
    border-radius: 999px;
    font-size: .75rem;
    font-weight: 600;
}
.badge-success { background: #065F46; color: #6EE7B7; }
.badge-error   { background: #7F1D1D; color: #FCA5A5; }
.badge-info    { background: #1E3A5F; color: #7DD3FC; }

/* ── Sidebar ── */
section[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0F172A 0%, #1E293B 100%);
}

/* ── Uploader area tweak ── */
[data-testid="stFileUploader"] > div:first-child {
    border: 2px dashed #334155 !important;
    border-radius: 16px !important;
    transition: border-color .2s;
}
[data-testid="stFileUploader"] > div:first-child:hover {
    border-color: #7C3AED !important;
}

/* ── Footer ── */
.footer {
    text-align: center;
    padding: 2rem 0 1rem;
    color: #475569;
    font-size: .8rem;
}
</style>
""",
    unsafe_allow_html=True,
)


# ────────────────────────────────────────────────────────
#  State helpers
# ────────────────────────────────────────────────────────
def _init_state() -> None:
    if "results" not in st.session_state:
        st.session_state.results: list[ConversionResult] = []


_init_state()
converter = DocumentConverter()


# ────────────────────────────────────────────────────────
#  Sidebar – formatos soportados
# ────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("## 🧰 Formatos soportados")

    format_groups = {
        "📄 Documentos": [".pdf", ".docx", ".doc", ".epub", ".txt", ".md", ".rst"],
        "📊 Presentaciones": [".pptx", ".ppt"],
        "📈 Hojas de cálculo": [".xlsx", ".xls", ".csv"],
        "🌐 Web / Datos": [".html", ".htm", ".xml", ".json", ".yaml", ".yml"],
        "🖼️ Imágenes": [".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tiff", ".webp"],
        "🎵 Audio": [".mp3", ".wav", ".ogg", ".flac"],
        "📦 Archivos": [".zip"],
    }

    for group_name, exts in format_groups.items():
        with st.expander(group_name, expanded=False):
            st.code(", ".join(exts), language=None)

    st.divider()
    st.markdown(
        """
        <div style='text-align:center;color:#64748B;font-size:.8rem;'>
            Powered by <strong>MarkItDown</strong> de Microsoft
        </div>
        """,
        unsafe_allow_html=True,
    )


# ────────────────────────────────────────────────────────
#  Hero
# ────────────────────────────────────────────────────────
st.markdown(
    """
<div class="hero">
    <h1>📝 DocToMarkdown</h1>
    <p>Convierte tus documentos PDF, Word, Excel, PowerPoint y más a formato Markdown en segundos.</p>
</div>
""",
    unsafe_allow_html=True,
)


# ────────────────────────────────────────────────────────
#  Uploader
# ────────────────────────────────────────────────────────
uploaded_files = st.file_uploader(
    "Arrastra o selecciona tus archivos",
    accept_multiple_files=True,
    type=[ext.lstrip(".") for ext in DocumentConverter.SUPPORTED_EXTENSIONS],
    help="Puedes subir uno o varios archivos a la vez.",
)


# ────────────────────────────────────────────────────────
#  Botón de conversión
# ────────────────────────────────────────────────────────
col_btn_left, col_btn_center, col_btn_right = st.columns([1, 2, 1])
with col_btn_center:
    convert_clicked = st.button(
        "🚀 Convertir a Markdown",
        use_container_width=True,
        type="primary",
        disabled=not uploaded_files,
    )


# ────────────────────────────────────────────────────────
#  Conversión
# ────────────────────────────────────────────────────────
if convert_clicked and uploaded_files:
    results: list[ConversionResult] = []

    progress = st.progress(0, text="Iniciando conversión…")
    total = len(uploaded_files)

    for idx, uf in enumerate(uploaded_files):
        progress.progress(
            (idx) / total,
            text=f"Convirtiendo **{uf.name}** ({idx + 1}/{total})…",
        )
        result = converter.convert_file(uf, uf.name)
        results.append(result)

    progress.progress(1.0, text="✅ ¡Conversión completada!")
    st.session_state.results = results


# ────────────────────────────────────────────────────────
#  Resultados
# ────────────────────────────────────────────────────────
results: list[ConversionResult] = st.session_state.results

if results:
    st.divider()

    # ── Stats ────
    total = len(results)
    ok = sum(1 for r in results if r.success)
    fail = total - ok
    total_words = sum(r.word_count for r in results)
    total_chars = sum(r.char_count for r in results)

    cols = st.columns(4)
    stats = [
        ("📁", str(total), "Archivos"),
        ("✅", str(ok), "Exitosos"),
        ("❌", str(fail), "Errores"),
        ("📝", f"{total_words:,}", "Palabras"),
    ]
    for col, (icon, number, label) in zip(cols, stats):
        col.markdown(
            f"""
<div class="stat-card">
    <div style="font-size:1.5rem;">{icon}</div>
    <div class="number">{number}</div>
    <div class="label">{label}</div>
</div>
""",
            unsafe_allow_html=True,
        )

    st.markdown("")  # spacer

    # ── Botón para descargar todo combinado ──
    if ok > 1:
        merged_md = MarkdownExporter.merged(results)
        st.download_button(
            label="⬇️ Descargar todo combinado (.md)",
            data=merged_md,
            file_name="documentos_combinados.md",
            mime="text/markdown",
            use_container_width=True,
        )

    # ── Detalle por archivo ──
    for r in results:
        status_class = "success" if r.success else "error"
        badge_class = "badge-success" if r.success else "badge-error"
        badge_text = "Convertido" if r.success else "Error"

        st.markdown(
            f"""
<div class="result-header {status_class}">
    <span class="badge {badge_class}">{badge_text}</span>
    <strong>{r.filename}</strong>
</div>
""",
            unsafe_allow_html=True,
        )

        if r.success:
            with st.expander(f"📄 Ver Markdown – {r.filename}", expanded=len(results) == 1):
                # Tabs: vista previa y código fuente
                tab_preview, tab_source = st.tabs(["👁️ Vista previa", "📋 Código fuente"])
                with tab_preview:
                    st.markdown(r.markdown)
                with tab_source:
                    st.code(r.markdown, language="markdown", line_numbers=True)

                # Meta-info
                info_cols = st.columns(3)
                info_cols[0].markdown(
                    f'<span class="badge badge-info">📝 {r.word_count:,} palabras</span>',
                    unsafe_allow_html=True,
                )
                info_cols[1].markdown(
                    f'<span class="badge badge-info">🔤 {r.char_count:,} caracteres</span>',
                    unsafe_allow_html=True,
                )
                info_cols[2].markdown(
                    f'<span class="badge badge-info">📏 {r.line_count:,} líneas</span>',
                    unsafe_allow_html=True,
                )

                # Descarga individual
                md_output = MarkdownExporter.single(r)
                base_name = r.filename.rsplit(".", 1)[0]
                st.download_button(
                    label=f"⬇️ Descargar {base_name}.md",
                    data=md_output,
                    file_name=f"{base_name}.md",
                    mime="text/markdown",
                    key=f"dl_{r.filename}",
                    use_container_width=True,
                )
        else:
            st.error(f"**Error:** {r.error_message}")


# ────────────────────────────────────────────────────────
#  Footer
# ────────────────────────────────────────────────────────
st.markdown(
    """
<div class="footer">
    Hecho con ❤️ usando Streamlit & MarkItDown &nbsp;·&nbsp; Sube cualquier documento y obtén Markdown al instante.
</div>
""",
    unsafe_allow_html=True,
)
