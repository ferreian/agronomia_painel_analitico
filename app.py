"""
app.py — Panel Analítico Stine Argentina · Home
"""
import base64
from pathlib import Path
import streamlit as st
from utils.theme import aplicar_tema, page_header

st.set_page_config(
    page_title="Panel Stine ARG",
    page_icon="🌱",
    layout="wide",
    initial_sidebar_state="expanded",
)

aplicar_tema()
st.markdown("<style>.agronomia-header img { height: 60px !important; }</style>", unsafe_allow_html=True)
page_header("Panel Analítico", "Stine Argentina")

BASE_DIR = Path(__file__).parent

# ── Bandera AR como imagen embebida ──────────────────────────────────────────
_bandera_path = BASE_DIR / "assets" / "bandera_ar.png"
if _bandera_path.exists():
    _b64 = base64.b64encode(_bandera_path.read_bytes()).decode()
    bandera_html = (
        f'<img src="data:image/png;base64,{_b64}" '
        f'style="height:14px;vertical-align:middle;margin-right:6px;'
        f'border:1px solid #E5E7EB;border-radius:2px;" alt="AR">'
    )
else:
    bandera_html = ""

# ── Layout: intro + imagen | cards ───────────────────────────────────────────
col_esq, col_dir = st.columns([2, 3], gap="large")

with col_esq:
    st.markdown(f"""
<div style="margin-top: 1rem;">
    <p style="font-size:15px; color:#1A1A1A; line-height:1.8;">
        Panel multicampaña de análisis de cultivares —
        productividad, comparaciones directas entre materiales
        y diagnóstico de la base de ensayos.
    </p>
    <p style="font-size:13px; color:#6B7280; line-height:1.6; margin-top: 0.5rem;">
        {bandera_html}Agronomía · Stine Argentina
    </p>
    <p style="font-size:14px; color:#374151; line-height:1.8; margin-top: 0.8rem;">
        Comience por el <strong>Diagnóstico</strong> para confirmar
        el estado de los datos antes de usar los análisis.
    </p>
</div>
""", unsafe_allow_html=True)
    img_path = BASE_DIR / "assets" / "App development-amico.png"
    if img_path.exists():
        st.image(str(img_path), use_container_width=True)

# ── Tarjetas de navegación ────────────────────────────────────────────────────
PAGINAS = [
    {
        "icone": "🔄",
        "titulo": "Diagnóstico",
        "subtitulo": "Estado de los datos",
        "descricao": "Verifique la carga de las 3 campañas, identifique inconsistencias y confirme que los datos están listos antes de usar los análisis.",
        "tags": ["Campañas", "Integridad", "Pre-análisis"],
    },
    {
        "icone": "📊",
        "titulo": "Análisis Conjunto",
        "subtitulo": "Productividad por cultivar",
        "descricao": "Compare qq/ha entre cultivares con LSD estadístico, análisis de estabilidad, índice de confianza y ranking general por campaña y región.",
        "tags": ["qq/ha", "LSD", "Estabilidad", "Ranking"],
    },
    {
        "icone": "⚔️",
        "titulo": "Head-to-Head",
        "subtitulo": "Confrontación directa entre materiales",
        "descricao": "Tabla de clasificación de un cultivar contra todos los rivales. Analice victorias, empates y derrotas localidad por localidad con donut y barras.",
        "tags": ["H2H", "Victorias", "Confrontación", "Localidad"],
    },
]

with col_dir:
    st.markdown("""
<div style="margin: 0.2rem 0 1rem;">
    <p style="font-size:12px;font-weight:600;color:#6B7280;text-transform:uppercase;
              letter-spacing:0.07em;margin:0 0 4px;">Páginas del Panel</p>
    <h2 style="font-size:1.4rem;font-weight:700;color:#1A1A1A;margin:0;">
        ¿Qué desea analizar hoy?
    </h2>
</div>
""", unsafe_allow_html=True)

    # Renderizar em grid 2 colunas dentro da coluna direita
    _linhas = [PAGINAS[i:i+2] for i in range(0, len(PAGINAS), 2)]

    for _linha in _linhas:
        _cols = st.columns(2, gap="small")
        for _ci, _pg in enumerate(_linha):
            with _cols[_ci]:
                _tags_html = "".join([
                    f'<span style="display:inline-block;background:#E9F7EF;color:#1E8449;'
                    f'font-size:10px;font-weight:600;padding:2px 8px;border-radius:20px;'
                    f'margin:2px 2px 0 0;">{t}</span>'
                    for t in _pg["tags"]
                ])
                st.markdown(f"""
<div style="border:1px solid #E5E7EB;border-radius:12px;padding:14px;
            background:#FFFFFF;min-height:180px;
            box-shadow:0 1px 4px rgba(0,0,0,0.06);">
  <div style="font-size:22px;margin-bottom:6px;">{_pg['icone']}</div>
  <p style="font-size:14px;font-weight:700;color:#1A1A1A;margin:0 0 2px;">{_pg['titulo']}</p>
  <p style="font-size:11px;color:#6B7280;margin:0 0 8px;font-weight:500;">{_pg['subtitulo']}</p>
  <p style="font-size:12px;color:#374151;line-height:1.5;margin:0 0 10px;">{_pg['descricao']}</p>
  <div>{_tags_html}</div>
</div>
""", unsafe_allow_html=True)
                st.markdown("<div style='margin-bottom:6px;'></div>", unsafe_allow_html=True)

st.divider()
st.markdown(
    '<p style="font-size:13px;color:#374151;text-align:center;">Panel Analítico · Stine Argentina · '
    'Desarrollado por <a href="https://www.linkedin.com/in/eng-agro-andre-ferreira/" '
    'target="_blank" style="color:#27AE60;text-decoration:none;">Andre Ferreira</a></p>',
    unsafe_allow_html=True,
)
