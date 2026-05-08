"""
utils/theme.py
CSS e helpers de tema compartilhados entre todas as páginas — versão ARG.
"""

import base64
from pathlib import Path

import streamlit as st

BASE_DIR = Path(__file__).parent.parent


def aplicar_tema():
    st.markdown("""
<style>
:root {
    --green-primary:  #27AE60;
    --green-dark:     #1E8449;
    --green-light:    #E9F7EF;
    --green-mid:      #A9DFBF;
    --text-primary:   #1A1A1A;
    --text-secondary: #6B7280;
    --bg-main:        #F8FAF9;
    --bg-white:       #FFFFFF;
    --border:         #E5E7EB;
    --shadow:         0 1px 4px rgba(0,0,0,0.07);
}

html, body {
    font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif !important;
    background-color: var(--bg-main) !important;
    color: var(--text-primary) !important;
}
/* Aplicar fonte globalmente sem sobrescrever componentes externos como AgGrid */
[class*="css"]:not([class*="ag-"]) {
    font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif !important;
}

/* ── Sidebar limpa ── */
[data-testid="stSidebar"] {
    background-color: var(--bg-white) !important;
    border-right: 1px solid var(--border) !important;
}
[data-testid="stSidebar"] * { color: var(--text-primary) !important; }

/* ── Nav pages ── */
[data-testid="stSidebarNav"] {
    padding-top: 1.5rem !important;
}
[data-testid="stSidebarNav"] a {
    padding: 9px 16px !important;
    border-radius: 8px !important;
    font-size: 14px !important;
    font-weight: 500 !important;
    transition: background 0.15s !important;
    color: var(--text-primary) !important;
    text-decoration: none !important;
    display: flex !important;
    align-items: center !important;
}
[data-testid="stSidebarNav"] a:hover {
    background: var(--green-light) !important;
    color: var(--green-dark) !important;
}
[data-testid="stSidebarNav"] a[aria-current="page"] {
    background: var(--green-light) !important;
    color: var(--green-dark) !important;
    font-weight: 600 !important;
}

/* ── Oculta label padrão "Navigation" do pages ── */
[data-testid="stSidebarNav"]::before { display: none !important; }

/* ── Topo da página — header com logo ── */
.agronomia-header {
    display: flex;
    align-items: center;
    gap: 1.2rem;
    padding: 0.5rem 0 1.2rem;
    border-bottom: 1px solid var(--border);
    margin-bottom: 1.5rem;
}
.agronomia-header img {
    height: 150px;
    width: auto;
}
.agronomia-header-divider {
    width: 1px;
    height: 32px;
    background: var(--border);
}
.agronomia-header-text h1 {
    font-size: 2.4rem !important;
    font-weight: 700 !important;
    margin: 0 !important;
    line-height: 1.2 !important;
}
.agronomia-header-text p {
    font-size: 15px !important;
    color: var(--text-secondary) !important;
    margin: 2px 0 0 !important;
}

/* ── Conteúdo principal ── */
.main .block-container {
    padding: 1.5rem 2.5rem 2rem !important;
    max-width: 1400px !important;
}

/* ── Títulos ── */
h1 { font-size: 1.9rem !important; font-weight: 700 !important; }
h2 { font-size: 1.5rem !important; font-weight: 600 !important; }
h3 { font-size: 1.2rem !important; font-weight: 600 !important; }

/* ── Botão primário ── */
.stButton > button[kind="primary"] {
    background-color: var(--green-primary) !important;
    color: #fff !important;
    border: none !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 14px !important;
    padding: 0.5rem 1.2rem !important;
    transition: background 0.2s !important;
}
.stButton > button[kind="primary"]:hover { background-color: var(--green-dark) !important; }

/* ── Botão secundário ── */
.stButton > button {
    border-radius: 8px !important;
    font-weight: 500 !important;
    font-size: 14px !important;
    border: 1px solid var(--border) !important;
    transition: all 0.2s !important;
}
.stButton > button:hover {
    border-color: var(--green-primary) !important;
    color: var(--green-primary) !important;
}

/* ── Métricas ── */
[data-testid="stMetric"] {
    background: var(--bg-white) !important;
    border: 1px solid var(--border) !important;
    border-radius: 10px !important;
    padding: 1rem 1.2rem !important;
    box-shadow: var(--shadow) !important;
}
[data-testid="stMetricLabel"] { color: var(--text-secondary) !important; font-size: 13px !important; }
[data-testid="stMetricValue"] { color: var(--text-primary) !important; font-size: 1.6rem !important; font-weight: 700 !important; }

/* ── Alerts ── */
.stAlert { border-radius: 8px !important; font-size: 14px !important; }

/* ── Dataframe ── */
[data-testid="stDataFrame"] {
    border: 1px solid var(--border) !important;
    border-radius: 10px !important;
    overflow: hidden !important;
}

/* ── Expander ── */
[data-testid="stExpander"] {
    border: 1px solid var(--border) !important;
    border-radius: 10px !important;
    background: var(--bg-white) !important;
}

hr { border-color: var(--border) !important; }

/* ── AgGrid — cabeçalho escuro e ícones brancos ── */
.ag-theme-alpine .ag-header,
.ag-theme-alpine .ag-header-row,
.ag-theme-alpine .ag-header-cell,
.ag-theme-alpine .ag-header-cell-resize {
    background-color: #4A4A4A !important;
    background: #4A4A4A !important;
}
.ag-theme-alpine .ag-header-cell-text,
.ag-theme-alpine .ag-header-cell-label,
.ag-theme-alpine .ag-header-group-cell-label {
    color: #FFFFFF !important;
    font-weight: 700 !important;
    font-size: 13px !important;
}
.ag-theme-alpine .ag-icon,
.ag-theme-alpine .ag-header-icon,
.ag-theme-alpine .ag-icon-menu,
.ag-theme-alpine .ag-icon-filter,
.ag-theme-alpine .ag-icon-columns,
.ag-theme-alpine .ag-header-cell-menu-button,
.ag-theme-alpine .ag-header-cell-menu-button span {
    color: #FFFFFF !important;
    opacity: 1 !important;
    fill: #FFFFFF !important;
}
.stSpinner > div { border-top-color: var(--green-primary) !important; }

::-webkit-scrollbar { width: 6px; height: 6px; }
::-webkit-scrollbar-track { background: var(--bg-main); }
::-webkit-scrollbar-thumb { background: var(--green-mid); border-radius: 3px; }
::-webkit-scrollbar-thumb:hover { background: var(--green-primary); }
</style>
""", unsafe_allow_html=True)


def logo_base64():
    for ext in ["png", "svg", "jpg", "jpeg"]:
        path = BASE_DIR / "assets" / f"logo.{ext}"
        if path.exists():
            mime = "image/svg+xml" if ext == "svg" else f"image/{ext}"
            data = base64.b64encode(path.read_bytes()).decode()
            return f"data:{mime};base64,{data}"
    return None


def page_header(titulo: str, subtitulo: str = "", imagem: str = ""):
    """
    Renderiza o header padrão de cada página:
    [Logo ou imagem customizada] | [Título da página / subtítulo]
    """
    if imagem:
        path = BASE_DIR / "assets" / imagem
        if path.exists():
            ext = imagem.rsplit(".", 1)[-1].lower()
            mime = "image/svg+xml" if ext == "svg" else f"image/{ext}"
            data = base64.b64encode(path.read_bytes()).decode()
            src = f"data:{mime};base64,{data}"
        else:
            src = logo_base64()
    else:
        src = logo_base64()
    logo_html = (
        f'<img src="{src}" />'
        if src
        else '<span style="font-size:1.4rem;font-weight:700;color:#27AE60;">🌱</span>'
    )
    sub_html = f'<p>{subtitulo}</p>' if subtitulo else ""

    st.markdown(f"""
<div class="agronomia-header">
    {logo_html}
    <div class="agronomia-header-divider"></div>
    <div class="agronomia-header-text">
        <h1>{titulo}</h1>
        {sub_html}
    </div>
</div>
""", unsafe_allow_html=True)


# Mantém compatibilidade com chamadas antigas
def sidebar_header():
    pass


def secao_titulo(label: str, titulo: str, descricao: str = ""):
    """Bloco editorial: label em caps + título grande + descrição."""
    desc_html = (
        f'<p style="font-size:16px;color:#6B7280;margin:6px 0 0;line-height:1.6;">{descricao}</p>'
        if descricao else ""
    )
    st.markdown(f"""
<div style="margin: 1.5rem 0 1rem;">
    <p style="font-size:13px;font-weight:600;color:#6B7280;text-transform:uppercase;
              letter-spacing:0.05em;margin:0 0 6px;">{label}</p>
    <h2 style="font-size:2.0rem;font-weight:700;color:#1A1A1A;margin:0;line-height:1.2;">{titulo}</h2>
    {desc_html}
</div>
""", unsafe_allow_html=True)


def caption_dark(texto: str, margem_top: str = "0", margem_bottom: str = "8px"):
    """
    Substituto de st.caption() com cor escura legível.
    Aceita markdown simples (**bold**, *itálico*) — convertido para HTML.

    Args:
        texto: texto do caption (pode conter **bold** e *itálico*)
        margem_top / margem_bottom: ajuste de espaçamento (ex: "8px", "1rem")
    """
    import re
    # Conversão básica de markdown para HTML
    html = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", texto)
    html = re.sub(r"\*(.+?)\*", r"<em>\1</em>", html)
    st.markdown(
        f'<p style="font-size:14px;color:#374151;line-height:1.6;'
        f'margin:{margem_top} 0 {margem_bottom};">{html}</p>',
        unsafe_allow_html=True,
    )


def filtro_busca(
    label: str,
    icone: str,
    opcoes: list,
    default: list | None = None,
    key: str = "",
    placeholder: str = "Escriba para filtrar...",
    busca_label: str = "Buscar",
    limpar_label: str = "Limpiar selección",
    expanded: bool = False,
) -> list:
    """
    Filtro com busca + checkboxes — replica o padrão visual do painel BR.

    Args:
        label: rótulo do expander (ex.: "Cultivar")
        icone: emoji que aparece antes do label (ex.: "🌱")
        opcoes: lista de opções selecionáveis
        default: lista de opções pré-selecionadas (default: [])
        key: prefixo único para session_state (obrigatório)
        placeholder: texto do campo de busca
        busca_label: rótulo do campo de busca
        limpar_label: texto do botão limpar
        expanded: se True, abre o expander por padrão

    Returns:
        Lista de opções selecionadas pelo usuário.
    """
    if not key:
        raise ValueError("filtro_busca() requer 'key' único.")

    # Inicializa state
    sel_key  = f"{key}_sel"
    busca_key = f"{key}_busca"

    if sel_key not in st.session_state:
        st.session_state[sel_key] = list(default) if default else []
    if busca_key not in st.session_state:
        st.session_state[busca_key] = ""

    # Container expansível na sidebar
    with st.expander(f"{icone} {label}", expanded=expanded):
        # Caso especial: sem opções disponíveis (ex: filtro acima zerou tudo)
        if not opcoes:
            st.caption("⚠️ Sin opciones disponibles. Ajuste los filtros anteriores.")
            return []

        # Campo de busca
        st.markdown(
            f'<p style="font-size:12px;font-weight:500;color:#374151;margin:0 0 4px;">'
            f'🔍 {busca_label}</p>',
            unsafe_allow_html=True,
        )
        termo = st.text_input(
            label="busca",
            value=st.session_state[busca_key],
            placeholder=placeholder,
            key=busca_key,
            label_visibility="collapsed",
        )

        # Botão limpar (limpa apenas seleção, não busca)
        if st.button(f"🗑️ {limpar_label}", key=f"{key}_limpar",
                     use_container_width=True):
            st.session_state[sel_key] = []
            st.rerun()

        # Filtrar opções pelo termo de busca
        if termo:
            termo_l = termo.lower()
            opcoes_filtradas = [o for o in opcoes if termo_l in str(o).lower()]
        else:
            opcoes_filtradas = list(opcoes)

        # Renderizar checkboxes
        novos_selecionados = []
        # Mantém selecionados que estavam fora da busca atual (não some o que já marcou)
        fora_da_busca = [s for s in st.session_state[sel_key] if s not in opcoes_filtradas]
        novos_selecionados.extend(fora_da_busca)

        for opcao in opcoes_filtradas:
            cb_key = f"{key}_cb_{opcao}"
            ja_selecionado = opcao in st.session_state[sel_key]
            marcado = st.checkbox(str(opcao), value=ja_selecionado, key=cb_key)
            if marcado:
                novos_selecionados.append(opcao)

        st.session_state[sel_key] = novos_selecionados

    return st.session_state[sel_key]

