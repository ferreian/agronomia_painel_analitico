"""
pages/3_H2H.py — Head-to-Head · Stine Argentina

Tres modos en pestañas:
  · Tab 1 — Tabla de Clasificación: Producto 1 vs todos los adversarios disponibles
  · Tab 2 — Análisis por Localidad: par específico (Prod1 × Prod2), tarjetas + dona + mapa + barras
  · Tab 3 — Desvíos por Ambiente: scatter del desvío de cada cultivar en relación a la media de la localidad

Adaptado del panel BR para ARG:
  - Producto 1 = STINE (prefijo "ST")
  - Métrica = qq/ha (con conversión a kg/ha = qq*100)
  - Llave de la localidad = "localidad"
  - Filtros consistentes con la página de Análisis Conjunto
"""

import io
from datetime import date

import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go_plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from utils.theme  import aplicar_tema, page_header, secao_titulo, caption_dark, filtro_busca
from utils.loader import carregar_base
from st_aggrid import AgGrid, GridOptionsBuilder, GridUpdateMode, JsCode

st.set_page_config(
    page_title="H2H · Stine ARG",
    page_icon="⚔️",
    layout="wide",
    initial_sidebar_state="expanded",
)

aplicar_tema()

# ─────────────────────────────────────────────────────────────────────────────
# Constantes
# ─────────────────────────────────────────────────────────────────────────────
EMPATE_MARGEM = 1.0   # ± qq/ha — margen para considerar empate

COR_VITORIA = "#27AE60"
COR_EMPATE  = "#FFFF00"
COR_DERROTA = "#FF0000"


def _empresa_de(genotipo) -> str:
    """Extrae la empresa por el prefijo del código del cultivar."""
    if not isinstance(genotipo, str):
        return ""
    g = genotipo.strip().upper()
    # 3 letras primero (más específicas), luego 2 letras
    for pref in ["AFA", "BRV", "BAS", "ACA", "EXP", "ARO", "DUO", "EQS", "HRS", "NEO",
                 "ADV", "PZP", "PZW", "PWU", "VYH", "VIP", "BMX"]:
        if g.startswith(pref):
            return pref
    for pref in ["ST", "DK", "NK", "LT", "IS", "NS", "SP", "DK", "NX", "LG", "PZ", "BR", "P "]:
        if g.startswith(pref):
            return pref.strip()
    return "Otros"


def classificar_h2h(pct: float) -> tuple:
    """Retorna (label, cor_fundo_hex) por % de victorias."""
    if pd.isna(pct):
        return "—", "#F3F4F6"
    if pct <= 45:
        return "Restringido",       "#FF0000"
    elif pct <= 55:
        return "Competitivo",       "#FFFF00"
    elif pct <= 75:
        return "Superior",          "#87CEFF"
    else:
        return "Alta Performance",  "#90EE90"


# Texto por clase (Restringido = blanco, demás = negro)
COR_TEXTO_CLASSE = {
    "Alta Performance": "#1A1A1A",
    "Superior":         "#1A1A1A",
    "Competitivo":      "#1A1A1A",
    "Restringido":      "#FFFFFF",
    "—":                "#6B7280",
}


# ─────────────────────────────────────────────────────────────────────────────
# Helper Excel — con colores de la clasificación iguales al panel
# ─────────────────────────────────────────────────────────────────────────────
def to_excel(df: pd.DataFrame) -> bytes:
    buf  = io.BytesIO()
    wb   = openpyxl.Workbook()
    ws   = wb.active

    df = df.reset_index(drop=True)
    df = df.loc[
        :,
        ~df.columns.str.startswith("_") & ~df.columns.str.startswith("::") &
        (df.columns != "_selectedRowNodeInfo")
    ].copy()

    thin = Side(style="thin", color="CCCCCC")
    brd  = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Cabecera
    for ci, col in enumerate(df.columns, 1):
        c = ws.cell(row=1, column=ci, value=str(col))
        c.font      = Font(bold=True, name="Arial", size=10, color="FFFFFF")
        c.fill      = PatternFill("solid", start_color="4A4A4A")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = brd
        ws.column_dimensions[openpyxl.utils.get_column_letter(ci)].width = max(14, len(str(col)) + 4)
    ws.row_dimensions[1].height = 28

    COR_FUNDO_XL = {
        "Alta Performance": "90EE90",
        "Superior":         "87CEFF",
        "Competitivo":      "FFFF00",
        "Restringido":      "FF0000",
        "—":                "F3F4F6",
    }
    COR_FONTE_XL = {
        "Alta Performance": "1A1A1A",
        "Superior":         "1A1A1A",
        "Competitivo":      "1A1A1A",
        "Restringido":      "FFFFFF",
        "—":                "6B7280",
    }

    col_classe_idx = None
    if "Clase" in df.columns:
        col_classe_idx = df.columns.tolist().index("Clase")

    for ri, row_data in enumerate(df.itertuples(index=False), start=2):
        classe_val = "—"
        if col_classe_idx is not None:
            classe_val = str(row_data[col_classe_idx]) if row_data[col_classe_idx] is not None else "—"
        bg_classe = COR_FUNDO_XL.get(classe_val, "FFFFFF")
        fg_classe = COR_FONTE_XL.get(classe_val, "1A1A1A")

        for ci, val in enumerate(row_data, 1):
            try:
                val = None if (val is None or (isinstance(val, float) and np.isnan(val))) else val
            except (TypeError, ValueError):
                pass
            c = ws.cell(row=ri, column=ci, value=val)
            if col_classe_idx is not None and ci == col_classe_idx + 1:
                c.font = Font(name="Arial", size=10, color=fg_classe, bold=True)
                c.fill = PatternFill("solid", start_color=bg_classe)
            else:
                c.font = Font(name="Arial", size=10, color="1A1A1A")
                c.fill = PatternFill("solid", start_color="FFFFFF")
            c.alignment = Alignment(horizontal="left" if ci == 1 else "center", vertical="center")
            c.border    = brd

    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# Helper AgGrid con columna Clase coloreada
# ─────────────────────────────────────────────────────────────────────────────
def ag_table_h2h(df: pd.DataFrame, height: int = 480):
    classe_style = JsCode("""
    function(params) {
        const v = params.value;
        if (v === 'Alta Performance') return {
            'backgroundColor': '#90EE90', 'color': '#1A1A1A',
            'fontWeight': '700', 'textAlign': 'center'
        };
        if (v === 'Superior') return {
            'backgroundColor': '#87CEFF', 'color': '#1A1A1A',
            'fontWeight': '700', 'textAlign': 'center'
        };
        if (v === 'Competitivo') return {
            'backgroundColor': '#FFFF00', 'color': '#1A1A1A',
            'fontWeight': '700', 'textAlign': 'center'
        };
        if (v === 'Restringido') return {
            'backgroundColor': '#FF0000', 'color': '#FFFFFF',
            'fontWeight': '700', 'textAlign': 'center'
        };
        return {};
    }
    """)

    gb = GridOptionsBuilder.from_dataframe(df)
    gb.configure_default_column(
        resizable=True, sortable=True, filter=True,
        suppressMenu=False,
        menuTabs=["generalMenuTab", "filterMenuTab", "columnsMenuTab"],
        cellStyle={"fontSize": "13px", "color": "#000000",
                   "fontFamily": "Helvetica Neue, sans-serif"},
    )
    if "Clase" in df.columns:
        gb.configure_column("Clase", cellStyle=classe_style, minWidth=140)
    gb.configure_grid_options(
        headerHeight=36, rowHeight=32, domLayout="normal",
        suppressMenuHide=True, suppressColumnVirtualisation=True,
        suppressContextMenu=False, enableRangeSelection=True,
    )
    go = gb.build()
    go["defaultColDef"]["headerClass"] = "ag-header-black"
    go["onFirstDataRendered"] = JsCode(
        "function(params) { params.api.sizeColumnsToFit(); }"
    )
    AgGrid(
        df, gridOptions=go, height=height,
        update_mode=GridUpdateMode.NO_UPDATE,
        fit_columns_on_grid_load=False,
        columns_auto_size_mode=2,
        allow_unsafe_jscode=True,
        enable_enterprise_modules=True,
        custom_css={
            ".ag-header":                       {"background-color": "#4A4A4A !important"},
            ".ag-header-row":                   {"background-color": "#4A4A4A !important"},
            ".ag-header-cell":                  {"background-color": "#4A4A4A !important"},
            ".ag-header-cell-label":            {"color": "#FFFFFF !important", "font-weight": "700"},
            ".ag-header-cell-text":             {"color": "#FFFFFF !important", "font-size": "13px !important", "font-weight": "700 !important"},
            ".ag-icon":                         {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-header-icon":                  {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-header-cell-menu-button":      {"opacity": "1 !important", "visibility": "visible !important"},
            ".ag-header-cell-menu-button span": {"color": "#FFFFFF !important"},
            ".ag-icon-menu":                    {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-icon-filter":                  {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-cell":                         {"font-size": "13px !important"},
            ".ag-row":                          {"font-size": "13px !important"},
        },
        theme="streamlit",
        use_container_width=True,
    )


# ─────────────────────────────────────────────────────────────────────────────
# Carga de datos (cacheado)
# ─────────────────────────────────────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def carregar_dados() -> pd.DataFrame:
    res = carregar_base()
    if not res.get("ok") or res.get("df") is None:
        return pd.DataFrame()
    df = res["df"].copy()
    # Asegura tipos numéricos
    for col in ["rendimiento", "humedad", "densidad", "latitud", "longitud"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    # kg/ha derivado
    if "rendimiento" in df.columns:
        df["kg_ha"] = df["rendimiento"] * 100
    # Empresa derivada
    df["empresa"] = df["genotipo"].apply(_empresa_de)
    df["es_stine"] = df["empresa"] == "ST"
    return df


with st.spinner("Cargando datos..."):
    df_raw = carregar_dados()

if df_raw.empty:
    st.error("❌ No hay datos disponibles. Revise la página de Diagnóstico.")
    st.stop()

# ─────────────────────────────────────────────────────────────────────────────
# Header
# ─────────────────────────────────────────────────────────────────────────────
page_header(
    "Head-to-Head",
    "Compare cultivares directamente en las localidades donde ambos fueron evaluados simultáneamente.",
)

# ─────────────────────────────────────────────────────────────────────────────
# Sidebar — filtros encadenados (mismo estándar de la página de Análisis Conjunto)
# ─────────────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown(
        '<p style="font-size:11px;font-weight:600;color:#6B7280;text-transform:uppercase;'
        'letter-spacing:0.05em;padding: 0.5rem;">Filtros</p>',
        unsafe_allow_html=True,
    )

    if st.button("🔄 Limpiar filtros", use_container_width=True, key="h2h_limpar"):
        for key in list(st.session_state.keys()):
            if key.startswith("h2h_"):
                del st.session_state[key]
        st.rerun()

    df = df_raw.copy()

    # 1) Campaña
    campanhas_disp = sorted(df["ano"].dropna().unique().tolist()) if "ano" in df.columns else []
    camp_default   = campanhas_disp[-1:] if campanhas_disp else []
    campanhas_sel  = filtro_busca(
        label="Campaña", icone="📅",
        opcoes=campanhas_disp, default=camp_default,
        key="h2h_campanha",
        placeholder="Buscar campaña...", busca_label="Buscar campaña",
    )
    if campanhas_sel:
        df = df[df["ano"].isin(campanhas_sel)]

    # 2) Macroregión
    if "macroregion" in df.columns:
        macros_disp = sorted(df["macroregion"].dropna().unique().tolist())
        macros_sel  = filtro_busca(
            label="Macroregión", icone="🗺️",
            opcoes=macros_disp, default=[],
            key="h2h_macroregion",
            placeholder="Buscar macroregión...", busca_label="Buscar macroregión",
        )
        if macros_sel:
            df = df[df["macroregion"].isin(macros_sel)]

    # 3) Región
    if "region" in df.columns:
        regions_disp = sorted(df["region"].dropna().unique().tolist())
        regions_sel  = filtro_busca(
            label="Región", icone="📍",
            opcoes=regions_disp, default=[],
            key="h2h_region",
            placeholder="Buscar región...", busca_label="Buscar región",
        )
        if regions_sel:
            df = df[df["region"].isin(regions_sel)]

    # 4) Localidad
    locs_disp = sorted(df["localidad"].dropna().unique().tolist()) if "localidad" in df.columns else []
    locs_sel  = filtro_busca(
        label="Localidad", icone="🏘️",
        opcoes=locs_disp, default=[],
        key="h2h_localidad",
        placeholder="Buscar localidad...", busca_label="Buscar localidad",
    )
    if locs_sel:
        df = df[df["localidad"].isin(locs_sel)]

    # 5) Tipo de Ensayo
    if "Ensayo" in df.columns:
        df["_tipo_ensayo"] = df["Ensayo"].astype(str).str.extract(r"^([A-Za-z]+)", expand=False)
        tipos_disp = sorted(df["_tipo_ensayo"].dropna().unique().tolist())
        tipos_sel  = filtro_busca(
            label="Tipo de Ensayo", icone="🏷️",
            opcoes=tipos_disp, default=[],
            key="h2h_tipo_ensayo",
            placeholder="Buscar tipo...", busca_label="Buscar tipo",
        )
        if tipos_sel:
            df = df[df["_tipo_ensayo"].isin(tipos_sel)]
        df = df.drop(columns=["_tipo_ensayo"], errors="ignore")

    # 6) Ensayo
    if "Ensayo" in df.columns:
        ensayos_disp = sorted(df["Ensayo"].dropna().unique().tolist())
        ensayos_sel  = filtro_busca(
            label="Ensayo", icone="🧪",
            opcoes=ensayos_disp, default=[],
            key="h2h_ensayo",
            placeholder="Buscar ensayo...", busca_label="Buscar ensayo",
        )
        if ensayos_sel:
            df = df[df["Ensayo"].isin(ensayos_sel)]

    # 7) Fecha de siembra
    if "fecha_de_siembra" in df.columns:
        fechas_disp = sorted(df["fecha_de_siembra"].dropna().unique().tolist())
        fechas_sel  = filtro_busca(
            label="Fecha de siembra", icone="🌾",
            opcoes=fechas_disp, default=[],
            key="h2h_fecha_siembra",
            placeholder="Buscar fecha...", busca_label="Buscar fecha de siembra",
        )
        if fechas_sel:
            df = df[df["fecha_de_siembra"].isin(fechas_sel)]

    # 8) Potencial
    if "potencial" in df.columns:
        potenciales_disp = sorted(df["potencial"].dropna().unique().tolist())
        potenciales_sel  = filtro_busca(
            label="Potencial", icone="⚡",
            opcoes=potenciales_disp, default=[],
            key="h2h_potencial",
            placeholder="Buscar...", busca_label="Buscar potencial",
        )
        if potenciales_sel:
            df = df[df["potencial"].isin(potenciales_sel)]

# Aviso si filtros vacían el df
if df.empty:
    st.warning("⚠️ Ningún dato para los filtros seleccionados.")
    st.stop()

# Pool único — cualquier cultivar puede ser Producto 1 o Producto 2
# Garantía visual en cada tab: Producto 2 ≠ Producto 1
df["empresa"] = df["genotipo"].apply(_empresa_de)
df["es_stine"] = df["empresa"] == "ST"
df_pool = df.copy()


# ─────────────────────────────────────────────────────────────────────────────
# Función de cruzamiento (cacheado — el "join pesado")
# ─────────────────────────────────────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def cruzar_por_localidad(df1: pd.DataFrame, df2: pd.DataFrame) -> pd.DataFrame:
    """
    Cross-join de df1 × df2 por localidad.
    Agrega por localidad (media) antes del merge para evitar duplicaciones.
    Retorna una fila por (genotipo_1, genotipo_2, localidad).
    """
    cols_base = ["genotipo", "empresa", "localidad", "rendimiento", "kg_ha"]
    d1 = df1[[c for c in cols_base if c in df1.columns]].dropna(subset=["rendimiento"]).copy()
    d2 = df2[[c for c in cols_base if c in df2.columns]].dropna(subset=["rendimiento"]).copy()
    # Agregar por localidad — media de rendimiento
    d1 = d1.groupby(["genotipo", "empresa", "localidad"], as_index=False)[["rendimiento", "kg_ha"]].mean()
    d2 = d2.groupby(["genotipo", "empresa", "localidad"], as_index=False)[["rendimiento", "kg_ha"]].mean()
    merged = d1.merge(d2, on="localidad", suffixes=("_1", "_2"))
    return merged[merged["genotipo_1"] != merged["genotipo_2"]].reset_index(drop=True)


# ─────────────────────────────────────────────────────────────────────────────
# Tabs
# ─────────────────────────────────────────────────────────────────────────────
tab1, tab2, tab3 = st.tabs([
    "📋  Tabla de Clasificación",
    "📊  Análisis por Localidad",
    "🔀  Desvíos por Ambiente",
])


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 1 — Tabla de Clasificación
# ═══════════════════════════════════════════════════════════════════════════════
with tab1:
    secao_titulo(
        "HEAD-TO-HEAD · TABLA",
        "Clasificación vs Adversarios",
        "Elija el Producto 1 y vea cómo se comporta contra cada adversario "
        "en las localidades donde ambos fueron evaluados.",
    )

    if df_pool.empty:
        st.warning("⚠️ Ningún cultivar encontrado con los filtros actuales.")
        st.stop()

    cultivares_p1_t1 = sorted(df_pool["genotipo"].dropna().unique())
    col_sel, col_btn = st.columns([4, 1])
    with col_sel:
        p1_t1 = st.selectbox(
            "Producto 1",
            cultivares_p1_t1,
            key="p1_t1",
        )
    with col_btn:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        btn_t1 = st.button("▶ Ejecutar Análisis", type="primary", key="btn_t1", use_container_width=True)

    key_t1 = f"res_t1_raw__{p1_t1}"   # cache solo por cultivar — filtros afectan exhibición

    if btn_t1:
        with st.spinner("Calculando enfrentamientos..."):
            # Corre contra TODOS los adversarios de df_raw — filtros afectan solo a la exhibición
            _p1_full = df_raw[df_raw["genotipo"] == p1_t1]
            _p2_full = df_raw[df_raw["genotipo"] != p1_t1]
            df_cross_raw = cruzar_por_localidad(_p1_full, _p2_full)
            cols_meta = [c for c in ["localidad", "ano", "macroregion", "region", "Ensayo"]
                         if c in df_raw.columns]
            _meta = df_raw[cols_meta].drop_duplicates("localidad")
            df_cross_raw = df_cross_raw.merge(_meta, on="localidad", how="left")
            st.session_state[key_t1] = df_cross_raw

    if key_t1 in st.session_state:
        _cross_raw = st.session_state[key_t1]

        # Filtrar por las localidades presentes en df (filtros activos)
        _locais_ativos = set(df["localidad"].dropna().unique())
        _cross_filt = _cross_raw[_cross_raw["localidad"].isin(_locais_ativos)]

        # Filtrar adversarios por los cultivares disponibles tras filtros
        _cultivares_ativos = set(df_pool["genotipo"].dropna().unique())
        _cross_filt = _cross_filt[_cross_filt["genotipo_2"].isin(_cultivares_ativos)]

        # Re-agregar por adversario con las localidades filtradas
        _rows = []
        for prod2, grp in _cross_filt.groupby("genotipo_2"):
            n    = len(grp)
            diff = grp["rendimiento_1"] - grp["rendimiento_2"]
            vit  = int((diff > EMPATE_MARGEM).sum())
            emp  = int((diff.abs() <= EMPATE_MARGEM).sum())
            pct  = round(vit / n * 100, 1) if n > 0 else np.nan
            qq1  = grp["rendimiento_1"].mean()
            qq2  = grp["rendimiento_2"].mean()
            kg1  = grp["kg_ha_1"].mean() if "kg_ha_1" in grp.columns else np.nan
            kg2  = grp["kg_ha_2"].mean() if "kg_ha_2" in grp.columns else np.nan
            dif_kg  = (kg1 - kg2) if not (np.isnan(kg1) or np.isnan(kg2)) else np.nan
            dif_pct = ((qq1 / qq2) - 1) * 100 if (qq2 != 0 and not np.isnan(qq2)) else np.nan
            classe, _ = classificar_h2h(pct)
            dif_qq  = (qq1 - qq2) if not (np.isnan(qq1) or np.isnan(qq2)) else np.nan
            _rows.append({
                "Producto 1":      p1_t1,
                "kg/ha Prod 1":    round(kg1, 0) if not np.isnan(kg1) else None,
                "qq/ha Prod 1":    round(qq1, 1),
                "Producto 2":      prod2,
                "kg/ha Prod 2":    round(kg2, 0) if not np.isnan(kg2) else None,
                "qq/ha Prod 2":    round(qq2, 1),
                "Cant. Victorias": vit,
                "Nº Comparaciones": n,
                "Dif. %":          round(dif_pct, 1) if not np.isnan(dif_pct) else None,
                "Dif. (kg)":       round(dif_kg,  0) if not np.isnan(dif_kg)  else None,
                "Dif. (qq)":       round(dif_qq,  1) if not np.isnan(dif_qq)  else None,
                "% Victorias":     pct,
                "Clase":           classe,
            })
        df_res = pd.DataFrame(_rows)
        if not df_res.empty:
            df_res = df_res.sort_values("% Victorias", ascending=False).reset_index(drop=True)

        if df_res.empty:
            st.info("Ningún enfrentamiento encontrado — el cultivar no comparte localidades con los adversarios seleccionados.")
        else:
            # ── Título dinámico + subtítulo de filtros ──────────────────────
            _all_camps = sorted(df_raw["ano"].dropna().unique().tolist())
            _all_macros = sorted(df_raw["macroregion"].dropna().unique().tolist()) if "macroregion" in df_raw.columns else []

            filtros_ativos = []
            if campanhas_sel and set(campanhas_sel) != set(_all_camps):
                filtros_ativos.append(" / ".join(str(s) for s in campanhas_sel))
            if "macros_sel" in dir() and macros_sel:
                filtros_ativos.append("Macro: " + ", ".join(macros_sel))

            n_locais_ctx = df["localidad"].nunique()
            filtros_ativos.append(f"{n_locais_ctx} localidades")
            contexto_str = "  ·  ".join(filtros_ativos) if filtros_ativos else "Todos los datos"

            n_adv = len(df_res)
            empresa_p1_t1 = _empresa_de(p1_t1) or "—"

            st.markdown(
                f'<div style="margin:0.5rem 0 0.2rem;">'
                f'<p style="font-size:13px;font-weight:600;color:#6B7280;text-transform:uppercase;'
                f'letter-spacing:0.05em;margin:0 0 4px;">Análisis H2H · Producto 1</p>'
                f'<h2 style="font-size:1.9rem;font-weight:700;color:#1A1A1A;margin:0;line-height:1.2;">'
                f'<span style="color:#27AE60;">{p1_t1}</span>'
                f'<span style="font-size:1rem;font-weight:500;color:#6B7280;margin-left:10px;">'
                f'{empresa_p1_t1} · {n_adv} adversarios</span>'
                f'</h2>'
                f'<p style="font-size:14px;color:#6B7280;margin:4px 0 0;">{contexto_str}</p>'
                f'</div>',
                unsafe_allow_html=True,
            )

            st.markdown("<div style='height:6px'></div>", unsafe_allow_html=True)

            # ── Popover — cómo interpretar ──────────────────────────────────
            with st.popover("ℹ️ Cómo interpretar esta tabla", use_container_width=False):
                st.markdown("""
**📌 Lo que muestra esta tabla**

Cada fila es un enfrentamiento directo entre el **Producto 1** seleccionado y un adversario (Producto 2), calculado exclusivamente en las localidades donde **ambos fueron evaluados simultáneamente**.

---

**📐 Cómo leer las columnas**

- **kg/ha · qq/ha Prod 1 / Prod 2** → medias de productividad *solo en las localidades compartidas* (no es la media general del cultivar)
- **Cant. Victorias** → número de localidades donde Prod 1 superó a Prod 2 por más de 1 qq/ha
- **Nº Comparaciones** → total de localidades con ambos evaluados
- **% Victorias** → Victorias ÷ Comparaciones × 100 — base de la clasificación
- **Dif. %** → media de (qq1 / qq2 − 1) × 100 — cuánto Prod 1 produce más o menos en términos relativos
- **Dif. (kg)** → media de la diferencia absoluta en kg/ha por localidad
- **Dif. (qq)** → media de la diferencia absoluta en qq/ha por localidad

> ⚠️ **Empate**: diferencia de hasta **±1 qq/ha** no se contabiliza como victoria ni como derrota.

---

**🎨 Leyenda de los colores — % de Victorias**
""")
                col_a, col_b, col_c, col_d = st.columns(4)
                col_a.markdown(
                    '<div style="background:#90EE90;border-radius:6px;padding:8px;text-align:center;">'
                    '<b style="color:#1A1A1A;">Alta Performance</b><br>'
                    '<span style="font-size:12px;color:#1A1A1A;">&gt; 75% de victorias</span></div>',
                    unsafe_allow_html=True,
                )
                col_b.markdown(
                    '<div style="background:#87CEFF;border-radius:6px;padding:8px;text-align:center;">'
                    '<b style="color:#1A1A1A;">Superior</b><br>'
                    '<span style="font-size:12px;color:#1A1A1A;">56 – 75% de victorias</span></div>',
                    unsafe_allow_html=True,
                )
                col_c.markdown(
                    '<div style="background:#FFFF00;border-radius:6px;padding:8px;text-align:center;">'
                    '<b style="color:#1A1A1A;">Competitivo</b><br>'
                    '<span style="font-size:12px;color:#1A1A1A;">46 – 55% de victorias</span></div>',
                    unsafe_allow_html=True,
                )
                col_d.markdown(
                    '<div style="background:#FF0000;border-radius:6px;padding:8px;text-align:center;">'
                    '<b style="color:#FFFFFF;">Restringido</b><br>'
                    '<span style="font-size:12px;color:#FFFFFF;">≤ 45% de victorias</span></div>',
                    unsafe_allow_html=True,
                )
                st.markdown("""
---

**💡 Cómo interpretar**

- **Alta Performance** → Prod 1 vence en más de 3/4 de las localidades — material consistentemente superior al adversario en este ambiente
- **Superior** → vence en la mayoría de las localidades — buena performance general
- **Competitivo** → resultado equilibrado — ningún material se destaca claramente
- **Restringido** → Prod 1 pierde en la mayoría de las localidades frente a este adversario — atención al posicionamiento
""")

            st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)
            # ── Mini-resumen por clase ──────────────────────────────────────
            contagem  = df_res["Clase"].value_counts()
            total_cls = len(df_res)
            c1, c2, c3, c4 = st.columns(4)
            for col_ui, label, cor_txt in zip(
                [c1, c2, c3, c4],
                ["Alta Performance", "Superior", "Competitivo", "Restringido"],
                ["#27AE60",          "#1E40AF",  "#F2C811",    "#FF0000"],
            ):
                n_cls  = int(contagem.get(label, 0))
                pct_cl = f"{n_cls / total_cls * 100:.0f}%" if total_cls > 0 else "—"
                col_ui.markdown(
                    f'<div style="border:1px solid #E5E7EB;border-radius:10px;'
                    f'padding:10px 14px;background:#FFFFFF;text-align:center;'
                    f'box-shadow:0 1px 4px rgba(0,0,0,0.07);">'
                    f'<p style="margin:0;font-size:14px;font-weight:600;color:#374151;">{label}</p>'
                    f'<p style="margin:4px 0 0;font-size:2.2rem;font-weight:700;color:{cor_txt};">'
                    f'{n_cls} <span style="font-size:1.2rem;font-weight:500;">({pct_cl})</span></p>'
                    f'</div>',
                    unsafe_allow_html=True,
                )
            st.markdown("<div style='height:14px'></div>", unsafe_allow_html=True)

            # ── Tabla AgGrid ───────────────────────────────────────────────
            ag_table_h2h(df_res, height=min(680, int((36 + 32 * len(df_res) + 20) * 1.3)))

            st.download_button(
                "⬇️ Exportar Excel",
                data=to_excel(df_res),
                file_name=f"h2h_{p1_t1}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="dl_t1",
            )

    else:
        st.info("👆 Seleccione el Producto 1 y haga clic en **▶ Ejecutar Análisis** para calcular.")


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 2 — Análisis por Localidad
# ═══════════════════════════════════════════════════════════════════════════════
with tab2:
    secao_titulo(
        "HEAD-TO-HEAD · GRÁFICO",
        "Diferencia de Productividad por Localidad",
        "Seleccione un par específico y vea la diferencia de qq/ha en cada localidad compartida.",
    )

    if df_pool.empty:
        st.warning("⚠️ Datos insuficientes con los filtros actuales.")
        st.stop()

    cults_pool_t2 = sorted(df_pool["genotipo"].dropna().unique())
    col_p1, col_p2, col_b2 = st.columns([2, 2, 1])

    with col_p1:
        p1_t2 = st.selectbox("Producto 1", cults_pool_t2, key="p1_t2")

    # Producto 2: cualquier cultivar EXCEPTO el Producto 1, restringido a los que tienen
    # localidades en común con p1_t2
    locais_p1_t2 = set(df_pool[df_pool["genotipo"] == p1_t2]["localidad"].dropna().unique())
    adv_disp = sorted(
        df_pool[
            (df_pool["genotipo"] != p1_t2) &
            (df_pool["localidad"].isin(locais_p1_t2))
        ]["genotipo"].dropna().unique()
    )

    with col_p2:
        if adv_disp:
            p2_t2 = st.selectbox("Producto 2", adv_disp, key="p2_t2")
        else:
            st.warning("Ningún cultivar con localidades en común con el Producto 1.")
            p2_t2 = None

    with col_b2:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        btn_t2 = st.button("▶ Ejecutar Análisis", type="primary", key="btn_t2", use_container_width=True)

    key_t2 = f"res_t2__{p1_t2}__{p2_t2}"

    if btn_t2 and p2_t2:
        with st.spinner("Calculando..."):
            d1_loc = (
                df_pool[df_pool["genotipo"] == p1_t2][["localidad", "rendimiento", "kg_ha"]]
                .dropna(subset=["rendimiento"])
                .groupby("localidad", as_index=False)[["rendimiento", "kg_ha"]].mean()
            )
            d2_loc = (
                df_pool[df_pool["genotipo"] == p2_t2][["localidad", "rendimiento", "kg_ha"]]
                .dropna(subset=["rendimiento"])
                .groupby("localidad", as_index=False)[["rendimiento", "kg_ha"]].mean()
            )
            df_loc = d1_loc.merge(d2_loc, on="localidad", suffixes=("_1", "_2")).copy()
            df_loc["diff_qq"] = df_loc["rendimiento_1"] - df_loc["rendimiento_2"]
            df_loc["resultado"] = df_loc["diff_qq"].apply(
                lambda x: "Victoria" if x > EMPATE_MARGEM
                else ("Empate" if abs(x) <= EMPATE_MARGEM else "Derrota")
            )
            df_loc = df_loc.sort_values("diff_qq").reset_index(drop=True)
            st.session_state[key_t2] = df_loc

    if key_t2 in st.session_state and p2_t2:
        df_loc = st.session_state[key_t2]

        if df_loc.empty:
            st.info("Ninguna localidad compartida encontrada para este par.")
        else:
            n_loc   = len(df_loc)
            n_vit   = int((df_loc["resultado"] == "Victoria").sum())
            n_emp   = int((df_loc["resultado"] == "Empate").sum())
            n_der   = int((df_loc["resultado"] == "Derrota").sum())
            vit_qq  = df_loc.loc[df_loc["resultado"] == "Victoria", "diff_qq"]
            der_qq  = df_loc.loc[df_loc["resultado"] == "Derrota",  "diff_qq"]
            max_vit = float(vit_qq.max())  if len(vit_qq) > 0 else np.nan
            med_vit = float(vit_qq.mean()) if len(vit_qq) > 0 else np.nan
            min_der = float(der_qq.min())  if len(der_qq) > 0 else np.nan
            med_der = float(der_qq.mean()) if len(der_qq) > 0 else np.nan

            # Empresa de cada cultivar (para el título)
            empresa_p1 = _empresa_de(p1_t2) or "—"
            empresa_p2 = _empresa_de(p2_t2) or "—"

            st.markdown(
                f'<div style="margin:0.5rem 0 0.2rem;">'
                f'<p style="font-size:13px;font-weight:600;color:#6B7280;text-transform:uppercase;'
                f'letter-spacing:0.05em;margin:0 0 4px;">Análisis H2H · Enfrentamiento Directo</p>'
                f'<h2 style="font-size:1.9rem;font-weight:700;color:#1A1A1A;margin:0;line-height:1.2;">'
                f'<span style="color:#27AE60;">{p1_t2}</span>'
                f'<span style="font-size:0.85rem;font-weight:500;color:#6B7280;margin-left:6px;">{empresa_p1}</span>'
                f'<span style="font-size:1.1rem;font-weight:500;color:#6B7280;margin:0 12px;">vs</span>'
                f'<span style="color:#1A1A1A;">{p2_t2}</span>'
                f'<span style="font-size:0.85rem;font-weight:500;color:#6B7280;margin-left:6px;">{empresa_p2}</span>'
                f'</h2>'
                f'<p style="font-size:14px;color:#6B7280;margin:4px 0 0;">{n_loc} localidades compartidas</p>'
                f'</div>',
                unsafe_allow_html=True,
            )

            st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)

            # ── Popovers — interpretación + diccionario de localidades ──────
            col_pop1, col_pop2, _ = st.columns([2, 2, 4])

            with col_pop1:
                with st.popover("ℹ️ Cómo interpretar", use_container_width=True):
                    st.markdown("""
**📌 Lo que muestra este panel**

Enfrentamiento directo entre **Producto 1** y **Producto 2** en las localidades donde **ambos fueron evaluados simultáneamente**.

---

**📐 Cómo leer las tarjetas**

- **Localidades evaluadas** → total de localidades con ambos cultivares presentes
- **Victorias** → localidades donde Prod 1 superó a Prod 2 por más de **+1 qq/ha**
  - *Max*: mayor diferencia positiva en qq/ha
  - *Media*: media de las diferencias en las localidades de victoria
- **Empates** → diferencia entre **−1 y +1 qq/ha** — resultado estadísticamente indiferente
- **Derrotas** → localidades donde Prod 2 superó a Prod 1 por más de 1 qq/ha
  - *Min*: mayor diferencia negativa (peor localidad)
  - *Media*: media de las diferencias en las localidades de derrota

---

**🎨 Colores del gráfico de barras**
""")
                    col_a, col_b, col_c = st.columns(3)
                    col_a.markdown(
                        f'<div style="background:{COR_VITORIA};border-radius:6px;padding:8px;text-align:center;">'
                        f'<b style="color:#FFFFFF;">Victoria</b><br>'
                        f'<span style="font-size:11px;color:#FFFFFF;">&gt; +1 qq/ha</span></div>',
                        unsafe_allow_html=True,
                    )
                    col_b.markdown(
                        f'<div style="background:{COR_EMPATE};border-radius:6px;padding:8px;text-align:center;">'
                        f'<b style="color:#1A1A1A;">Empate</b><br>'
                        f'<span style="font-size:11px;color:#1A1A1A;">±1 qq/ha</span></div>',
                        unsafe_allow_html=True,
                    )
                    col_c.markdown(
                        f'<div style="background:{COR_DERROTA};border-radius:6px;padding:8px;text-align:center;">'
                        f'<b style="color:#FFFFFF;">Derrota</b><br>'
                        f'<span style="font-size:11px;color:#FFFFFF;">&lt; −1 qq/ha</span></div>',
                        unsafe_allow_html=True,
                    )
                    st.markdown("""
---

**💡 Cómo interpretar el gráfico**

- Barras hacia la **derecha** (verde) → Prod 1 venció en aquella localidad
- Barras hacia la **izquierda** (rojo) → Prod 2 venció en aquella localidad
- Barra **amarilla** → resultado empatado (dentro del margen de ±1 qq/ha)
- El valor en cada barra muestra la **diferencia en qq/ha** en aquella localidad
- Localidades ordenadas del **peor al mejor** resultado del Prod 1 (de abajo hacia arriba)
""")

            with col_pop2:
                with st.popover("📍 Diccionario de Localidades", use_container_width=True):
                    cols_dic = [c for c in ["localidad", "region", "macroregion", "provincia"]
                                if c in df.columns]
                    df_dic = (
                        df[df["localidad"].isin(df_loc["localidad"])][cols_dic]
                        .drop_duplicates()
                        .sort_values(cols_dic)
                        .reset_index(drop=True)
                    )
                    st.markdown(
                        f"Referencia de las **{len(df_dic)} localidades** mostradas en el gráfico."
                    )
                    st.dataframe(df_dic, hide_index=True, use_container_width=True)

            st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)

            # ── Cards compactas ─────────────────────────────────────────────
            pct_vit = f"{n_vit / n_loc * 100:.0f}%" if n_loc > 0 else "—"
            pct_emp = f"{n_emp / n_loc * 100:.0f}%" if n_loc > 0 else "—"
            pct_der = f"{n_der / n_loc * 100:.0f}%" if n_loc > 0 else "—"

            COR_EMPATE_CARD = "#D4A800"

            card = (
                "border:1px solid #E5E7EB;border-radius:10px;"
                "padding:12px 16px;background:#FFFFFF;text-align:center;"
                "box-shadow:0 1px 4px rgba(0,0,0,0.07);"
            )
            c1, c2, c3, c4 = st.columns(4)

            with c1:
                st.markdown(
                    f'<div style="{card}">'
                    f'<p style="margin:0;font-size:12px;color:#6B7280;">📍 Localidades evaluadas</p>'
                    f'<p style="margin:6px 0 0;font-size:1.9rem;font-weight:700;color:#1A1A1A;">{n_loc}</p>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            with c2:
                sub = (
                    f'<p style="margin:2px 0;font-size:14px;font-weight:600;color:{COR_VITORIA};">Max: {max_vit:+.1f} qq/ha</p>'
                    f'<p style="margin:0;font-size:14px;font-weight:600;color:{COR_VITORIA};">Media: {med_vit:+.1f} qq/ha</p>'
                ) if not np.isnan(max_vit) else '<p style="margin:2px 0;font-size:14px;">&nbsp;</p><p style="margin:0;font-size:14px;">&nbsp;</p>'
                st.markdown(
                    f'<div style="{card}border-top:3px solid {COR_VITORIA};">'
                    f'<p style="margin:0;font-size:15px;font-weight:700;color:#1A1A1A;">✅ Victorias</p>'
                    f'{sub}'
                    f'<p style="margin:6px 0;font-size:1.9rem;font-weight:700;color:{COR_VITORIA};">'
                    f'{n_vit} <span style="font-size:1rem;font-weight:600;">({pct_vit})</span></p>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            with c3:
                st.markdown(
                    f'<div style="{card}border-top:3px solid {COR_EMPATE_CARD};">'
                    f'<p style="margin:0;font-size:15px;font-weight:700;color:#1A1A1A;">— Empates</p>'
                    f'<p style="margin:2px 0;font-size:14px;font-weight:600;color:{COR_EMPATE_CARD};">Entre ±1 qq/ha</p>'
                    f'<p style="margin:0;font-size:14px;">&nbsp;</p>'
                    f'<p style="margin:6px 0;font-size:1.9rem;font-weight:700;color:{COR_EMPATE_CARD};">'
                    f'{n_emp} <span style="font-size:1rem;font-weight:600;">({pct_emp})</span></p>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            with c4:
                sub = (
                    f'<p style="margin:2px 0;font-size:14px;font-weight:600;color:{COR_DERROTA};">Min: {min_der:+.1f} qq/ha</p>'
                    f'<p style="margin:0;font-size:14px;font-weight:600;color:{COR_DERROTA};">Media: {med_der:+.1f} qq/ha</p>'
                ) if not np.isnan(min_der) else '<p style="margin:2px 0;font-size:14px;">&nbsp;</p><p style="margin:0;font-size:14px;">&nbsp;</p>'
                st.markdown(
                    f'<div style="{card}border-top:3px solid {COR_DERROTA};">'
                    f'<p style="margin:0;font-size:15px;font-weight:700;color:#1A1A1A;">✕ Derrotas</p>'
                    f'{sub}'
                    f'<p style="margin:6px 0;font-size:1.9rem;font-weight:700;color:{COR_DERROTA};">'
                    f'{n_der} <span style="font-size:1rem;font-weight:600;">({pct_der})</span></p>'
                    f'</div>',
                    unsafe_allow_html=True,
                )

            st.markdown("<div style='height:20px'></div>", unsafe_allow_html=True)

            # ── Donut + Mapa ────────────────────────────────────────────────
            col_donut, col_mapa = st.columns([1, 2])

            with col_donut:
                fig_d = go_plt.Figure(go_plt.Pie(
                    labels=["Victorias", "Empates", "Derrotas"],
                    values=[n_vit, n_emp, n_der],
                    hole=0.55,
                    marker_colors=[COR_VITORIA, COR_EMPATE, COR_DERROTA],
                    textinfo="label+percent",
                    textposition="outside",
                    textfont=dict(size=12, family="Helvetica Neue, sans-serif", color="#111111"),
                    hovertemplate="%{label}: %{value} localidad(es) (%{percent})<extra></extra>",
                    sort=False,
                    pull=[0.03, 0.03, 0.03],
                    domain=dict(x=[0.15, 0.85], y=[0.05, 0.90]),
                ))
                fig_d.update_layout(
                    title=dict(
                        text="Resultado General del Enfrentamiento",
                        font=dict(size=13, color="#111111"),
                        x=0.5, xanchor="center", y=0.99, yanchor="top",
                    ),
                    showlegend=False,
                    height=420,
                    margin=dict(t=80, b=20, l=60, r=60),
                    paper_bgcolor="#FFFFFF",
                    font=dict(family="Helvetica Neue, sans-serif"),
                )
                st.plotly_chart(fig_d, use_container_width=True)

            with col_mapa:
                # Coordenadas por localidad — mediana (más estable que "última campaña")
                # 79 localidades en la base ARG tienen múltiples lat/lon en filas distintas;
                # la mediana las consolida y filtra outliers de catastro.
                df_coords = df[df["localidad"].notna()].dropna(subset=["latitud", "longitud"]).copy()
                if not df_coords.empty:
                    agg_dict = {"latitud": "median", "longitud": "median"}
                    if "region" in df_coords.columns:      agg_dict["region"]      = "first"
                    if "macroregion" in df_coords.columns: agg_dict["macroregion"] = "first"
                    if "ano" in df_coords.columns:         agg_dict["ano"]         = "max"
                    df_coords = df_coords.groupby("localidad", as_index=False).agg(agg_dict)

                df_map = df_loc.merge(df_coords, on="localidad", how="left").dropna(subset=["latitud", "longitud"])

                if not df_map.empty:
                    try:
                        import folium
                        from streamlit_folium import st_folium

                        # Escala de cores alineada con el donut
                        def _cor_diff(diff):
                            if   diff >= 10: return "#27AE60"
                            elif diff >=  5: return "#52C97A"
                            elif diff >=  2: return "#A8E6BC"
                            elif diff >= -1: return "#FFFF00"
                            elif diff >= -5: return "#FF9900"
                            elif diff >=-10: return "#FF4400"
                            else:            return "#FF0000"

                        # Símbolo por campaña (si hay más de una)
                        _safras_unicas = sorted(df_map["ano"].dropna().unique().tolist()) if "ano" in df_map.columns else []
                        _simbolo_safra = {}
                        _icones = ["circle", "star", "square", "diamond"]
                        for i, s in enumerate(_safras_unicas):
                            _simbolo_safra[s] = _icones[i % len(_icones)]

                        lat_c = df_map["latitud"].mean()
                        lon_c = df_map["longitud"].mean()

                        m = folium.Map(
                            location=[lat_c, lon_c],
                            zoom_start=5,
                            tiles="OpenStreetMap",
                        )

                        def _svg_circulo(cor):
                            return f'''<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24">
                              <circle cx="12" cy="12" r="10" fill="{cor}" stroke="white" stroke-width="2"/>
                            </svg>'''

                        def _svg_quadrado(cor):
                            return f'''<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24">
                              <rect x="2" y="2" width="20" height="20" rx="3" fill="{cor}" stroke="white" stroke-width="2"/>
                            </svg>'''

                        def _svg_estrela(cor):
                            return f'''<svg xmlns="http://www.w3.org/2000/svg" width="26" height="26" viewBox="0 0 26 26">
                              <polygon points="13,1 16.5,9.5 26,10.5 19.5,17 21.5,26 13,21.5 4.5,26 6.5,17 0,10.5 9.5,9.5"
                                       fill="{cor}" stroke="white" stroke-width="1.5"/>
                            </svg>'''

                        _SVG_FN = {
                            "circle":  _svg_circulo,
                            "square":  _svg_quadrado,
                            "star":    _svg_estrela,
                        }

                        for _, row in df_map.iterrows():
                            _cor   = _cor_diff(row["diff_qq"])
                            _safra = str(row.get("ano", ""))
                            _icon  = _simbolo_safra.get(row.get("ano"), "circle")
                            _svg   = _SVG_FN.get(_icon, _svg_circulo)(_cor)
                            _size  = 26 if _icon == "star" else 24

                            popup = folium.Popup(
                                f"<b>{row['localidad']}</b><br>"
                                f"{row.get('region','')} — {row.get('macroregion','')}<br>"
                                f"Campaña: {_safra}<br>"
                                f"<b>{p1_t2}:</b> {row['rendimiento_1']:.1f} qq/ha<br>"
                                f"<b>{p2_t2}:</b> {row['rendimiento_2']:.1f} qq/ha<br>"
                                f"<b>Diferencia:</b> {row['diff_qq']:+.1f} qq/ha",
                                max_width=260,
                            )
                            folium.Marker(
                                location=[row["latitud"], row["longitud"]],
                                popup=popup,
                                tooltip=f"{row['localidad']} · {_safra} · {row['diff_qq']:+.1f} qq/ha",
                                icon=folium.DivIcon(
                                    html=_svg,
                                    icon_size=(_size, _size),
                                    icon_anchor=(_size//2, _size//2),
                                ),
                            ).add_to(m)

                        _legenda_cores = [
                            ("≥ +10 qq/ha",      "#27AE60"),
                            ("≥ +5 qq/ha",       "#52C97A"),
                            ("≥ +2 qq/ha",       "#A8E6BC"),
                            ("±1 qq/ha (empate)","#FFFF00"),
                            ("< −2 qq/ha",       "#FF9900"),
                            ("< −5 qq/ha",       "#FF4400"),
                            ("≤ −10 qq/ha",      "#FF0000"),
                        ]
                        _leg_cores_html = "".join([
                            f'<div style="display:flex;align-items:center;gap:6px;margin:2px 0;">'
                            f'<div style="width:14px;height:14px;border-radius:50%;background:{c};border:1px solid #ccc;flex-shrink:0;"></div>'
                            f'<span style="font-size:11px;color:#374151;">{lbl}</span></div>'
                            for lbl, c in _legenda_cores
                        ])
                        _SIMBOLO_LEGENDA = {"circle": "●", "square": "■", "star": "★"}
                        _leg_safras_html = "".join([
                            f'<div style="display:flex;align-items:center;gap:6px;margin:2px 0;">'
                            f'<span style="font-size:16px;color:#374151;">{_SIMBOLO_LEGENDA.get(_simbolo_safra.get(sf,"circle"),"●")}</span>'
                            f'<span style="font-size:11px;color:#374151;">{sf}</span></div>'
                            for sf in _safras_unicas
                        ])
                        _legenda_html = f"""
                        <div style='background:white;padding:10px 14px;border-radius:8px;
                                    border:1px solid #E5E7EB;box-shadow:0 1px 4px rgba(0,0,0,0.08);
                                    display:inline-block;'>
                            <p style='font-size:12px;font-weight:700;color:#1A1A1A;margin:0 0 6px;'>Diferencia (qq/ha)</p>
                            {_leg_cores_html}
                            {"<p style='font-size:12px;font-weight:700;color:#1A1A1A;margin:8px 0 4px;'>Campaña</p>" + _leg_safras_html if len(_safras_unicas) > 1 else ""}
                        </div>
                        """
                        st.markdown(
                            '<p style="font-size:13px;font-weight:600;color:#4A4A4A;margin:0 0 6px;">📍 Localidades por Diferencia</p>',
                            unsafe_allow_html=True,
                        )
                        _col_mapa_m, _col_mapa_leg = st.columns([4, 1])
                        with _col_mapa_m:
                            st_folium(m, use_container_width=True, height=420, returned_objects=[])
                        with _col_mapa_leg:
                            st.markdown(_legenda_html, unsafe_allow_html=True)
                    except ImportError:
                        st.info("ℹ️ Para mostrar el mapa, instale: `pip install folium streamlit-folium`")
                else:
                    st.info("Coordenadas no disponibles para las localidades de este enfrentamiento.")

            st.markdown("<div style='height:10px'></div>", unsafe_allow_html=True)

            # ── Barras (ancho completo) ─────────────────────────────────────
            cores_bar = df_loc["resultado"].map({
                "Victoria": COR_VITORIA,
                "Empate":   COR_EMPATE,
                "Derrota":  COR_DERROTA,
            }).tolist()

            fig_b = go_plt.Figure(go_plt.Bar(
                x=df_loc["diff_qq"].round(1),
                y=df_loc["localidad"],
                orientation="h",
                marker_color=cores_bar,
                text=df_loc["diff_qq"].round(1),
                textposition="outside",
                textfont=dict(size=11, color="#111111"),
                hovertemplate="<b>%{y}</b><br>Diferencia: %{x:+.1f} qq/ha<extra></extra>",
            ))
            fig_b.add_vline(x=0, line_color="#333333", line_width=2)
            fig_b.update_layout(
                title=dict(
                    text=f"Diferencia de Productividad por Localidad — {p1_t2} × {p2_t2}",
                    font=dict(size=13, color="#111111"),
                ),
                xaxis=dict(
                    title="Diferencia (qq/ha)",
                    tickfont=dict(size=11, color="#111111"),
                    zerolinecolor="#CCCCCC",
                ),
                yaxis=dict(
                    title="Localidad",
                    tickfont=dict(size=11, color="#111111"),
                ),
                height=max(380, n_loc * 28 + 100),
                margin=dict(t=50, b=50, l=160, r=100),
                plot_bgcolor="#FFFFFF",
                paper_bgcolor="#FFFFFF",
                font=dict(family="Helvetica Neue, sans-serif", size=12, color="#111111"),
            )
            st.plotly_chart(fig_b, use_container_width=True)

            # ── Tabla localidad por localidad (expandible) ──────────────────
            with st.expander("📋 Ver tabla de datos por localidad"):
                df_exp = df_loc[["localidad", "rendimiento_1", "rendimiento_2", "diff_qq", "resultado"]].copy()
                df_exp.columns = [
                    "Localidad",
                    f"qq/ha — {p1_t2}",
                    f"qq/ha — {p2_t2}",
                    "Diferencia (qq/ha)",
                    "Resultado",
                ]
                st.dataframe(df_exp, hide_index=True, use_container_width=True)
                st.download_button(
                    "⬇️ Exportar Excel",
                    data=to_excel(df_exp),
                    file_name=f"h2h_localidad_{p1_t2}_vs_{p2_t2}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="dl_t2",
                )

    else:
        st.info("👆 Seleccione los dos cultivares y haga clic en **▶ Ejecutar Análisis** para calcular.")


# ═══════════════════════════════════════════════════════════════════════════════
# TAB 3 — Desvíos por Ambiente
# ═══════════════════════════════════════════════════════════════════════════════
with tab3:
    secao_titulo(
        "HEAD-TO-HEAD · DESVÍOS",
        "¿Cómo se comporta cada cultivar en ambientes favorables vs. adversos?",
        "Desvío en relación a la media de la localidad — puntos arriba de 0 = cultivar superó la media de aquel ambiente.",
    )

    if df_pool.empty:
        st.warning("⚠️ Datos insuficientes con los filtros actuales.")
        st.stop()

    cults_pool_t3 = sorted(df_pool["genotipo"].dropna().unique())
    col_p1_t3, col_p2_t3, col_b3 = st.columns([2, 2, 1])

    with col_p1_t3:
        p1_t3 = st.selectbox("Producto 1", cults_pool_t3, key="p1_t3")

    locais_p1_t3 = set(df_pool[df_pool["genotipo"] == p1_t3]["localidad"].dropna().unique())
    adv_disp_t3  = sorted(
        df_pool[
            (df_pool["genotipo"] != p1_t3) &
            (df_pool["localidad"].isin(locais_p1_t3))
        ]["genotipo"].dropna().unique()
    )

    with col_p2_t3:
        if adv_disp_t3:
            p2_t3 = st.selectbox("Producto 2", adv_disp_t3, key="p2_t3")
        else:
            st.warning("Ningún cultivar con localidades en común con el Producto 1.")
            p2_t3 = None

    with col_b3:
        st.markdown("<div style='height:28px'></div>", unsafe_allow_html=True)
        btn_t3 = st.button("▶ Ejecutar Análisis", type="primary", key="btn_t3", use_container_width=True)

    key_t3 = f"res_t3__{p1_t3}__{p2_t3}"

    if btn_t3 and p2_t3:
        with st.spinner("Calculando desvíos..."):
            # Media de la localidad (todos los cultivares en aquella localidad)
            _media_loc = (
                df_pool[df_pool["rendimiento"] > 0]
                .groupby("localidad")["rendimiento"]
                .mean()
                .rename("media_local")
            )

            _loc_p1 = set(df_pool[df_pool["genotipo"] == p1_t3]["localidad"].dropna())
            _loc_p2 = set(df_pool[df_pool["genotipo"] == p2_t3]["localidad"].dropna())
            _locais_comuns = _loc_p1 & _loc_p2

            _df1 = (
                df_pool[(df_pool["genotipo"] == p1_t3) & (df_pool["localidad"].isin(_locais_comuns))]
                [["localidad", "rendimiento"]].dropna()
                .groupby("localidad", as_index=False)["rendimiento"].mean()
                .join(_media_loc, on="localidad")
                .assign(desvio=lambda d: d["rendimiento"] - d["media_local"],
                        cultivar=p1_t3)
            )
            _df2 = (
                df_pool[(df_pool["genotipo"] == p2_t3) & (df_pool["localidad"].isin(_locais_comuns))]
                [["localidad", "rendimiento"]].dropna()
                .groupby("localidad", as_index=False)["rendimiento"].mean()
                .join(_media_loc, on="localidad")
                .assign(desvio=lambda d: d["rendimiento"] - d["media_local"],
                        cultivar=p2_t3)
            )
            st.session_state[key_t3] = (_df1, _df2)

    if key_t3 in st.session_state and p2_t3:
        _df1, _df2 = st.session_state[key_t3]

        if _df1.empty or _df2.empty:
            st.info("Ninguna localidad compartida encontrada.")
        else:
            with st.popover("ℹ️ Cómo interpretar · Desvíos por Ambiente", use_container_width=False):
                st.markdown("""
**📌 Lo que muestra este gráfico**

Cada punto representa el desempeño de un cultivar **en relación a la media de todos los cultivares** en aquella localidad.

- **Eje X** → productividad media de la localidad (índice ambiental)
- **Eje Y** → desvío del cultivar: `qq/ha del cultivar − media de la localidad`

**Cómo leer:**
- **Punto arriba de 0** → cultivar produjo arriba de la media en aquella localidad
- **Punto abajo de 0** → cultivar quedó abajo de la media
- **Recta inclinada hacia arriba** → gana ventaja en ambientes mejores (responsivo)
- **Recta inclinada hacia abajo** → pierde ventaja en ambientes mejores (estable en adversos)
- **Recta horizontal** → comportamiento independiente del ambiente

**Diferencia respecto al gráfico de barras:**
Las barras muestran la diferencia entre los dos cultivares. Este gráfico muestra cómo **cada uno se posiciona en relación al conjunto** de todos los cultivares en cada ambiente.
""")

            # Cores por empresa de cada cultivar
            _COR_MAP = {
                "ST":    "#27AE60",   # STINE — verde Stine
                "DK":    "#E67E22",
                "NK":    "#2976B6",
                "AFA":   "#9B59B6",
                "BRV":   "#1ABC9C",
                "BAS":   "#F39C12",
                "ACA":   "#34495E",
            }
            _empresa1 = _empresa_de(p1_t3)
            _empresa2 = _empresa_de(p2_t3)
            _cor1 = _COR_MAP.get(_empresa1, "#27AE60")
            _cor2 = _COR_MAP.get(_empresa2, "#566573")
            # Si las dos empresas son iguales, diferencia los colores
            if _cor1 == _cor2:
                _cor2 = "#E91E63"  # rosa pra diferenciar

            # Métricas para el subtítulo
            _n_comuns   = len(_df1)
            _qq1_loc = _df1.groupby("localidad")["rendimiento"].mean()
            _qq2_loc = _df2.groupby("localidad")["rendimiento"].mean()
            _idx_comum = _qq1_loc.index.intersection(_qq2_loc.index)
            _diff_vals  = _qq1_loc[_idx_comum] - _qq2_loc[_idx_comum]
            _diff_media = float(_diff_vals.mean()) if len(_diff_vals) > 0 else 0
            _n_vit      = int((_diff_vals > EMPATE_MARGEM).sum())
            _pct_vit    = round(_n_vit / len(_idx_comum) * 100, 1) if len(_idx_comum) > 0 else 0

            # P-value via t-test pareado
            try:
                from scipy import stats as _stats_h2h
                _d1_qq = _df1.set_index("localidad")["rendimiento"]
                _d2_qq = _df2.set_index("localidad")["rendimiento"]
                _idx   = _d1_qq.index.intersection(_d2_qq.index)
                if len(_idx) >= 2:
                    _, _pval = _stats_h2h.ttest_rel(_d1_qq[_idx], _d2_qq[_idx])
                    _pval_str = f"p={_pval:.2f}"
                else:
                    _pval_str = ""
            except Exception:
                _pval_str = ""

            _sinal     = "+" if _diff_media >= 0 else ""
            _subtitulo_partes = [
                f"{_pct_vit:.0f}% de victorias",
                f"diferencia media {_sinal}{_diff_media:.1f} qq/ha",
            ]
            if _pval_str:
                _subtitulo_partes.append(_pval_str)
            _subtitulo_partes.append(f"{_n_comuns} localidades")
            _subtitulo = " · ".join(_subtitulo_partes)

            st.markdown(
                f'<p style="font-size:22px;font-weight:700;color:#1A1A1A;margin:0;">'
                f'<span style="color:{_cor1};">{p1_t3}</span>'
                f' <span style="font-size:16px;font-weight:400;color:#6B7280;">vs</span> '
                f'<span style="color:{_cor2};">{p2_t3}</span></p>'
                f'<p style="font-size:15px;color:#374151;margin:4px 0 14px;">{_subtitulo}</p>',
                unsafe_allow_html=True,
            )

            fig_dev = go_plt.Figure()

            # Metadata da localidad
            cols_meta_loc = [c for c in ["localidad", "region", "macroregion"] if c in df.columns]
            _meta_loc = (
                df[cols_meta_loc].drop_duplicates("localidad").set_index("localidad")
            )

            _retas_info = []
            for _df_c, _cultivar, _cor in [(_df1, p1_t3, _cor1), (_df2, p2_t3, _cor2)]:
                _df_c = _df_c.join(_meta_loc, on="localidad", how="left")
                _x = _df_c["media_local"].values
                _y = _df_c["desvio"].values

                # Determinar customdata sin asumir columnas que pueden no existir
                cols_custom = ["localidad"]
                if "region" in _df_c.columns:    cols_custom.append("region")
                if "macroregion" in _df_c.columns: cols_custom.append("macroregion")
                _custom_data = _df_c[cols_custom].fillna("").values

                # Hovertemplate adaptable
                _hover_lines = [f"<b>{_cultivar}</b>", "<b>%{customdata[0]}</b>"]
                if "region" in _df_c.columns:    _hover_lines.append("Región: %{customdata[1]}")
                if "macroregion" in _df_c.columns:
                    idx_macro = cols_custom.index("macroregion")
                    _hover_lines.append(f"Macroregión: %{{customdata[{idx_macro}]}}")
                _hover_lines.append("Media local: %{x:.1f} qq/ha")
                _hover_lines.append("Desvío: %{y:+.1f} qq/ha<extra></extra>")
                _hover = "<br>".join(_hover_lines)

                fig_dev.add_trace(go_plt.Scatter(
                    x=_x, y=_y,
                    mode="markers",
                    name=_cultivar,
                    marker=dict(color=_cor, size=10, opacity=0.80,
                                line=dict(color="#FFFFFF", width=1.2)),
                    customdata=_custom_data,
                    hovertemplate=_hover,
                ))

                # Recta de regresión
                if len(_x) >= 2:
                    _X_r = np.column_stack([np.ones(len(_x)), _x])
                    try:
                        _beta, _, _, _ = np.linalg.lstsq(_X_r, _y, rcond=None)
                        _x_line = np.linspace(_x.min(), _x.max(), 100)
                        _y_line = _beta[0] + _beta[1] * _x_line
                        _slope  = _beta[1]
                        _y_hat  = _X_r @ _beta
                        _ss_res = np.sum((_y - _y_hat) ** 2)
                        _ss_tot = np.sum((_y - _y.mean()) ** 2)
                        _r2     = 1 - _ss_res / _ss_tot if _ss_tot > 0 else np.nan
                        fig_dev.add_trace(go_plt.Scatter(
                            x=_x_line, y=_y_line,
                            mode="lines",
                            line=dict(color=_cor, width=2.5),
                            showlegend=False,
                            hoverinfo="skip",
                        ))
                        _retas_info.append({
                            "cultivar": _cultivar, "cor": _cor,
                            "x_end": _x_line[-1], "y_end": _y_line[-1],
                            "slope": _slope, "r2": _r2,
                        })
                    except Exception:
                        pass

            # Posicionar anotaciones — alternando vertical si próximas
            if len(_retas_info) == 2:
                _diff_y = abs(_retas_info[0]["y_end"] - _retas_info[1]["y_end"])
                if _diff_y < 4:
                    _ay = [-35, 20] if _retas_info[0]["y_end"] >= _retas_info[1]["y_end"] else [20, -35]
                else:
                    _ay = [10, 10]
            else:
                _ay = [10] * len(_retas_info)

            for _ri, _info in enumerate(_retas_info):
                fig_dev.add_annotation(
                    x=_info["x_end"], y=_info["y_end"],
                    text=f"<b>{_info['cultivar']}</b><br>b={_info['slope']:+.3f} · R²={_info['r2']:.2f}",
                    showarrow=True,
                    arrowhead=0,
                    arrowcolor=_info["cor"],
                    arrowwidth=1.5,
                    ax=25, ay=_ay[_ri],
                    xanchor="left",
                    font=dict(size=12, color=_info["cor"], weight="bold"),
                    bgcolor="rgba(255,255,255,0.85)",
                    bordercolor=_info["cor"],
                    borderwidth=1,
                    borderpad=3,
                )

            fig_dev.add_hline(y=0, line=dict(color="#444444", width=1.5, dash="dot"))

            fig_dev.update_layout(
                height=520,
                plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
                font=dict(family="Helvetica Neue, sans-serif", color="#1A1A1A"),
                showlegend=True,
                legend=dict(
                    orientation="h", yanchor="bottom", y=1.01, xanchor="left", x=0,
                    font=dict(size=13, color="#1A1A1A", weight="bold"),
                ),
                xaxis=dict(
                    title=dict(text="<b>Productividad media de la localidad (qq/ha)</b>",
                               font=dict(size=14, color="#1A1A1A", weight="bold")),
                    tickfont=dict(size=12, color="#1A1A1A", weight="bold"),
                    showgrid=True, gridcolor="#E5E5E5", zeroline=False,
                ),
                yaxis=dict(
                    title=dict(text="<b>Desvío respecto a la media de la localidad (qq/ha)</b>",
                               font=dict(size=14, color="#1A1A1A", weight="bold")),
                    tickfont=dict(size=12, color="#1A1A1A", weight="bold"),
                    showgrid=True, gridcolor="#E5E5E5", zeroline=False,
                ),
                margin=dict(t=60, b=60, l=80, r=220),
            )

            st.plotly_chart(fig_dev, use_container_width=True)
            st.markdown(
                '<p style="font-size:12px;color:#374151;">'
                "ℹ️ Desvío = qq/ha del cultivar − media de todos los cultivares en la localidad · "
                "b > 0 = gana ventaja en ambientes favorables · "
                "b < 0 = pierde ventaja en ambientes mejores · "
                "b ≈ 0 = comportamiento independiente del ambiente."
                "</p>",
                unsafe_allow_html=True,
            )
    else:
        st.info("👆 Seleccione los dos cultivares y haga clic en **▶ Ejecutar Análisis** para calcular.")
