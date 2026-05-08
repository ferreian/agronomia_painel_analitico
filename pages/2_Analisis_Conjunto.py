"""
pages/2_Analise_Conjunta.py — Análisis Conjunto · Stine Argentina

ESTRUTURA POR SEÇÃO (será adicionada incrementalmente):
  ✅ Esqueleto + Sidebar + Filtros encadeados
  ✅ Seção 1 — Auditoría (datos por ensayo)
  ✅ Seção 2 — Estadísticas descriptivas del conjunto
  ✅ Seção 3 — Producción × Humedad de cosecha
  ✅ Seção 4 — Desempeño por cultivar
  ✅ Seção 5 — Ranking lollipop (con fajas verticales por grupo LSD, todos los cultivares)
  ✅ Seção 6 — Distribución (boxplot horizontal por cultivar, con grupos LSD)
  ✅ Seção 7 — Presentación (tabla de medias con agrupamiento LSD)
  ✅ Seção 8 — Adaptabilidad y Estabilidad (Eberhart & Russell + Lin & Binns)
  ✅ Seção 9 — Heatmap (Cultivar × Localidad)
  ⏳ Seção 10 — Exportación
"""
import io
from datetime import date

import numpy as np
import pandas as pd
import streamlit as st
import plotly.graph_objects as go
from scipy import stats

from utils.theme import aplicar_tema, page_header, secao_titulo, filtro_busca, caption_dark
from utils.loader import carregar_base
from st_aggrid import AgGrid, GridOptionsBuilder, GridUpdateMode, JsCode, ColumnsAutoSizeMode

st.set_page_config(
    page_title="Análisis Conjunto · Stine ARG",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

aplicar_tema()
page_header(
    "Análisis Conjunto",
    "Evaluación del desempeño productivo de los cultivares considerando múltiples "
    "localidades y campañas. Identifique materiales con alta media, bajo CV y buena "
    "producción relativa frente a los testigos.",
    imagem="Business mission-amico.png",
)

# ── Cores por empresa (substituindo status do BR) ────────────────────────────
# Stine destacada em verde; demais em paleta neutra
COR_EMPRESA = {
    "ST":   "#27AE60",   # Stine — verde Stine
    "DK":   "#7F8C8D",   # Dekalb
    "NK":   "#85929E",   # Syngenta
    "NS":   "#A6ACAF",   # Nidera
    "ACA":  "#B2BABB",
    "BRV":  "#BFC9CA",
    "SPS":  "#CCD1D1",
    "IS":   "#D5DBDB",
    "P":    "#DDE2E3",
    "KWS":  "#909497",
    "EXP":  "#F4D03F",   # experimentais — destaque amarelo
}
COR_DEFAULT = "#AEB6BF"
COR_STINE   = "#27AE60"

def _empresa_de(genotipo: str) -> str:
    """Extrai prefixo (sigla da empresa) do nome do cultivar."""
    if not isinstance(genotipo, str):
        return "?"
    parts = genotipo.split()
    return parts[0] if parts else "?"

def _cor_de(genotipo: str) -> str:
    """Retorna cor do cultivar com base na empresa."""
    return COR_EMPRESA.get(_empresa_de(genotipo), COR_DEFAULT)

# ── Helper AgGrid (mesmo padrão do BR) ───────────────────────────────────────
# ── Helper AgGrid — configuración idéntica al BR (menú funcionando) ──────────
def ag_table(df, height=400):
    gb = GridOptionsBuilder.from_dataframe(df)
    gb.configure_default_column(
        resizable=True,
        sortable=True,
        filter=True,
        suppressMenu=False,
        menuTabs=["generalMenuTab", "filterMenuTab", "columnsMenuTab"],
        cellStyle={"fontSize": "14px", "color": "#000000", "fontFamily": "Helvetica Neue, sans-serif"},
    )
    gb.configure_grid_options(
        headerHeight=36,
        rowHeight=32,
        domLayout="normal",
        suppressMenuHide=True,              # mantém ícone de menu sempre visível
        suppressColumnVirtualisation=True,
        suppressContextMenu=False,
        enableRangeSelection=True,
    )
    go = gb.build()
    go["defaultColDef"]["headerClass"] = "ag-header-black"
    go["onFirstDataRendered"] = JsCode("function(params) { params.api.sizeColumnsToFit(); }")
    AgGrid(
        df,
        gridOptions=go,
        height=height,
        update_mode=GridUpdateMode.NO_UPDATE,    # evita re-render que bloqueia menu
        fit_columns_on_grid_load=False,
        columns_auto_size_mode=2,
        allow_unsafe_jscode=True,
        enable_enterprise_modules=True,          # habilita módulos de filtro/menu avançados
        custom_css={
            ".ag-header":                      {"background-color": "#4A4A4A !important"},
            ".ag-header-row":                  {"background-color": "#4A4A4A !important"},
            ".ag-header-cell":                 {"background-color": "#4A4A4A !important"},
            ".ag-header-cell-label":           {"color": "#FFFFFF !important", "font-weight": "700"},
            ".ag-header-cell-text":            {"color": "#FFFFFF !important", "font-size": "13px !important", "font-weight": "700 !important"},
            ".ag-icon":                        {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-header-icon":                 {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-header-cell-menu-button":     {"opacity": "1 !important", "visibility": "visible !important"},
            ".ag-header-cell-menu-button span":{"color": "#FFFFFF !important"},
            ".ag-icon-menu":                   {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-icon-filter":                 {"color": "#FFFFFF !important", "opacity": "1 !important"},
            ".ag-cell":                        {"font-size": "13px !important", "color": "#000000 !important"},
            ".ag-row":                         {"font-size": "13px !important"},
        },
        theme="streamlit",          # "streamlit" não conflita com custom_css de header escuro
        use_container_width=True,
    )

# ── Helper export Excel genérico ─────────────────────────────────────────────
def exportar_excel(abas: dict, nome_base: str) -> tuple[bytes, str]:
    """Gera Excel multi-aba em memória. Retorna (bytes, filename)."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nome_aba, df_aba in abas.items():
            df_aba.to_excel(writer, sheet_name=nome_aba[:31], index=False)
            ws = writer.sheets[nome_aba[:31]]
            for col_idx, col in enumerate(df_aba.columns, start=1):
                max_len = max(
                    df_aba[col].astype(str).map(len).max() if len(df_aba) > 0 else 0,
                    len(str(col)),
                )
                ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 3, 50)
    buffer.seek(0)
    fn = f"{nome_base}_{date.today().strftime('%Y-%m-%d')}.xlsx"
    return buffer.getvalue(), fn

# ════════════════════════════════════════════════════════════════════════════════
# CARREGAMENTO + LIMPEZAS ESPECÍFICAS DA PÁGINA
# ════════════════════════════════════════════════════════════════════════════════
with st.spinner("Cargando base..."):
    dados = carregar_base()  # com defesas (genotipo normalizado, IA recalculado)

if not dados["ok"]:
    st.error(f"❌ Error: {dados.get('erro', '')}")
    st.stop()

df_full = dados["df"].copy()

# Filtra linhas que não são materiais reais (ex: "Promedio IA" do BR original)
if "genotipo" in df_full.columns:
    df_full = df_full[~df_full["genotipo"].fillna("").str.contains("Promedio", case=False, na=False)]
    df_full = df_full[df_full["genotipo"].notna() & (df_full["genotipo"] != "")]

campanhas_disp = sorted(df_full["ano"].dropna().unique().tolist())

# ════════════════════════════════════════════════════════════════════════════════
# SIDEBAR — FILTROS ENCADEADOS
# ════════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown(
        '<p style="font-size:11px;font-weight:600;color:#6B7280;text-transform:uppercase;'
        'letter-spacing:0.05em;padding:0.5rem 0 0.2rem;">Filtros</p>',
        unsafe_allow_html=True,
    )

    # 1) Campaña — pré-selecciona la última disponible
    camp_default = campanhas_disp[-1:] if campanhas_disp else []
    campanhas_sel = filtro_busca(
        label="Campaña",
        icone="📅",
        opcoes=campanhas_disp,
        default=camp_default,
        key="ac_campanha",
        placeholder="Escriba para filtrar campañas...",
        busca_label="Buscar campaña",
    )
    df = df_full[df_full["ano"].isin(campanhas_sel)] if campanhas_sel else df_full.iloc[0:0]

    # 2) Macroregión
    macros_disp = sorted(df["macroregion"].dropna().unique().tolist())
    macros_sel = filtro_busca(
        label="Macroregión",
        icone="🗺️",
        opcoes=macros_disp,
        default=[],
        key="ac_macroregion",
        placeholder="Escriba para filtrar macroregiones...",
        busca_label="Buscar macroregión",
    )
    if macros_sel:
        df = df[df["macroregion"].isin(macros_sel)]

    # 3) Región — filtro com busca (~20 opções)
    regions_disp = sorted(df["region"].dropna().unique().tolist())
    regions_sel = filtro_busca(
        label="Región",
        icone="📍",
        opcoes=regions_disp,
        default=[],
        key="ac_region",
        placeholder="Escriba para filtrar regiones...",
        busca_label="Buscar región",
    )
    if regions_sel:
        df = df[df["region"].isin(regions_sel)]

    # 4) Localidad — filtro com busca (muitas opções)
    locs_disp = sorted(df["localidad"].dropna().unique().tolist())
    locs_sel = filtro_busca(
        label="Localidad",
        icone="🏘️",
        opcoes=locs_disp,
        default=[],
        key="ac_localidad",
        placeholder="Escriba para filtrar localidades...",
        busca_label="Buscar localidad",
    )
    if locs_sel:
        df = df[df["localidad"].isin(locs_sel)]

    # 5) Tipo de Ensayo — extraído del prefijo del código (PDP, ECR, REDES, etc.)
    if not df.empty and "Ensayo" in df.columns:
        df["_tipo_ensayo"] = df["Ensayo"].str.extract(r"^([A-Za-z]+)", expand=False)
        tipos_disp = sorted(df["_tipo_ensayo"].dropna().unique().tolist())
        tipos_sel = filtro_busca(
            label="Tipo de Ensayo",
            icone="🏷️",
            opcoes=tipos_disp,
            default=[],
            key="ac_tipo_ensayo",
            placeholder="Escriba para filtrar tipos...",
            busca_label="Buscar tipo",
        )
        if tipos_sel:
            df = df[df["_tipo_ensayo"].isin(tipos_sel)]
        df = df.drop(columns=["_tipo_ensayo"], errors="ignore")

    # 6) Ensayo — depende del Tipo de Ensayo seleccionado
    ensayos_disp = sorted(df["Ensayo"].dropna().unique().tolist())
    ensayos_sel = filtro_busca(
        label="Ensayo",
        icone="🧪",
        opcoes=ensayos_disp,
        default=[],
        key="ac_ensayo",
        placeholder="Escriba para filtrar ensayos...",
        busca_label="Buscar ensayo",
    )
    if ensayos_sel:
        df = df[df["Ensayo"].isin(ensayos_sel)]

    # 7) Fecha de siembra — Temprano / Tardío
    if "fecha_de_siembra" in df.columns:
        fechas_disp = sorted(df["fecha_de_siembra"].dropna().unique().tolist())
        fechas_sel = filtro_busca(
            label="Fecha de siembra",
            icone="🌾",
            opcoes=fechas_disp,
            default=[],
            key="ac_fecha_siembra",
            placeholder="Escriba para filtrar...",
            busca_label="Buscar fecha de siembra",
        )
        if fechas_sel:
            df = df[df["fecha_de_siembra"].isin(fechas_sel)]

    # 8) Potencial — filtro con busca
    if "potencial" in df.columns:
        potenciales_disp = sorted(df["potencial"].dropna().unique().tolist())
        potenciales_sel = filtro_busca(
            label="Potencial",
            icone="⚡",
            opcoes=potenciales_disp,
            default=[],
            key="ac_potencial",
            placeholder="Escriba para filtrar...",
            busca_label="Buscar potencial",
        )
        if potenciales_sel:
            df = df[df["potencial"].isin(potenciales_sel)]

    # 9) Genotipos — filtra el conjunto Y destaca visualmente los seleccionados
    genos_disp = sorted(df["genotipo"].dropna().unique().tolist()) if not df.empty else []
    genos_destaque = filtro_busca(
        label="Genotipos",
        icone="🌱",
        opcoes=genos_disp,
        default=[],
        key="ac_geno_destaque",
        placeholder="Escriba para filtrar cultivares...",
        busca_label="Buscar cultivar",
    )
    if genos_destaque:
        df = df[df["genotipo"].isin(genos_destaque)]

# Para compatibilidade con secciones futuras que usan destaque único
geno_destaque = genos_destaque[0] if genos_destaque else None

# ── Aviso se filtros zerarem o df ────────────────────────────────────────────
if df.empty:
    st.warning("⚠️ Los filtros seleccionados no devuelven ningún registro. "
               "Ajuste los filtros en el panel lateral.")
    st.stop()

# Resumo do filtro atual (linha discreta no topo)
fechas_resumo = ", ".join(sorted(df["fecha_de_siembra"].dropna().unique())) if "fecha_de_siembra" in df.columns else "—"
caption_dark(
    f"📊 **{len(df):,}** registros · **{df['Ensayo'].nunique()}** ensayos · "
    f"**{df['localidad'].nunique()}** localidades · "
    f"**{df['genotipo'].nunique()}** cultivares · "
    f"**{', '.join(campanhas_sel) if campanhas_sel else 'sin campaña'}** · "
    f"**{fechas_resumo}**"
)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 1 — AUDITORÍA
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Auditoría",
    "¿Cuáles son los datos por ensayo?",
    "Visión individual de cada observación. Use para auditar y conferir los datos "
    "antes del análisis.",
)

# ── Selector de Producción Relativa ──────────────────────────────────────────
col_ref, col_test = st.columns([2, 2])

with col_ref:
    base_rel = st.selectbox(
        "Base de Producción Relativa",
        options=["Promedio general del ensayo", "Mayor rendimiento", "Cultivar de referencia"],
        index=0,
    )
    abrir_modal = st.button("ℹ️ ¿Cómo se calcula?")

with col_test:
    if base_rel == "Cultivar de referencia":
        cultivares_disp = sorted(df["genotipo"].dropna().unique().tolist())
        if cultivares_disp:
            cultivar_ref = st.selectbox(
                "Seleccione el cultivar de referencia",
                options=cultivares_disp,
            )
        else:
            st.warning("Ningún cultivar disponible en los filtros actuales.")
            cultivar_ref = None
    else:
        cultivar_ref = None

# Modal explicativo (st.dialog disponível em Streamlit ≥1.35)
if abrir_modal:
    @st.dialog("¿Cómo se calcula la Producción Relativa?", width="large")
    def _explicacao_prod_rel():
        st.markdown("""
La **Producción Relativa (%)** compara el rendimiento de cada cultivar con una
referencia, calculada **dentro de cada ensayo** (Ensayo + localidad + campaña).

Esto significa que cada cultivar se compara con los materiales que estuvieron
plantados *en el mismo ambiente* — no con el promedio global de toda la base.
Es la forma correcta de comparar materiales en ensayos multiambiente.

---

### 📐 Fórmula general

```
Producción Relativa (%) = (rendimiento del cultivar / referencia del ensayo) × 100
```

### 🔢 Las 3 opciones de referencia

**1. Promedio general del ensayo** (default)
La referencia es el **promedio** del rendimiento de todos los materiales de aquel ensayo.
Ej: si el ensayo tuvo media de 100 qq/ha y el cultivar X rindió 110 qq/ha → Prod. Rel. = **110%**.

**2. Mayor rendimiento**
La referencia es el **mejor** material de aquel ensayo.
Ej: si el mejor del ensayo rindió 120 qq/ha y el cultivar X rindió 110 qq/ha → Prod. Rel. = **91,7%**.
Todos los materiales tendrán Prod. Rel. ≤ 100%.

**3. Cultivar de referencia**
La referencia es el **rendimiento del cultivar seleccionado**, dentro de cada ensayo.
Ej: si elige `ST 9939 VIP3` como referencia y en un ensayo rindió 100 qq/ha,
todos los demás cultivares de ese ensayo se comparan con esos 100.

> ⚠️ Si el cultivar de referencia **no estuvo presente** en algún ensayo,
> las filas de ese ensayo aparecerán con Prod. Relativa **vacía** (NaN).

---

### 🧪 Ejemplo práctico

Considere un ensayo con 3 cultivares:

| Cultivar | Rendimiento |
|---|---|
| A | 80 qq/ha |
| B | 100 qq/ha |
| C | 120 qq/ha |
| **Promedio** | **100 qq/ha** |

**Con base "Promedio general del ensayo"** (ref = 100):
- A → 80%, B → 100%, C → 120%

**Con base "Mayor rendimiento"** (ref = 120):
- A → 66,7%, B → 83,3%, C → 100%

**Con base "Cultivar de referencia"** (ref = B = 100):
- A → 80%, B → 100%, C → 120%

---

### 🔄 Relación con la Sección "Desempeño"

Esta tabla (Auditoría) muestra la Prod. Relativa **de cada observación individual** —
cada fila representa un cultivar en un ensayo específico.

La Sección **Desempeño** muestra la **media** de la Prod. Relativa entre todos los
ensayos del cultivar — cada fila representa un cultivar agregado.

El cálculo base es **idéntico** en ambas secciones; lo que cambia es el nivel de
agregación. Las dos secciones tienen selectores **independientes**, así que puede
elegir bases distintas en cada una.
""")
    _explicacao_prod_rel()

# ── Calcular Producción Relativa POR ENSAYO ──────────────────────────────────
GRP_ENSAYO = ["Ensayo", "localidad", "ano"]
df_aux = df.copy()

if base_rel == "Promedio general del ensayo":
    df_aux["_ref"] = df_aux.groupby(GRP_ENSAYO)["rendimiento"].transform("mean")
elif base_rel == "Mayor rendimiento":
    df_aux["_ref"] = df_aux.groupby(GRP_ENSAYO)["rendimiento"].transform("max")
elif base_rel == "Cultivar de referencia" and cultivar_ref:
    # Para cada ensayo, pega o rendimento médio do cultivar escolhido
    ref_por_ensaio = (
        df_aux[df_aux["genotipo"] == cultivar_ref]
        .groupby(GRP_ENSAYO)["rendimiento"]
        .mean()
        .reset_index()
        .rename(columns={"rendimiento": "_ref"})
    )
    df_aux = df_aux.merge(ref_por_ensaio, on=GRP_ENSAYO, how="left")
else:
    df_aux["_ref"] = df_aux.groupby(GRP_ENSAYO)["rendimiento"].transform("mean")

df_aux["prod_relativa_pct"] = np.where(
    df_aux["_ref"].notna() & (df_aux["_ref"] != 0),
    (df_aux["rendimiento"] / df_aux["_ref"] * 100).round(1),
    np.nan,
)
df_aux = df_aux.drop(columns=["_ref"], errors="ignore")

# ── Colunas para exibir ───────────────────────────────────────────────────────
COLS_AUDITORIA = [
    "ano", "Ensayo", "localidad", "region", "provincia", "macroregion",
    "genotipo", "rendimiento", "prod_relativa_pct",
    "humedad", "indice_ambiental",
    "densidad", "fecha_de_siembra", "potencial",
]
COLS_AUDITORIA = [c for c in COLS_AUDITORIA if c in df_aux.columns]

df_aud = df_aux[COLS_AUDITORIA].copy().reset_index(drop=True)

# Arredondar numéricas para visualização
for col in ["rendimiento", "humedad", "indice_ambiental"]:
    if col in df_aud.columns:
        df_aud[col] = df_aud[col].round(2)
if "densidad" in df_aud.columns:
    df_aud["densidad"] = df_aud["densidad"].round(0)

# Renomear para labels mais amigáveis
RENAMES = {
    "ano": "Campaña",
    "Ensayo": "Ensayo",
    "localidad": "Localidad",
    "region": "Región",
    "provincia": "Provincia",
    "macroregion": "Macroregión",
    "genotipo": "Cultivar",
    "rendimiento": "Rendimiento (qq/ha)",
    "prod_relativa_pct": "Prod. Relativa (%)",
    "humedad": "Humedad (%)",
    "indice_ambiental": "IA",
    "densidad": "Densidad (pl/ha)",
    "fecha_de_siembra": "Fecha de siembra",
    "potencial": "Potencial",
}
df_aud = df_aud.rename(columns=RENAMES)

ag_table(df_aud, height=420)

# Botão de exportação — embaixo da frase, em tamanho proporcional
st.markdown("<br>", unsafe_allow_html=True)
caption_dark("📥 Exporte estos datos para auditoría externa o envío al equipo de campo.")
bytes_xlsx, fn = exportar_excel({"Auditoria": df_aud}, "auditoria_ARG")
st.download_button(
    label="📥 Descargar Excel",
    data=bytes_xlsx,
    file_name=fn,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 2 — ESTADÍSTICAS DESCRIPTIVAS DEL CONJUNTO
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Conjunto",
    "¿Cómo está el experimento como un todo?",
    "Estadísticas descriptivas por variable considerando todos los ensayos filtrados.",
)


def _calcular_lsd_anova(df_in: pd.DataFrame, col_resp: str) -> tuple[float, float]:
    """
    Calcula LSD (5%) e CV(%) da ANOVA conjunta com modelo:
        y = μ + cultivar + localidad + erro

    LSD = t(α/2, gl_residuo) × √(2 × QMR / n_localidades)
    CV_ANOVA = √QMR / media_geral × 100

    Retorna (lsd, cv_anova). Se não for possível calcular, retorna (NaN, NaN).
    """
    sub = df_in[[col_resp, "genotipo", "localidad"]].dropna()
    if len(sub) < 4 or sub["genotipo"].nunique() < 2 or sub["localidad"].nunique() < 2:
        return np.nan, np.nan

    media_geral = sub[col_resp].mean()

    # Médias por (cultivar, localidad) → balanceia ensaios com replicações
    sub_agg = sub.groupby(["genotipo", "localidad"], as_index=False)[col_resp].mean()

    # Soma de quadrados manual (modelo aditivo cultivar + localidad)
    media_cult = sub_agg.groupby("genotipo")[col_resp].mean()
    media_loc  = sub_agg.groupby("localidad")[col_resp].mean()

    sub_agg = sub_agg.copy()
    sub_agg["pred"] = (
        sub_agg["genotipo"].map(media_cult)
        + sub_agg["localidad"].map(media_loc)
        - media_geral
    )
    sub_agg["resid"] = sub_agg[col_resp] - sub_agg["pred"]

    n_obs  = len(sub_agg)
    n_cult = sub_agg["genotipo"].nunique()
    n_loc  = sub_agg["localidad"].nunique()
    gl_res = n_obs - n_cult - n_loc + 1

    if gl_res <= 0:
        return np.nan, np.nan

    sq_res = (sub_agg["resid"] ** 2).sum()
    qmr = sq_res / gl_res

    if qmr <= 0 or media_geral <= 0:
        return np.nan, np.nan

    t_crit = stats.t.ppf(0.975, gl_res)
    lsd = t_crit * np.sqrt(2 * qmr / n_loc)
    cv_anova = np.sqrt(qmr) / media_geral * 100

    return float(lsd), float(cv_anova)


# ── Construir DataFrame "df_calc" com kg/ha derivado ─────────────────────────
df_calc = df.copy()

# Garante que colunas numéricas estão como float (proteção defensiva)
for col in ["rendimiento", "humedad", "densidad"]:
    if col in df_calc.columns:
        df_calc[col] = pd.to_numeric(df_calc[col], errors="coerce")

if "rendimiento" in df_calc.columns:
    df_calc["kg_ha"] = df_calc["rendimiento"] * 100  # qq/ha → kg/ha

# Variáveis a calcular (col_interna → label de exibição)
VARIAVEIS_DESC = [
    ("kg_ha",     "kg/ha"),
    ("rendimiento", "qq/ha"),
    ("humedad",   "Humedad (%)"),
    ("densidad",  "Densidad (pl/ha)"),
]
VARIAVEIS_DESC = [(c, lbl) for (c, lbl) in VARIAVEIS_DESC if c in df_calc.columns]

# Para LSD: aplicamos somente a kg/ha e qq/ha (ambos derivados do rendimiento)
COLS_LSD = {"kg_ha", "rendimiento"}

# ── Calcular estatísticas linha a linha ──────────────────────────────────────
linhas = {
    "Total observaciones":  [],
    "Media":                [],
    "Desv. estándar":       [],
    "Mínimo":               [],
    "1er Cuartil":          [],
    "Mediana":              [],
    "3er Cuartil":          [],
    "Máximo":               [],
    "CV (%)":               [],
    "LSD (5%)":             [],
    "Localidades":          [],
}

for col, _label in VARIAVEIS_DESC:
    s = df_calc[col].dropna()
    if len(s) == 0:
        # variável sem dados — preenche tudo vazio
        for k in linhas:
            linhas[k].append(np.nan)
        continue

    media   = s.mean()
    dp      = s.std()
    cv_pct  = (dp / media * 100) if media else np.nan
    n_loc   = df_calc.loc[s.index, "localidad"].nunique() if "localidad" in df_calc.columns else 0

    linhas["Total observaciones"].append(int(len(s)))
    linhas["Media"].append(media)
    linhas["Desv. estándar"].append(dp)
    linhas["Mínimo"].append(s.min())
    linhas["1er Cuartil"].append(s.quantile(0.25))
    linhas["Mediana"].append(s.median())
    linhas["3er Cuartil"].append(s.quantile(0.75))
    linhas["Máximo"].append(s.max())
    linhas["CV (%)"].append(cv_pct)

    if col in COLS_LSD:
        lsd_val, _ = _calcular_lsd_anova(df_calc, col)
        linhas["LSD (5%)"].append(lsd_val)
    else:
        linhas["LSD (5%)"].append(np.nan)

    linhas["Localidades"].append(int(n_loc))

# Montagem do DataFrame final
df_desc = pd.DataFrame(linhas, index=[lbl for _, lbl in VARIAVEIS_DESC]).T
df_desc.index.name = "Medida"
df_desc = df_desc.reset_index()

# ── Formatação para exibição (números com 2 casas, ou — se NaN) ──────────────
def _fmt(v):
    """Formata número em pt-BR (1.234,56). NaN vira '—'. Inteiros sem decimais."""
    if pd.isna(v):
        return "—"
    if isinstance(v, (int, np.integer)):
        return f"{int(v):,}".replace(",", ".")
    # float — verifica se é "inteiro disfarçado" (ex: 100.0)
    if float(v).is_integer():
        return f"{int(v):,}".replace(",", ".")
    return f"{v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

df_desc_show = df_desc.copy()
for col in df_desc_show.columns:
    if col == "Medida":
        continue
    df_desc_show[col] = df_desc[col].apply(_fmt)

# Exibe a tabela
ag_table(df_desc_show, height=400)

# ── Textos explicativos ──────────────────────────────────────────────────────
st.markdown("<br>", unsafe_allow_html=True)
caption_dark(
    "ℹ️ **CV (%) de esta tabla** = Desv. estándar ÷ Media × 100, calculado sobre todas "
    "las observaciones brutas. Incluye la variación entre cultivares, entre localidades "
    "y el error experimental — por eso tiende a ser mayor. Para evaluar la calidad del "
    "experimento, use el **CV de la ANOVA** que aparecerá más adelante en la Tabla de "
    "Presentación, que descuenta los efectos de cultivar y localidad, reteniendo apenas "
    "el error residual."
)
caption_dark(
    "ℹ️ **LSD (5%)** — Si la diferencia de rendimiento entre dos cultivares es mayor que "
    "este valor, ella es real y no fruto del azar (95% de confianza). Técnicamente: "
    "Diferencia Mínima Significativa = t(α/2, gl_residuo) × √(2 × QMR / n° de localidades), "
    "donde QMR es el Cuadrado Medio del Residuo de la ANOVA conjunta "
    "(modelo: y = μ + cultivar + localidad + error)."
)

# ── Botão de exportação ──────────────────────────────────────────────────────
st.markdown("<br>", unsafe_allow_html=True)
caption_dark("📥 Exporte la tabla descriptiva para análisis externo.")
bytes_xlsx_desc, fn_desc = exportar_excel(
    {"Estadisticas_Descriptivas": df_desc_show},
    "descriptiva_ARG",
)
st.download_button(
    label="📥 Descargar Excel",
    data=bytes_xlsx_desc,
    file_name=fn_desc,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="dl_descriptiva",
)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 3 — PRODUCCIÓN × HUMEDAD DE COSECHA
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Producción × Humedad de cosecha",
    "¿Cómo se posiciona cada material según la humedad de cosecha?",
    "Compare cultivares por humedad media de cosecha y rendimiento — identifique "
    "qué materiales logran alto rendimiento manteniendo niveles óptimos de humedad.",
)

with st.popover("ℹ️ Cómo interpretar · Producción × Humedad", use_container_width=False):
    st.markdown("""
**📌 Lo que muestra este gráfico**

Cada punto es un cultivar. La posición horizontal representa la **humedad media de cosecha (%)**
del material en el conjunto filtrado. La posición vertical representa el **rendimiento medio (qq/ha)**.
El tamaño del punto indica la **cantidad de observaciones** del cultivar — puntos más grandes son más confiables.

---

**📐 Cómo leer**

- **Eje X → Humedad (%)** — humedad media de cosecha del cultivar
- **Eje Y → Rendimiento (qq/ha)** — promedio de rendimiento en las localidades filtradas
- **Color del punto**:
  - 🟢 **Verde** — cultivares STINE
  - 🟠 **Naranja** — cultivares destacados en la barra lateral (no STINE)
  - ⚪ **Gris** — demás cultivares
- **Tamaño del punto** — proporcional a la **cantidad de observaciones** del cultivar.
  Cultivares con muchos ensayos aparecen como puntos grandes (más confiables
  estadísticamente); cultivares con 1 o 2 mediciones aparecen como puntos pequeños
  (la posición es referencial, conviene interpretar con cautela).

---

**💡 Qué observar**

- **Cultivares en la parte superior izquierda** (alto rendimiento, baja humedad) → ideales: alta productividad con cosecha temprana posible
- **Cultivares en la parte superior derecha** (alto rendimiento, alta humedad) → buenos materiales pero requieren secado o cosecha tardía
- **Tendencia descendente** → en este conjunto, los cultivares con menor humedad rinden más (ambiente que premia ciclos cortos)
- **Tendencia ascendente** → cultivares más tardíos (con humedad mayor en cosecha) rinden más
- **Tendencia plana** → la humedad no explica las diferencias de rendimiento — otros factores dominan

---

**⚠️ Notas sobre los datos**

La columna humedad tiene cobertura parcial en la base. Cultivares con pocas mediciones pueden aparecer
con posición poco confiable. La cobertura actual se muestra arriba del gráfico.
""")

# ── Cálculo ──────────────────────────────────────────────────────────────────
df_hum = (
    df[df["rendimiento"].notna() & df["humedad"].notna()]
    .groupby("genotipo")
    .agg(
        media_qq    = ("rendimiento", "mean"),
        humedad_med = ("humedad",    "mean"),
        n_obs       = ("rendimiento", "count"),
    )
    .reset_index()
)
df_hum["media_qq"]    = df_hum["media_qq"].round(2)
df_hum["humedad_med"] = df_hum["humedad_med"].round(2)

# Cobertura
n_cult_total      = df["genotipo"].nunique()
n_cult_com_humed  = len(df_hum)
pct_cult          = (n_cult_com_humed / n_cult_total * 100) if n_cult_total else 0
n_obs_total       = len(df)
n_obs_com_humed   = df["humedad"].notna().sum()
pct_obs           = (n_obs_com_humed / n_obs_total * 100) if n_obs_total else 0

caption_dark(
    f"📊 Cobertura de humedad: **{n_cult_com_humed}/{n_cult_total}** cultivares "
    f"(**{pct_cult:.1f}%**) y **{n_obs_com_humed:,}/{n_obs_total:,}** observaciones "
    f"(**{pct_obs:.1f}%**)."
)

if df_hum.empty:
    st.warning("⚠️ No hay observaciones con humedad y rendimiento simultáneamente "
               "en el filtro actual.")
else:
    # Coluna auxiliar: é STINE? é destacado?
    df_hum["empresa"]    = df_hum["genotipo"].apply(_empresa_de)
    df_hum["es_stine"]   = df_hum["empresa"] == "ST"
    df_hum["destacado"]  = df_hum["genotipo"].isin(genos_destaque) if genos_destaque else False

    # Tamanho do ponto — proporcional ao N (entre 8 e 24)
    n_min = df_hum["n_obs"].min()
    n_max = df_hum["n_obs"].max()
    if n_max > n_min:
        df_hum["tam"] = 8 + (df_hum["n_obs"] - n_min) / (n_max - n_min) * 16
    else:
        df_hum["tam"] = 14

    fig_hum = go.Figure()

    # Grupo 1a — Não Stine, NÃO destacados (cinza)
    df_outros_nao_dest = df_hum[~df_hum["es_stine"] & ~df_hum["destacado"]]
    if not df_outros_nao_dest.empty:
        fig_hum.add_trace(go.Scatter(
            x=df_outros_nao_dest["humedad_med"],
            y=df_outros_nao_dest["media_qq"],
            mode="markers",
            name="Otros",
            marker=dict(
                color="#AEB6BF",
                size=df_outros_nao_dest["tam"],
                line=dict(color="#888", width=1),
                opacity=0.75,
            ),
            text=df_outros_nao_dest["genotipo"],
            customdata=np.stack([df_outros_nao_dest["n_obs"]], axis=-1),
            hovertemplate=(
                "<b>%{text}</b><br>"
                "Humedad media: %{x:.2f}%<br>"
                "Rendimiento medio: %{y:.2f} qq/ha<br>"
                "N observaciones: %{customdata[0]}<extra></extra>"
            ),
        ))

    # Grupo 1b — Não Stine, DESTACADOS (laranja com label)
    df_outros_dest = df_hum[~df_hum["es_stine"] & df_hum["destacado"]]
    if not df_outros_dest.empty:
        fig_hum.add_trace(go.Scatter(
            x=df_outros_dest["humedad_med"],
            y=df_outros_dest["media_qq"],
            mode="markers+text",
            name="Destacados",
            text=df_outros_dest["genotipo"],
            textposition="top center",
            textfont=dict(size=12, color="#1A1A1A", weight="bold"),
            marker=dict(
                color="#F39C12",  # laranja — destaque visual
                size=df_outros_dest["tam"],
                line=dict(color="#B9770E", width=2.5),
                opacity=0.95,
            ),
            customdata=np.stack([df_outros_dest["n_obs"]], axis=-1),
            hovertemplate=(
                "<b>%{text}</b><br>"
                "Humedad media: %{x:.2f}%<br>"
                "Rendimiento medio: %{y:.2f} qq/ha<br>"
                "N observaciones: %{customdata[0]}<extra></extra>"
            ),
        ))

    # Grupo 2 — STINE (verde, sempre com label)
    df_stine = df_hum[df_hum["es_stine"]]
    if not df_stine.empty:
        fig_hum.add_trace(go.Scatter(
            x=df_stine["humedad_med"],
            y=df_stine["media_qq"],
            mode="markers+text",
            name="STINE",
            text=df_stine["genotipo"],
            textposition="top center",
            textfont=dict(size=12, color="#1A1A1A", weight="bold"),
            marker=dict(
                color=COR_STINE,
                size=df_stine["tam"],
                line=dict(
                    color=df_stine["destacado"].map({True: "#0E5A2E", False: "#1E8449"}),
                    width=df_stine["destacado"].map({True: 2.5, False: 1.5}),
                ),
                opacity=0.95,
            ),
            customdata=np.stack([df_stine["n_obs"]], axis=-1),
            hovertemplate=(
                "<b>%{text}</b><br>"
                "Humedad media: %{x:.2f}%<br>"
                "Rendimiento medio: %{y:.2f} qq/ha<br>"
                "N observaciones: %{customdata[0]}<extra></extra>"
            ),
        ))

    # Linha de tendência (regressão linear simples — igual BR)
    if len(df_hum) >= 3:
        x_tr = df_hum["humedad_med"].values
        y_tr = df_hum["media_qq"].values
        z    = np.polyfit(x_tr, y_tr, 1)
        p    = np.poly1d(z)
        x_line = np.linspace(x_tr.min(), x_tr.max(), 100)
        fig_hum.add_trace(go.Scatter(
            x=x_line, y=p(x_line),
            mode="lines",
            name="Tendencia",
            line=dict(color="#AAAAAA", width=1.5, dash="dash"),
            hoverinfo="skip",
        ))

    fig_hum.update_layout(
        height=550,
        plot_bgcolor="#F5F5F5", paper_bgcolor="#FFFFFF",
        font=dict(family="Helvetica Neue, sans-serif", size=13, color="#111111"),
        xaxis=dict(
            title=dict(text="<b>Humedad media de cosecha (%)</b>",
                       font=dict(size=14, color="#111111")),
            tickfont=dict(size=12, color="#111111", weight="bold"),
            gridcolor="#FFFFFF", gridwidth=1.5,
            zeroline=False,
            showline=True, linecolor="#CCCCCC", linewidth=1,
        ),
        yaxis=dict(
            title=dict(text="<b>Rendimiento medio (qq/ha)</b>",
                       font=dict(size=14, color="#111111")),
            tickfont=dict(size=12, color="#111111", weight="bold"),
            gridcolor="#FFFFFF", gridwidth=1.5,
            zeroline=False,
            showline=True, linecolor="#CCCCCC", linewidth=1,
        ),
        legend=dict(
            title=dict(text="<b>Empresa</b>", font=dict(size=13, color="#111111")),
            orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0,
            font=dict(size=13, color="#111111", weight="bold"),
        ),
        margin=dict(t=60, b=60, l=70, r=40),
    )

    st.plotly_chart(fig_hum, use_container_width=True)

    caption_dark(
        "ℹ️ Cada punto = un cultivar (media en el conjunto filtrado). "
        "**Tamaño del punto** = proporcional al N de observaciones — "
        "puntos más grandes son más confiables; puntos pequeños indican cultivares "
        "con pocas mediciones (interpretar con cautela). "
        "**STINE en verde** · **destacados en la barra lateral en naranja** · "
        "otros en gris."
    )

    # ── Botão de exportação ──────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    caption_dark("📥 Exporte la tabla con los datos del gráfico.")

    df_hum_export = df_hum[["genotipo", "empresa", "n_obs", "humedad_med", "media_qq"]].copy()
    df_hum_export = df_hum_export.rename(columns={
        "genotipo":    "Cultivar",
        "empresa":     "Empresa",
        "n_obs":       "N observaciones",
        "humedad_med": "Humedad media (%)",
        "media_qq":    "Rendimiento medio (qq/ha)",
    })
    df_hum_export = df_hum_export.sort_values("Rendimiento medio (qq/ha)", ascending=False)

    bytes_xlsx_hum, fn_hum = exportar_excel(
        {"Humedad_x_Rendimiento": df_hum_export},
        "humedad_rendimiento_ARG",
    )
    st.download_button(
        label="📥 Descargar Excel",
        data=bytes_xlsx_hum,
        file_name=fn_hum,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_humedad_rend",
    )

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 4 — DESEMPEÑO POR CULTIVAR
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Desempeño",
    "¿Cómo se comportó cada material en el conjunto?",
    "Estadísticas descriptivas agrupadas por cultivar. Evalúe consistencia, "
    "variabilidad y desempeño relativo entre localidades.",
)

with st.popover("ℹ️ Cómo interpretar · Leyenda", use_container_width=False):
    st.markdown("""
**📌 Lo que muestra esta tabla**

Una fila por cultivar, con estadísticas descriptivas calculadas a partir de todas las
observaciones de aquel material en el conjunto filtrado.

---

**📊 Columnas**

- **Cultivar** — identificación del material
- **Localidades** — cantidad de localidades distintas en las que el cultivar fue evaluado
- **N** — cantidad total de observaciones (filas) del cultivar
- **Media (kg/ha)** — promedio de rendimiento del cultivar (en kg/ha)
- **Prod. Relativa (%)** — rendimiento del cultivar en relación a la base seleccionada
  arriba (promedio del ensayo, mayor rendimiento o cultivar de referencia), calculada
  por (Ensayo + localidad + año) y luego promediada entre los ensayos.
  Valores > 100% indican desempeño superior a la base; < 100% indican inferior
- **DP** — desvío estándar (en kg/ha) — mide la variabilidad de los valores
- **CV (%)** — coeficiente de variación (DP/Media × 100) — variabilidad relativa
- **Mínimo / Q1 / Mediana / Q3 / Máximo** — distribución completa de los rendimientos
  del cultivar (en kg/ha)

---

**💡 Cómo identificar materiales destacados**

- **Alta Prod. Relativa + bajo CV** → material con desempeño superior **y consistente**
- **Alta Prod. Relativa + alto CV** → material que rinde mucho en algunas localidades
  pero es inestable
- **Media Prod. Relativa + bajo CV** → material consistente pero sin gran destaque
- **Bajo Prod. Relativa + alto CV** → material inferior y variable — no recomendable
- **Pocas localidades (Locales < 10)** → datos poco confiables; interpretar con cautela
""")

# ── Selector de Producción Relativa (independiente de la Sección 1) ──────────
col_ref_dp, col_test_dp = st.columns([2, 2])

with col_ref_dp:
    base_rel_dp = st.selectbox(
        "Base de Producción Relativa",
        options=["Promedio general del ensayo", "Mayor rendimiento", "Cultivar de referencia"],
        index=0,
        key="dp_base_rel",
    )
    abrir_modal_dp = st.button("ℹ️ ¿Cómo se calcula?", key="dp_btn_modal")

with col_test_dp:
    if base_rel_dp == "Cultivar de referencia":
        cultivares_disp_dp = sorted(df["genotipo"].dropna().unique().tolist())
        if cultivares_disp_dp:
            cultivar_ref_dp = st.selectbox(
                "Seleccione el cultivar de referencia",
                options=cultivares_disp_dp,
                key="dp_cultivar_ref",
            )
        else:
            st.warning("Ningún cultivar disponible en los filtros actuales.")
            cultivar_ref_dp = None
    else:
        cultivar_ref_dp = None

# Modal explicativo (reutilizando o mesmo conteúdo da Seção 1)
if abrir_modal_dp:
    @st.dialog("¿Cómo se calcula la Producción Relativa?", width="large")
    def _explicacao_prod_rel_dp():
        st.markdown("""
La **Producción Relativa (%)** compara el rendimiento de cada cultivar con una
referencia, calculada **dentro de cada ensayo** (Ensayo + localidad + campaña),
y luego se promedia entre los ensayos en los que el cultivar apareció.

Esto significa que cada cultivar se compara con los materiales que estuvieron
plantados *en el mismo ambiente* — no con el promedio global de toda la base.
Es la forma correcta de comparar materiales en ensayos multiambiente.

---

### 📐 Fórmula general

```
Producción Relativa (%) = (rendimiento del cultivar / referencia del ensayo) × 100
```

Después se calcula la **media** de la Prod. Relativa del cultivar entre todos los
ensayos en los que apareció.

### 🔢 Las 3 opciones de referencia

**1. Promedio general del ensayo** (default)
La referencia es el **promedio** del rendimiento de todos los materiales de aquel ensayo.

**2. Mayor rendimiento**
La referencia es el **mejor** material de aquel ensayo.
Todos los cultivares tendrán Prod. Relativa ≤ 100%.

**3. Cultivar de referencia**
La referencia es el **rendimiento del cultivar seleccionado**, dentro de cada ensayo.

> ⚠️ Si el cultivar de referencia **no estuvo presente** en algún ensayo,
> ese ensayo se excluye del cálculo del cultivar comparado.

---

### 🔄 Relación con la Sección "Auditoría"

Esta tabla (Desempeño) muestra la **media** de la Prod. Relativa entre todos los
ensayos del cultivar — cada fila representa un cultivar agregado.

La Sección **Auditoría** muestra la Prod. Relativa **de cada observación individual** —
cada fila representa un cultivar en un ensayo específico.

El cálculo base es **idéntico** en ambas secciones; lo que cambia es el nivel de
agregación. Las dos secciones tienen selectores **independientes**, así que puede
elegir bases distintas en cada una.
""")
    _explicacao_prod_rel_dp()

# ── Cálculo da tabela ────────────────────────────────────────────────────────
df_dp = df.copy()
df_dp["kg_ha"] = pd.to_numeric(df_dp["rendimiento"], errors="coerce") * 100

# Calcula prod. relativa POR ENSAYO segundo a base escolhida no seletor
GRP_ENSAYO_DP = ["Ensayo", "localidad", "ano"]

if base_rel_dp == "Promedio general del ensayo":
    df_dp["_ref"] = df_dp.groupby(GRP_ENSAYO_DP)["kg_ha"].transform("mean")
elif base_rel_dp == "Mayor rendimiento":
    df_dp["_ref"] = df_dp.groupby(GRP_ENSAYO_DP)["kg_ha"].transform("max")
elif base_rel_dp == "Cultivar de referencia" and cultivar_ref_dp:
    ref_por_ensaio_dp = (
        df_dp[df_dp["genotipo"] == cultivar_ref_dp]
        .groupby(GRP_ENSAYO_DP)["kg_ha"]
        .mean()
        .reset_index()
        .rename(columns={"kg_ha": "_ref"})
    )
    df_dp = df_dp.merge(ref_por_ensaio_dp, on=GRP_ENSAYO_DP, how="left")
else:
    df_dp["_ref"] = df_dp.groupby(GRP_ENSAYO_DP)["kg_ha"].transform("mean")

df_dp["prod_rel_pct"] = np.where(
    df_dp["_ref"].notna() & (df_dp["_ref"] != 0),
    (df_dp["kg_ha"] / df_dp["_ref"] * 100),
    np.nan,
)

# Agrega por cultivar
df_desemp = (
    df_dp[df_dp["kg_ha"].notna()]
    .groupby("genotipo")
    .agg(
        Localidades   = ("localidad",     "nunique"),
        N             = ("kg_ha",         "count"),
        Media_kgha    = ("kg_ha",         "mean"),
        Prod_Rel_pct  = ("prod_rel_pct",  "mean"),
        DP            = ("kg_ha",         "std"),
        Minimo        = ("kg_ha",         "min"),
        Q1            = ("kg_ha",         lambda s: s.quantile(0.25)),
        Mediana       = ("kg_ha",         "median"),
        Q3            = ("kg_ha",         lambda s: s.quantile(0.75)),
        Maximo        = ("kg_ha",         "max"),
    )
    .reset_index()
    .rename(columns={"genotipo": "Cultivar"})
)
df_desemp["CV_pct"] = (df_desemp["DP"] / df_desemp["Media_kgha"] * 100)

# Ordena por Prod. Relativa decrescente (default)
df_desemp = df_desemp.sort_values("Prod_Rel_pct", ascending=False).reset_index(drop=True)

# Arredonda valores numéricos pra exibição
for col in ["Media_kgha", "Prod_Rel_pct", "DP", "CV_pct", "Minimo", "Q1", "Mediana", "Q3", "Maximo"]:
    df_desemp[col] = df_desemp[col].round(1)

# Renomeia para exibição (ordem final das colunas)
df_desemp_show = df_desemp.rename(columns={
    "Media_kgha":   "Media (kg/ha)",
    "Prod_Rel_pct": "Prod. Relativa (%)",
    "CV_pct":       "CV (%)",
    "Minimo":       "Mínimo",
    "Maximo":       "Máximo",
})[[
    "Cultivar", "Localidades", "N", "Media (kg/ha)", "Prod. Relativa (%)",
    "DP", "CV (%)", "Mínimo", "Q1", "Mediana", "Q3", "Máximo",
]]

# Exibe a tabela
ag_table(df_desemp_show, height=min(600, 80 + len(df_desemp_show) * 36))

# ── Botão de exportação ──────────────────────────────────────────────────────
st.markdown("<br>", unsafe_allow_html=True)
caption_dark("📥 Exporte la tabla de desempeño por cultivar para análisis externo.")

bytes_xlsx_dp, fn_dp = exportar_excel(
    {"Desempeno_por_Cultivar": df_desemp_show},
    "desempeno_cultivar_ARG",
)
st.download_button(
    label="📥 Descargar Excel",
    data=bytes_xlsx_dp,
    file_name=fn_dp,
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="dl_desempeno_cultivar",
)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 5 — RANKING LOLLIPOP (con fajas horizontales por grupo estadístico LSD)
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Ranking",
    "¿Cuáles son los cultivares con mayor rendimiento medio?",
    "Visualización tipo lollipop ordenada por rendimiento medio. Permite identificar "
    "rápidamente los materiales líderes y comparar su distancia frente al promedio del conjunto.",
)

with st.popover("ℹ️ Cómo interpretar · Ranking", use_container_width=False):
    st.markdown("""
**📌 Lo que muestra este gráfico**

Un ranking visual de cultivares ordenados por rendimiento medio. Cada cultivar aparece
como un "lollipop" — una línea horizontal terminada en un círculo, donde la posición
del círculo en el eje X indica el rendimiento medio de aquel material en el conjunto filtrado.

---

**📐 Cómo leer**

- **Eje X → Rendimiento medio (qq/ha o kg/ha según la opción de arriba)**
- **Eje Y → Cultivares**, ordenados de mayor a menor rendimiento
- **Línea vertical tracejada** — promedio del conjunto filtrado (referencia)
- **Color del lollipop**:
  - 🟢 **Verde** — cultivares STINE
  - 🟠 **Naranja** — cultivares destacados en la barra lateral (no STINE)
  - ⚪ **Gris** — demás cultivares
- **Etiqueta a la derecha** — valor del rendimiento medio
- **Fajas verticales coloreadas** (opcional) — cada color marca un **grupo estadísticamente equivalente** según el LSD. Cultivares cuyo lollipop **termina dentro de la misma faja** no difieren significativamente entre sí (95% de confianza). Cultivares en fajas distintas son **estadísticamente diferentes**.

---

**🎨 Colores de los grupos**

- 🟢 **Verde** — Grupo 1 (líder y equivalentes)
- 🔵 **Azul** — Grupo 2
- 🟣 **Morado** — Grupo 3
- 🟢 **Turquesa** — Grupo 4
- 🟡 **Dorado** — Grupo 5 (y siguientes, cíclico)

Sobre cada faja aparece el identificador (G1, G2…) y la cantidad de cultivares del grupo.

---

**💡 Qué observar**

- **Cultivares con lollipop largo a la derecha de la línea de promedio** → desempeño superior al conjunto
- **Cultivares con lollipop a la izquierda de la línea** → desempeño inferior al promedio
- **Lollipops que terminan en la misma faja (mismo color)** → diferencias entre ellos pueden ser fruto del azar
- **Lollipops en fajas distintas** → diferencias estadísticamente reales al 95% de confianza
- **Posición de los STINE en el ranking** → cómo el portafolio Stine se compara con la competencia

---

**📐 Sobre el LSD (Diferencia Mínima Significativa)**

LSD = t(α/2, gl_residuo) × √(2 × QMR / n_localidades), donde QMR es el Cuadrado Medio del Residuo
de la ANOVA conjunta (modelo: y = μ + cultivar + localidad + error). Es el mismo LSD calculado
en la Sección Conjunto.

---

**⚠️ Notas sobre la visualización**

- **Todos los cultivares** del conjunto filtrado se muestran. La altura del gráfico se ajusta automáticamente.
- **Nombres a la izquierda** vienen coloreados por categoría: verde para STINE, naranja para destacados, gris para los demás.
- **Etiqueta a la derecha** muestra el rendimiento medio y, entre paréntesis, la cantidad de observaciones — cultivares con pocas mediciones tendrán posición referencial.
- **Cantidad de grupos** depende del LSD y de la variabilidad del conjunto: conjuntos más homogéneos generan menos grupos.
""")

# ── Controles del gráfico ────────────────────────────────────────────────────
col_unidad, col_lsd = st.columns(2)

with col_unidad:
    usar_kgha = st.checkbox(
        "Mostrar en kg/ha",
        value=False,
        key="rk_usar_kgha",
        help="Convierte los valores de qq/ha a kg/ha (multiplicando por 100).",
    )

with col_lsd:
    mostrar_lsd = st.checkbox(
        "Mostrar grupos estadísticos (LSD 5%)",
        value=True,
        key="rk_mostrar_lsd",
        help="Resalta con fajas de colores los grupos de cultivares estadísticamente equivalentes "
             "según el LSD. Cultivares en la misma faja no difieren significativamente.",
    )

unidade_label = "kg/ha" if usar_kgha else "qq/ha"
fator = 100 if usar_kgha else 1

# ── Calcular LSD (5%) sobre el rendimiento — usado para la faja de equivalencia
try:
    lsd_qq, _cv_anova_rk = _calcular_lsd_anova(df, "rendimiento")
except Exception:
    lsd_qq = np.nan

lsd_unidade = (lsd_qq * fator) if (lsd_qq is not None and not np.isnan(lsd_qq)) else None

# ── Cálculo do ranking — todos los cultivares filtrados ──────────────────────
df_rk = (
    df[df["rendimiento"].notna()]
    .groupby("genotipo")
    .agg(
        media     = ("rendimiento", "mean"),
        n_obs     = ("rendimiento", "count"),
        n_loc     = ("localidad",   "nunique"),
    )
    .reset_index()
)
df_rk["media"] = (df_rk["media"] * fator).round(2)
df_rk["empresa"]   = df_rk["genotipo"].apply(_empresa_de)
df_rk["es_stine"]  = df_rk["empresa"] == "ST"
df_rk["destacado"] = df_rk["genotipo"].isin(genos_destaque) if genos_destaque else False

df_rk = df_rk.sort_values("media", ascending=False).reset_index(drop=True)
df_rk["rank"] = df_rk.index + 1

# Plot incluye todos los cultivares (igual que el panel BR)
df_plot = df_rk.copy()

caption_dark(
    f"📊 Mostrando los **{len(df_plot)}** cultivares del conjunto filtrado, "
    f"ordenados por rendimiento medio en **{unidade_label}**."
)

if df_plot.empty:
    st.warning("⚠️ No hay cultivares con rendimiento medible en el filtro actual.")
else:
    promedio_conjunto = (df["rendimiento"].mean() * fator) if df["rendimiento"].notna().any() else None

    df_plot = df_plot.sort_values("media", ascending=True).reset_index(drop=True)

    def _cor_lollipop(row):
        if row["es_stine"]:
            return COR_STINE
        if row["destacado"]:
            return "#F39C12"
        return "#AEB6BF"
    df_plot["cor"] = df_plot.apply(_cor_lollipop, axis=1)

    fig_rk = go.Figure()

    for _, row in df_plot.iterrows():
        fig_rk.add_shape(
            type="line",
            x0=0, x1=row["media"],
            y0=row["genotipo"], y1=row["genotipo"],
            line=dict(color=row["cor"], width=2),
        )

    for cat, df_cat in [
        ("STINE",      df_plot[df_plot["es_stine"]]),
        ("Destacados", df_plot[~df_plot["es_stine"] & df_plot["destacado"]]),
        ("Otros",      df_plot[~df_plot["es_stine"] & ~df_plot["destacado"]]),
    ]:
        if df_cat.empty:
            continue
        # Texto a la derecha del punto: "valor (N)" — igual al panel BR
        textos = [
            f"  {v:,.1f} ({int(n)})".replace(",", "X").replace(".", ",").replace("X", ".")
            for v, n in zip(df_cat["media"], df_cat["n_obs"])
        ]
        fig_rk.add_trace(go.Scatter(
            x=df_cat["media"],
            y=df_cat["genotipo"],
            mode="markers+text",
            name=cat,
            text=textos,
            textposition="middle right",
            textfont=dict(size=11, color="#1A1A1A", weight="bold"),
            marker=dict(
                color=df_cat["cor"],
                size=14,
                line=dict(color="#333", width=1),
            ),
            customdata=np.stack([df_cat["n_obs"], df_cat["n_loc"], df_cat["rank"]], axis=-1),
            hovertemplate=(
                "<b>%{y}</b><br>"
                f"Rendimiento medio: %{{x:.2f}} {unidade_label}<br>"
                "Posición en ranking: #%{customdata[2]}<br>"
                "N observaciones: %{customdata[0]}<br>"
                "Localidades: %{customdata[1]}<extra></extra>"
            ),
        ))

    if promedio_conjunto:
        fig_rk.add_vline(
            x=promedio_conjunto,
            line=dict(color="#888", width=1.5, dash="dash"),
            annotation_text=f"Promedio: {promedio_conjunto:,.1f} {unidade_label}".replace(",", "X").replace(".", ",").replace("X", "."),
            annotation_position="top",
            annotation_font=dict(size=11, color="#555"),
        )

    # Fajas verticales por grupo estadístico (LSD 5%)
    if mostrar_lsd and lsd_unidade and not df_plot.empty:
        lsd_fmt = f"{lsd_unidade:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")

        # Etiqueta con el valor del LSD — afuera del plot (arriba a la derecha)
        # para no superponerse con cultivares cuando hay pocas filas
        fig_rk.add_annotation(
            x=1.0, xref="paper",
            y=1.0, yref="paper",
            xanchor="right", yanchor="bottom",
            yshift=4,
            text=f"<b>LSD (5%) = {lsd_fmt} {unidade_label}</b>",
            showarrow=False,
            font=dict(size=12, color="#1A1A1A"),
            bgcolor="rgba(255,255,255,0.92)",
            bordercolor="#999999",
            borderwidth=1,
            borderpad=5,
        )

        # Paleta de colores por grupo (sin rojo, sin amarillo destacado)
        PALETA_GRUPOS = [
            COR_STINE,    # G1 — líder (verde Stine)
            "#3498DB",    # G2 — azul
            "#9B59B6",    # G3 — morado
            "#1ABC9C",    # G4 — turquesa
            "#B7950B",    # G5 — dorado oscuro
            "#5D6D7E",    # G6 — gris azulado
            "#16A085",    # G7 — verde mar
        ]

        # Calcula los grupos sobre el df_rk completo (orden desc)
        df_rk_desc = df_rk.sort_values("media", ascending=False).reset_index(drop=True)
        grupos = []  # lista de dicts: {"cultivares": [...], "lider": media_lider}
        grupo_atual = []
        lider_atual = None

        for _, _row in df_rk_desc.iterrows():
            _cult  = _row["genotipo"]
            _media = _row["media"]
            if pd.isna(_media):
                continue
            if lider_atual is None:
                lider_atual  = _media
                grupo_atual  = [_cult]
            elif (lider_atual - _media) <= lsd_unidade:
                grupo_atual.append(_cult)
            else:
                grupos.append({"cultivares": grupo_atual, "lider": lider_atual})
                lider_atual  = _media
                grupo_atual  = [_cult]
        if grupo_atual:
            grupos.append({"cultivares": grupo_atual, "lider": lider_atual})

        # Dibuja una faja vertical por grupo cubriendo el rango [min, max] del grupo
        cultivares_visibles = set(df_plot["genotipo"].tolist())

        for idx_g, grupo in enumerate(grupos):
            cor = PALETA_GRUPOS[idx_g % len(PALETA_GRUPOS)]
            # Solo considera cultivares visibles para definir el rango y para mostrar el label
            cult_grupo_visiveis = [c for c in grupo["cultivares"] if c in cultivares_visibles]
            if not cult_grupo_visiveis:
                continue
            medias_grupo = df_rk[df_rk["genotipo"].isin(cult_grupo_visiveis)]["media"].dropna()
            if medias_grupo.empty:
                continue
            x_min_g = float(medias_grupo.min())
            x_max_g = float(medias_grupo.max())
            # Evita faja de ancho cero cuando el grupo tiene un solo cultivar:
            # le da un mínimo visual basado en una fracción del LSD
            if x_max_g - x_min_g < lsd_unidade * 0.05:
                pad = lsd_unidade * 0.05
                x_min_g -= pad
                x_max_g += pad

            fig_rk.add_vrect(
                x0=x_min_g, x1=x_max_g,
                fillcolor=cor,
                opacity=0.12,
                line_width=0,
                layer="below",
            )
            # Etiqueta del grupo en el tope de la faja, dentro del área del plot
            n_cult_total   = len(grupo["cultivares"])
            n_cult_visivel = len(cult_grupo_visiveis)
            n_label = (
                f"{n_cult_visivel}/{n_cult_total}"
                if n_cult_total != n_cult_visivel
                else f"{n_cult_total}"
            )
            fig_rk.add_annotation(
                x=(x_min_g + x_max_g) / 2, xref="x",
                y=1.0, yref="paper",
                yanchor="top",
                yshift=-4,
                text=f"<b>G{idx_g + 1}</b> · {n_label}",
                showarrow=False,
                font=dict(size=10, color=cor, weight="bold"),
                bgcolor="rgba(255,255,255,0.85)",
                borderpad=2,
            )

    altura = max(400, 30 + len(df_plot) * 22)

    fig_rk.update_layout(
        height=altura,
        plot_bgcolor="#F5F5F5", paper_bgcolor="#FFFFFF",
        font=dict(family="Helvetica Neue, sans-serif", size=12, color="#111111"),
        xaxis=dict(
            title=dict(text=f"<b>Rendimiento medio ({unidade_label})</b>",
                       font=dict(size=14, color="#111111")),
            tickfont=dict(size=12, color="#111111", weight="bold"),
            gridcolor="#FFFFFF", gridwidth=1.5,
            zeroline=False,
            showline=True, linecolor="#CCCCCC", linewidth=1,
        ),
        yaxis=dict(
            title="",
            automargin=True,
            showgrid=False,
            showticklabels=False,   # nombres de los cultivares vienen vía annotations coloreadas
        ),
        legend=dict(
            title=dict(text="<b>Categoría</b>", font=dict(size=12, color="#111111")),
            orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0,
            font=dict(size=12, color="#111111", weight="bold"),
        ),
        margin=dict(t=90, b=60, l=180, r=80),
    )

    # Nombres de los cultivares en el eje Y, coloreados por categoría (igual al BR)
    COR_TEXTO_CAT = {
        "STINE":      "#1E8449",  # verde Stine más oscuro para texto
        "Destacados": "#B9770E",  # naranja oscuro
        "Otros":      "#566573",  # gris medio
    }
    for _, row in df_plot.iterrows():
        if row["es_stine"]:
            cor_txt = COR_TEXTO_CAT["STINE"]
        elif row["destacado"]:
            cor_txt = COR_TEXTO_CAT["Destacados"]
        else:
            cor_txt = COR_TEXTO_CAT["Otros"]
        fig_rk.add_annotation(
            x=0, xref="paper",
            y=row["genotipo"], yref="y",
            text=f"<b>{row['genotipo']}</b>",
            showarrow=False,
            xanchor="right",
            yanchor="middle",
            xshift=-6,
            font=dict(size=11, color=cor_txt, weight="bold"),
        )

    st.plotly_chart(fig_rk, use_container_width=True)

    caption_dark(
        "ℹ️ Cada lollipop = un cultivar · etiqueta a la derecha = "
        "**rendimiento medio (N observaciones)**. Línea vertical tracejada = "
        "promedio del conjunto filtrado. **Nombres en verde** = cultivares STINE · "
        "**en naranja** = destacados · **en gris** = otros."
    )

    if mostrar_lsd and lsd_unidade:
        lider_val_info = float(df_rk["media"].max())
        n_equiv = int((df_rk["media"] >= lider_val_info - lsd_unidade).sum())
        n_total = len(df_rk)
        # Recalcula la cantidad total de grupos para informar al usuario
        df_rk_desc_info = df_rk.sort_values("media", ascending=False).reset_index(drop=True)
        n_grupos = 0
        _lider_g  = None
        for _, _r in df_rk_desc_info.iterrows():
            _m = _r["media"]
            if pd.isna(_m):
                continue
            if _lider_g is None or (_lider_g - _m) > lsd_unidade:
                n_grupos += 1
                _lider_g = _m
        lsd_fmt2  = f"{lsd_unidade:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")
        caption_dark(
            f"📐 **Grupos estadísticos (LSD 5% = {lsd_fmt2} {unidade_label})** — "
            f"el ranking se divide en **{n_grupos} grupo(s)** estadísticamente distintos. "
            f"El **Grupo 1** (verde) reúne **{n_equiv} de {n_total}** cultivar(es) equivalentes al líder al 95% de confianza. "
            f"Cultivares de la misma faja no difieren significativamente entre sí; cultivares de fajas distintas son estadísticamente diferentes."
        )
    elif mostrar_lsd and not lsd_unidade:
        caption_dark(
            "⚠️ No fue posible calcular el LSD con los datos filtrados "
            "(se requieren al menos 2 cultivares y 2 localidades con datos válidos)."
        )

    st.markdown("<br>", unsafe_allow_html=True)
    caption_dark("📥 Exporte la tabla del ranking para análisis externo.")

    df_rk_export = df_plot[["rank", "genotipo", "empresa", "n_obs", "n_loc", "media"]].copy()
    df_rk_export = df_rk_export.sort_values("rank")
    df_rk_export = df_rk_export.rename(columns={
        "rank":     "Posición",
        "genotipo": "Cultivar",
        "empresa":  "Empresa",
        "n_obs":    "N observaciones",
        "n_loc":    "Localidades",
        "media":    f"Rendimiento medio ({unidade_label})",
    })

    bytes_xlsx_rk, fn_rk = exportar_excel(
        {"Ranking": df_rk_export},
        f"ranking_{unidade_label.replace('/', '_')}_ARG",
    )
    st.download_button(
        label="📥 Descargar Excel",
        data=bytes_xlsx_rk,
        file_name=fn_rk,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_ranking",
    )

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 6 — DISTRIBUCIÓN POR CULTIVAR (Boxplot horizontal)
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Distribución",
    "¿Cómo es la distribución de rendimiento por cultivar?",
    "Visualice la variabilidad de rendimiento de cada cultivar entre ensayos. "
    "Cultivares con barras estrechas son más estables; barras largas indican "
    "alta variabilidad entre ambientes.",
)

with st.popover("ℹ️ Cómo interpretar · Distribución", use_container_width=False):
    st.markdown("""
**📌 Lo que muestra este gráfico**

Cada fila es un cultivar. La barra horizontal representa la **distribución completa**
de su rendimiento entre todos los ensayos del conjunto filtrado.

---

**🔲 Elementos de la barra**

- **Barra clara (extremos)** — rango total: del **mínimo al máximo** rendimiento observado del cultivar
- **Barra oscura (centro)** — **rango intercuartil (IQR)**: zona donde se concentra el **50% central** de las observaciones (Q1 → Q3)
- **Línea negra vertical** — **media** del cultivar, con el valor y la cantidad de observaciones (N) sobre ella

---

**⚫ Puntos individuales**

Cada punto representa **un ensayo** (una observación del cultivar en un Ensayo + localidad + campaña específicos). Pase el mouse sobre el punto para ver los detalles. Puntos muy alejados de la barra indican ensayos con comportamiento atípico — ambientes muy favorables o adversos para aquel cultivar.

---

**📐 Entendiendo cada medida**

> ⚠️ **Media y Mediana son medidas distintas y pueden contar historias diferentes sobre el mismo cultivar.** Cuando estén próximas, el desempeño es equilibrado. Cuando difieran, vale la pena investigar qué ambientes están tirando la media hacia arriba o hacia abajo.

- **Media:** suma de todos los rendimientos dividida por el número de ensayos. Puede ser "tirada" hacia arriba por un ensayo excepcional o hacia abajo por uno muy malo — no siempre representa bien el comportamiento típico.

- **Mediana (Q2):** el valor "del medio" cuando se ordenan los resultados. Representa el rendimiento "típico" del cultivar — la mitad de los ensayos rinde menos, la otra mitad rinde más. **No sufre distorsión por valores extremos.**

- **Q1 (primer cuartil):** separa el 25% de peores resultados del 75% restante. Es el **piso** — un Q1 alto significa que aun en los ambientes más adversos el cultivar sigue entregando un rendimiento razonable.

- **Q3 (tercer cuartil):** separa el 75% de mejores resultados del 25% más alto. Acima de Q3 están los ensayos donde el cultivar performó entre los mejores.

---

**🎨 Colores**

- 🟢 **Verde** — cultivares STINE
- 🟠 **Naranja** — cultivares destacados en la barra lateral
- ⚪ **Gris** — demás cultivares

---

**📊 Interpretación práctica**

- **Barra corta + media alta** → cultivar consistente y productivo — ideal para recomendación amplia
- **Barra larga** → alta variabilidad entre ensayos — puede tener adaptación específica
- **Media alta pero IQR ancho** → desempeño inestable, mayor riesgo en la recomendación
- **Punto muy alejado** → revisar si fue un ambiente atípico o un error de medición
""")

# ── Controles del gráfico ────────────────────────────────────────────────────
col_unidad_box, col_lsd_box = st.columns(2)

with col_unidad_box:
    usar_kgha_box = st.checkbox(
        "Mostrar en kg/ha",
        value=False,
        key="box_usar_kgha",
        help="Convierte los valores de qq/ha a kg/ha (multiplicando por 100).",
    )

with col_lsd_box:
    mostrar_lsd_box = st.checkbox(
        "Mostrar grupos estadísticos (LSD 5%)",
        value=True,
        key="box_mostrar_lsd",
        help="Resalta con fajas de colores los grupos de cultivares estadísticamente equivalentes "
             "según el LSD. Cultivares en la misma faja no difieren significativamente.",
    )

unidade_label_box = "kg/ha" if usar_kgha_box else "qq/ha"
fator_box = 100 if usar_kgha_box else 1

# ── LSD para el boxplot ──────────────────────────────────────────────────────
try:
    lsd_qq_box, _cv_anova_box = _calcular_lsd_anova(df, "rendimiento")
except Exception:
    lsd_qq_box = np.nan

lsd_unidade_box = (lsd_qq_box * fator_box) if (lsd_qq_box is not None and not np.isnan(lsd_qq_box)) else None

# ── Cálculo de los datos ─────────────────────────────────────────────────────
df_box = df[df["rendimiento"].notna()][[
    "genotipo", "rendimiento", "Ensayo", "localidad", "ano"
]].copy()
df_box["valor"] = df_box["rendimiento"] * fator_box

# Filtra cultivares con al menos 2 observaciones (para hacer sentido el boxplot)
contagem_box = df_box.groupby("genotipo").size()
cultivares_validos = contagem_box[contagem_box >= 2].index.tolist()
df_box = df_box[df_box["genotipo"].isin(cultivares_validos)].copy()

# Categorías
df_box["empresa"]   = df_box["genotipo"].apply(_empresa_de)
df_box["es_stine"]  = df_box["empresa"] == "ST"
df_box["destacado"] = df_box["genotipo"].isin(genos_destaque) if genos_destaque else False

# Orden de cultivares por media decreciente
ordem_box = (
    df_box.groupby("genotipo")["valor"].mean()
    .sort_values(ascending=False).index.tolist()
)

caption_dark(
    f"📊 Mostrando los **{len(ordem_box)}** cultivares con al menos 2 observaciones "
    f"en el conjunto filtrado (en **{unidade_label_box}**)."
)

if not ordem_box:
    st.warning("⚠️ No hay cultivares con observaciones suficientes (≥2) para calcular la distribución.")
else:
    # Mapa rápido de status por cultivar (evita filtrar el DataFrame N veces en el loop)
    status_box = (
        df_box[["genotipo", "es_stine", "destacado"]]
        .drop_duplicates("genotipo")
        .set_index("genotipo")
    )

    # Colores por categoría — versiones rgba para barras con transparencia
    COR_BOX_OSCURO = {
        "STINE":      "rgba(39,174,96,0.45)",    # verde Stine
        "Destacados": "rgba(243,156,18,0.45)",   # naranja
        "Otros":      "rgba(174,182,191,0.5)",   # gris
    }
    COR_BOX_CLARO = {
        "STINE":      "rgba(39,174,96,0.13)",
        "Destacados": "rgba(243,156,18,0.13)",
        "Otros":      "rgba(174,182,191,0.16)",
    }
    # Versiones sólidas para puntos y bordes
    COR_BOX_SOLIDO = {
        "STINE":      "#1E8449",
        "Destacados": "#B9770E",
        "Otros":      "#566573",
    }

    def _categoria(cultivar: str) -> str:
        if status_box.loc[cultivar, "es_stine"]:
            return "STINE"
        if status_box.loc[cultivar, "destacado"]:
            return "Destacados"
        return "Otros"

    fig_box = go.Figure()

    # ── Loop principal: barras por cultivar ──────────────────────────────────
    for cultivar in ordem_box:
        grp = df_box[df_box["genotipo"] == cultivar]["valor"].dropna()
        if len(grp) < 2:
            continue
        cat       = _categoria(cultivar)
        cor_esc   = COR_BOX_OSCURO[cat]
        cor_cla   = COR_BOX_CLARO[cat]

        q1, med, q3 = grp.quantile(0.25), grp.median(), grp.quantile(0.75)
        vmin, vmax  = grp.min(), grp.max()
        media       = grp.mean()
        n_obs_cult  = len(grp)

        # Barra clara — rango total (mín → máx)
        fig_box.add_trace(go.Bar(
            x=[vmax - vmin], base=vmin, y=[cultivar], orientation="h",
            marker_color=cor_cla, marker_line_width=0, width=0.35,
            showlegend=False, hoverinfo="skip",
        ))
        # Barra oscura — IQR (Q1 → Q3)
        fig_box.add_trace(go.Bar(
            x=[q3 - q1], base=q1, y=[cultivar], orientation="h",
            marker_color=cor_esc, marker_line_width=0, width=0.35,
            showlegend=False, hoverinfo="skip",
        ))

        # Línea vertical de la media
        n_cults = len(ordem_box)
        idx     = n_cults - 1 - ordem_box.index(cultivar)
        fig_box.add_shape(
            type="line",
            x0=media, x1=media,
            y0=idx - 0.18, y1=idx + 0.18,
            line=dict(color="#000000", width=2.5),
        )

        # Etiqueta de la media + N sobre la línea
        media_fmt = f"{media:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")
        fig_box.add_annotation(
            x=media,
            y=cultivar,
            text=f"<b>{media_fmt}</b> ({n_obs_cult})",
            showarrow=False,
            xanchor="center",
            yanchor="bottom",
            yshift=14,
            font=dict(size=12, color="#000000", weight="bold"),
        )

    # ── Puntos individuales (un punto por ensayo) ────────────────────────────
    for cultivar in ordem_box:
        grp2 = df_box[df_box["genotipo"] == cultivar].dropna(subset=["valor"])
        if grp2.empty:
            continue
        cat    = _categoria(cultivar)
        cor_pt = COR_BOX_SOLIDO[cat]

        fig_box.add_trace(go.Scatter(
            x=grp2["valor"],
            y=[cultivar] * len(grp2),
            mode="markers",
            showlegend=False,
            legendgroup=cat,
            marker=dict(color=cor_pt, size=8, opacity=0.85,
                        line=dict(color="#FFFFFF", width=0.8)),
            customdata=np.stack(
                [grp2["Ensayo"], grp2["localidad"], grp2["ano"]],
                axis=-1,
            ),
            hovertemplate=(
                "<b>%{y}</b><br>"
                f"Rendimiento: %{{x:.2f}} {unidade_label_box}<br>"
                "Ensayo: %{customdata[0]}<br>"
                "Localidad: %{customdata[1]}<br>"
                "Campaña: %{customdata[2]}<extra></extra>"
            ),
        ))

    # ── Leyenda manual (controla puntos vía legendgroup) ──────────────────────
    for cat, cor in COR_BOX_SOLIDO.items():
        fig_box.add_trace(go.Scatter(
            x=[None], y=[None], mode="markers", name=cat,
            legendgroup=cat,
            marker=dict(color=cor, size=12),
            showlegend=True,
        ))

    # ── Líneas horizontales entre grupos estadísticos (LSD 5%) ────────────────
    if mostrar_lsd_box and lsd_unidade_box:
        lsd_fmt_box = f"{lsd_unidade_box:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")

        # Etiqueta del LSD — afuera del plot (arriba a la derecha)
        fig_box.add_annotation(
            x=1.0, xref="paper",
            y=1.0, yref="paper",
            xanchor="right", yanchor="bottom",
            yshift=4,
            text=f"<b>LSD (5%) = {lsd_fmt_box} {unidade_label_box}</b>",
            showarrow=False,
            font=dict(size=12, color="#1A1A1A"),
            bgcolor="rgba(255,255,255,0.92)",
            bordercolor="#999999",
            borderwidth=1,
            borderpad=5,
        )

        # Calcula los grupos sobre las medias de los cultivares visibles (orden desc)
        medias_box = (
            df_box.groupby("genotipo")["valor"].mean()
            .sort_values(ascending=False)
        )

        grupos_box = []
        grupo_cur  = []
        lider_cur  = None
        for cult, m in medias_box.items():
            if pd.isna(m):
                continue
            if lider_cur is None:
                lider_cur = m
                grupo_cur = [cult]
            elif (lider_cur - m) <= lsd_unidade_box:
                grupo_cur.append(cult)
            else:
                grupos_box.append({"cultivares": grupo_cur, "lider": lider_cur})
                lider_cur = m
                grupo_cur = [cult]
        if grupo_cur:
            grupos_box.append({"cultivares": grupo_cur, "lider": lider_cur})

        # Dibuja una línea horizontal entre cada par de grupos consecutivos
        n_total_box = len(ordem_box)
        for idx_g in range(1, len(grupos_box)):
            primeiro_do_grupo = grupos_box[idx_g]["cultivares"][0]  # cultivar líder del nuevo grupo
            if primeiro_do_grupo not in ordem_box:
                continue
            i = ordem_box.index(primeiro_do_grupo)  # índice 0-based en orden desc
            # En el plot, ordem_box[i] cae en y = (N-1) - i. La línea va 0.5 arriba (entre cultivares)
            y_corte = (n_total_box - 1) - i + 0.5

            fig_box.add_shape(
                type="line",
                x0=0, x1=1, xref="paper",
                y0=y_corte, y1=y_corte,
                line=dict(color="#34495E", width=1.8, dash="dot"),
            )
            fig_box.add_annotation(
                x=0.015, xref="paper",
                y=y_corte, yref="y",
                text=f"LSD: {lsd_fmt_box}",
                showarrow=False,
                xanchor="left",
                yanchor="bottom",
                font=dict(size=10, color="#34495E", weight="bold"),
            )

    # ── Layout ────────────────────────────────────────────────────────────────
    altura_box = max(500, len(ordem_box) * 50 + 100)

    fig_box.update_layout(
        barmode="overlay",
        height=altura_box,
        plot_bgcolor="#FFFFFF", paper_bgcolor="#FFFFFF",
        font=dict(family="Helvetica Neue, sans-serif", size=12, color="#111111"),
        xaxis=dict(
            title=dict(text=f"<b>Rendimiento ({unidade_label_box})</b>",
                       font=dict(size=14, color="#111111")),
            tickfont=dict(size=12, color="#111111", weight="bold"),
            gridcolor="#EEEEEE", gridwidth=1,
            zeroline=False,
            showline=True, linecolor="#CCCCCC", linewidth=1,
            rangemode="tozero",
        ),
        yaxis=dict(
            title="",
            automargin=True,
            showgrid=True, gridcolor="#EEEEEE",
            zeroline=False,
            showticklabels=False,   # nombres por annotation
            categoryorder="array",
            categoryarray=ordem_box[::-1],  # mejor cultivar arriba
        ),
        legend=dict(
            title=dict(text="<b>Categoría</b>", font=dict(size=12, color="#111111")),
            orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0,
            font=dict(size=12, color="#111111", weight="bold"),
        ),
        margin=dict(t=90, b=60, l=180, r=80),
        showlegend=True,
    )

    # Nombres de los cultivares en el eje Y, coloreados por categoría
    for cultivar in ordem_box:
        cat     = _categoria(cultivar)
        cor_txt = COR_BOX_SOLIDO[cat]
        fig_box.add_annotation(
            x=0, xref="paper",
            y=cultivar, yref="y",
            text=f"<b>{cultivar}</b>",
            showarrow=False,
            xanchor="right",
            yanchor="middle",
            xshift=-6,
            font=dict(size=11, color=cor_txt, weight="bold"),
        )

    st.plotly_chart(fig_box, use_container_width=True)

    caption_dark(
        "ℹ️ **Barra clara** = rango total (mín → máx) · **barra oscura** = "
        "rango intercuartil (Q1 → Q3, 50% central) · **línea negra** = media "
        "con valor y N de observaciones · **puntos** = un ensayo individual "
        "(pase el mouse para ver detalles)."
    )

    if mostrar_lsd_box and lsd_unidade_box:
        n_grupos_box = len(grupos_box)
        caption_dark(
            f"📐 **Grupos estadísticos (LSD 5% = {lsd_fmt_box} {unidade_label_box})** — "
            f"el conjunto se divide en **{n_grupos_box} grupo(s)** distintos. "
            f"Las **líneas horizontales punteadas** separan grupos: cultivares "
            f"entre dos líneas (o por encima de la primera) no difieren "
            f"significativamente entre sí."
        )

    # ── Tabla de estadísticas + exportación ──────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    caption_dark("📥 Exporte la tabla de estadísticas descriptivas por cultivar.")

    df_box_export = (
        df_box.groupby("genotipo")
        .agg(
            N         = ("valor", "count"),
            Media     = ("valor", "mean"),
            Mínimo    = ("valor", "min"),
            Q1        = ("valor", lambda s: s.quantile(0.25)),
            Mediana   = ("valor", "median"),
            Q3        = ("valor", lambda s: s.quantile(0.75)),
            Máximo    = ("valor", "max"),
        )
        .reset_index()
        .rename(columns={"genotipo": "Cultivar"})
    )
    df_box_export["IQR"] = df_box_export["Q3"] - df_box_export["Q1"]
    df_box_export["Amplitud"] = df_box_export["Máximo"] - df_box_export["Mínimo"]

    for c in ["Media", "Mínimo", "Q1", "Mediana", "Q3", "Máximo", "IQR", "Amplitud"]:
        df_box_export[c] = df_box_export[c].round(2)

    df_box_export = df_box_export[[
        "Cultivar", "N", "Media", "Mínimo", "Q1", "Mediana", "Q3", "Máximo",
        "IQR", "Amplitud",
    ]].sort_values("Media", ascending=False).reset_index(drop=True)

    bytes_box, fn_box = exportar_excel(
        {"Distribucion_por_Cultivar": df_box_export},
        f"distribucion_{unidade_label_box.replace('/', '_')}_ARG",
    )
    st.download_button(
        label="📥 Descargar Excel",
        data=bytes_box,
        file_name=fn_box,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_distribucion",
    )

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 7 — TABLA DE PRESENTACIÓN (medias por cultivar con agrupamiento LSD)
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Presentación",
    "¿Cuáles materiales están en el grupo de élite?",
    "Medias por cultivar con agrupamiento estadístico por LSD. Use los filtros "
    "de la barra lateral para definir el conjunto de análisis.",
)

with st.popover("ℹ️ Cómo interpretar · Leyenda", use_container_width=False):
    st.markdown("""
**📌 Cómo interpretar esta tabla**

Cada fila representa la **media** de un cultivar considerando todos los ensayos
del conjunto filtrado. Los materiales están ordenados por **rendimiento decreciente**.

La **línea roja** separa grupos estadísticamente distintos según el **LSD (5%)**:
materiales **arriba de la línea** no difieren significativamente del mejor desempeño
del grupo y son los **candidatos al grupo de élite**. Materiales abajo forman grupos inferiores.

---

**🎨 Colores de las filas**
""")
    col_a, col_b, col_c = st.columns(3)
    col_a.markdown(
        '<div style="background:#27AE60;color:#fff;padding:6px 10px;border-radius:4px;'
        'text-align:center;font-size:13px;font-weight:600;">STINE<br>'
        '<span style="font-size:11px;font-weight:400;">portafolio Stine</span></div>',
        unsafe_allow_html=True,
    )
    col_b.markdown(
        '<div style="background:#F4B184;color:#1A1A1A;padding:6px 10px;border-radius:4px;'
        'text-align:center;font-size:13px;font-weight:600;">Destacados<br>'
        '<span style="font-size:11px;font-weight:400;">marcados en la barra lateral</span></div>',
        unsafe_allow_html=True,
    )
    col_c.markdown(
        '<div style="background:#FFFFFF;color:#1A1A1A;border:1px solid #ccc;'
        'padding:6px 10px;border-radius:4px;text-align:center;font-size:13px;font-weight:600;">'
        'Otros<br><span style="font-size:11px;font-weight:400;">demás cultivares</span></div>',
        unsafe_allow_html=True,
    )
    st.markdown("""
---

**📊 Producción Relativa**

Calculada en relación a la base seleccionada en el selector debajo:
- **Promedio general del ensayo** → 100% = promedio de todos los materiales en el ensayo
- **Mayor rendimiento** → 100% = cultivar con mayor rendimiento del ensayo
- **Cultivar de referencia** → 100% = rendimiento del cultivar elegido

Calculada por (Ensayo + localidad + año) y luego promediada entre los ensayos del cultivar.

---

**📐 Rodapé**

- **Media General** — promedio del conjunto en cada variable
- **CV (%)** — Coeficiente de Variación de la **ANOVA conjunta** (descuenta efectos de cultivar y localidad — mide la calidad del experimento)
- **LSD (5%)** — Diferencia Mínima Significativa: dos cultivares difieren cuando su diferencia de rendimiento supera este valor
- **Localidades** — número de localidades distintas que componen el conjunto
""")

# ── Selector de Base da Prod. Relativa (independiente de las demás secciones) ─
col_ref_pr, col_test_pr = st.columns([2, 2])

with col_ref_pr:
    base_rel_pr = st.selectbox(
        "Base de Producción Relativa",
        options=["Promedio general del ensayo", "Mayor rendimiento", "Cultivar de referencia"],
        index=0,
        key="pr_base_rel",
    )

with col_test_pr:
    if base_rel_pr == "Cultivar de referencia":
        cultivares_disp_pr = sorted(df["genotipo"].dropna().unique().tolist())
        if cultivares_disp_pr:
            cultivar_ref_pr = st.selectbox(
                "Seleccione el cultivar de referencia",
                options=cultivares_disp_pr,
                key="pr_cultivar_ref",
            )
        else:
            st.warning("Ningún cultivar disponible en los filtros actuales.")
            cultivar_ref_pr = None
    else:
        cultivar_ref_pr = None

# ── Cálculo de las medias por cultivar ──────────────────────────────────────
df_pr = df.copy()
df_pr["rendimiento"] = pd.to_numeric(df_pr["rendimiento"], errors="coerce")
df_pr["humedad"]     = pd.to_numeric(df_pr.get("humedad"), errors="coerce") if "humedad" in df_pr.columns else np.nan
df_pr["densidad"]    = pd.to_numeric(df_pr.get("densidad"), errors="coerce") if "densidad" in df_pr.columns else np.nan
df_pr["kg_ha"]       = df_pr["rendimiento"] * 100

# Cálculo de Prod. Rel. POR ENSAYO según la base seleccionada
GRP_ENSAYO_PR = ["Ensayo", "localidad", "ano"]
if base_rel_pr == "Promedio general del ensayo":
    df_pr["_ref"] = df_pr.groupby(GRP_ENSAYO_PR)["rendimiento"].transform("mean")
elif base_rel_pr == "Mayor rendimiento":
    df_pr["_ref"] = df_pr.groupby(GRP_ENSAYO_PR)["rendimiento"].transform("max")
elif base_rel_pr == "Cultivar de referencia" and cultivar_ref_pr:
    ref_pr = (
        df_pr[df_pr["genotipo"] == cultivar_ref_pr]
        .groupby(GRP_ENSAYO_PR)["rendimiento"].mean()
        .reset_index().rename(columns={"rendimiento": "_ref"})
    )
    df_pr = df_pr.merge(ref_pr, on=GRP_ENSAYO_PR, how="left")
else:
    df_pr["_ref"] = df_pr.groupby(GRP_ENSAYO_PR)["rendimiento"].transform("mean")

df_pr["prod_rel_pct"] = np.where(
    df_pr["_ref"].notna() & (df_pr["_ref"] != 0),
    (df_pr["rendimiento"] / df_pr["_ref"] * 100),
    np.nan,
)

# Agrega por cultivar (medias)
df_apres = (
    df_pr[df_pr["rendimiento"].notna()]
    .groupby("genotipo")
    .agg(
        qq_ha       = ("rendimiento",  "mean"),
        kg_ha       = ("kg_ha",        "mean"),
        prod_rel    = ("prod_rel_pct", "mean"),
        humedad     = ("humedad",      "mean"),
        densidad    = ("densidad",     "mean"),
    )
    .reset_index()
    .rename(columns={"genotipo": "Cultivar"})
)

# Categoría (STINE / Destacados / Otros)
df_apres["empresa"]   = df_apres["Cultivar"].apply(_empresa_de)
df_apres["es_stine"]  = df_apres["empresa"] == "ST"
df_apres["destacado"] = df_apres["Cultivar"].isin(genos_destaque) if genos_destaque else False
def _categoria_pr(row):
    if row["es_stine"]:    return "STINE"
    if row["destacado"]:   return "Destacados"
    return "Otros"
df_apres["categoria"] = df_apres.apply(_categoria_pr, axis=1)

# Orden por rendimiento decreciente
df_apres = df_apres.sort_values("qq_ha", ascending=False).reset_index(drop=True)

# Redondea valores
for c in ["qq_ha", "prod_rel", "humedad"]:
    df_apres[c] = df_apres[c].round(1)
df_apres["kg_ha"]    = df_apres["kg_ha"].round(0)
df_apres["densidad"] = df_apres["densidad"].round(0)

# ── LSD y CV de la ANOVA ─────────────────────────────────────────────────────
try:
    lsd_qq_pr, cv_anova_pr = _calcular_lsd_anova(df, "rendimiento")
except Exception:
    lsd_qq_pr, cv_anova_pr = np.nan, np.nan

# Detecta cortes entre grupos LSD (sobre las medias en qq/ha)
linhas_corte_pr = set()
if lsd_qq_pr and not np.isnan(lsd_qq_pr):
    qq_vals = df_apres["qq_ha"].tolist()
    lider_pr = qq_vals[0] if qq_vals else None
    for i in range(1, len(qq_vals)):
        v = qq_vals[i]
        if v is None or pd.isna(v):
            continue
        if (lider_pr - v) > lsd_qq_pr:
            linhas_corte_pr.add(i - 1)  # corte después de la fila i-1
            lider_pr = v

# ── Renderización HTML ───────────────────────────────────────────────────────
COR_STATUS_PR = {
    "STINE":      "#27AE60",   # verde Stine
    "Destacados": "#F4B184",   # naranja claro
    "Otros":      "#FFFFFF",   # blanco
}
COR_TEXTO_PR = {
    "STINE":      "#FFFFFF",   # blanco sobre verde
    "Destacados": "#1A1A1A",
    "Otros":      "#1A1A1A",
}

# Columnas a mostrar
COLS_PR = [
    ("Cultivar",          "Cultivar"),
    ("qq_ha",             "qq/ha"),
    ("kg_ha",             "kg/ha"),
    ("prod_rel",          "Prod. Rel. (%)"),
    ("humedad",           "Humedad (%)"),
    ("densidad",          "Densidad (pl/ha)"),
]

def _fmt_pr(v, casas: int = 1):
    if v is None or pd.isna(v):
        return "—"
    if casas == 0:
        return f"{int(v):,}".replace(",", ".")
    return f"{v:,.{casas}f}".replace(",", "X").replace(".", ",").replace("X", ".")

# Calcula rodapé — media general por columna
rodape_pr = {"Cultivar": "<b>Promedio General</b>"}
for col, _ in COLS_PR[1:]:
    serie = pd.to_numeric(df_apres[col], errors="coerce").dropna()
    if col == "densidad":
        rodape_pr[col] = _fmt_pr(serie.mean() if not serie.empty else None, casas=0)
    elif col == "kg_ha":
        rodape_pr[col] = _fmt_pr(serie.mean() if not serie.empty else None, casas=0)
    else:
        rodape_pr[col] = _fmt_pr(serie.mean() if not serie.empty else None, casas=1)

# Monta HTML
html_pr = """
<style>
.tb-pres { width:100%; border-collapse:collapse; font-size:14px;
           font-family:'Helvetica Neue',Helvetica,Arial,sans-serif; }
.tb-pres th {
    background:#4A4A4A !important; color:#FFFFFF !important; padding:9px 10px;
    text-align:center; border:1px solid #333; white-space:nowrap;
    font-weight:700; font-size:13px;
}
.tb-pres th:first-child { text-align:left; }
.tb-pres td { padding:7px 10px; border:1px solid #ddd;
              text-align:center; white-space:nowrap; font-size:14px; }
.tb-pres td:first-child { text-align:left; font-weight:600; }
.tb-pres tr.corte td { border-bottom: 6px solid #FF0000 !important; }
.tb-pres tr.rodape td {
    background:#D9D9D9 !important; color:#1A1A1A !important;
    font-weight:700; border-top:2px solid #888; font-size:14px;
}
.tb-pres tr.rodape-info td {
    font-size:13px; font-weight:700; border-top:none; color:#1A1A1A !important;
}
.tb-pres tr.rodape-info td:first-child  { background:#D9D9D9 !important; border:1px solid #ddd; }
.tb-pres tr.rodape-info td:nth-child(2) { background:#D9D9D9 !important; border:1px solid #ddd; }
.tb-pres tr.rodape-info td:nth-child(n+3) { background:#FFFFFF !important; border:none; }
</style>
<table class="tb-pres">
<thead><tr>
"""
for _, header in COLS_PR:
    html_pr += f"<th>{header}</th>"
html_pr += "</tr></thead><tbody>"

# Filas de cultivares
for i, row in df_apres.iterrows():
    cat   = row["categoria"]
    bg    = COR_STATUS_PR[cat]
    fg    = COR_TEXTO_PR[cat]
    cls   = "corte" if i in linhas_corte_pr else ""
    html_pr += f'<tr class="{cls}">'
    for col, _ in COLS_PR:
        if col == "Cultivar":
            valor = row["Cultivar"]
        elif col in ("kg_ha", "densidad"):
            valor = _fmt_pr(row[col], casas=0)
        else:
            valor = _fmt_pr(row[col], casas=1)
        html_pr += f'<td style="background:{bg};color:{fg};">{valor}</td>'
    html_pr += "</tr>"

# Rodapé — Promedio General
html_pr += '<tr class="rodape">'
for col, _ in COLS_PR:
    html_pr += f'<td>{rodape_pr.get(col, "")}</td>'
html_pr += "</tr>"

# Rodapé info — CV, LSD, Localidades
n_cols_pr = len(COLS_PR)
def _rodape_info_row(label, valor, n_cols):
    cells  = (
        f'<td style="background:#D9D9D9;border:1px solid #ddd;font-size:13px;'
        f'font-weight:700;color:#1A1A1A !important;">{label}</td>'
    )
    cells += (
        f'<td style="background:#D9D9D9;border:1px solid #ddd;font-size:13px;'
        f'font-weight:700;text-align:left;color:#1A1A1A !important;">{valor}</td>'
    )
    cells += f'<td colspan="{n_cols-2}" style="background:#FFFFFF;border:none;"></td>'
    return f'<tr class="rodape-info">{cells}</tr>'

cv_fmt_pr  = f"{cv_anova_pr:.1f}%".replace(".", ",") if not np.isnan(cv_anova_pr) else "—"
lsd_fmt_pr = (
    f"{lsd_qq_pr:.1f}".replace(".", ",") if (lsd_qq_pr is not None and not np.isnan(lsd_qq_pr)) else "—"
)
n_locs_pr = df["localidad"].nunique() if "localidad" in df.columns else 0

html_pr += _rodape_info_row("CV (%) ANOVA",       cv_fmt_pr,  n_cols_pr)
html_pr += _rodape_info_row("LSD qq/ha (5%)",     lsd_fmt_pr, n_cols_pr)
html_pr += _rodape_info_row("Localidades",        n_locs_pr,  n_cols_pr)
html_pr += "</tbody></table>"

import streamlit.components.v1 as components_pr
iframe_height_pr = 80 + (len(df_apres) + 5) * 36
components_pr.html(html_pr, height=iframe_height_pr, scrolling=True)

caption_dark(
    "ℹ️ **CV (%) ANOVA** = √QMR ÷ Media General × 100, donde QMR es el Cuadrado Medio "
    "del Residuo de la ANOVA conjunta (modelo: y = μ + cultivar + localidad + error). "
    "Descuenta los efectos de cultivar y localidad, restando solo el error experimental — "
    "es el indicador correcto de la precisión del experimento."
)
caption_dark(
    "ℹ️ **LSD qq/ha (5%)** — Si la diferencia de rendimiento entre dos cultivares supera "
    "este valor, ella es real y no fruto del azar (95% de confianza). La línea roja en la "
    "tabla marca dónde comienza esa diferencia significativa en relación al mejor material "
    "del grupo. Técnicamente: t(α/2, gl_residuo) × √(2 × QMR / nº de localidades)."
)

# ── Botón de exportación con formato ──────────────────────────────────────────
st.markdown("<br>", unsafe_allow_html=True)
caption_dark("📥 Exporte la tabla de presentación con formato (colores y cortes LSD).")

# Genera Excel con formato (colores por status + cortes LSD)
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb_pr = openpyxl.Workbook()
ws_pr = wb_pr.active
ws_pr.title = "Presentacion"

thin_pr = Side(style="thin", color="CCCCCC")
BORDER_PR = Border(left=thin_pr, right=thin_pr, top=thin_pr, bottom=thin_pr)

# Cabeçalho
for ci, (_, header) in enumerate(COLS_PR, 1):
    cell = ws_pr.cell(row=1, column=ci, value=header)
    cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    cell.fill      = PatternFill("solid", start_color="4A4A4A")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border    = BORDER_PR
    ws_pr.column_dimensions[get_column_letter(ci)].width = max(14, len(header) + 4)
ws_pr.row_dimensions[1].height = 30

# Filas
for ri, row in df_apres.iterrows():
    cat      = row["categoria"]
    bg_hex   = COR_STATUS_PR[cat].replace("#", "")
    fg_hex   = COR_TEXTO_PR[cat].replace("#", "")
    is_corte = ri in linhas_corte_pr

    for ci, (col, _) in enumerate(COLS_PR, 1):
        if col == "Cultivar":
            val = row["Cultivar"]
        else:
            val = row[col]
            if pd.isna(val):
                val = None
        cell = ws_pr.cell(row=ri + 2, column=ci, value=val)
        cell.font      = Font(name="Arial", size=10, color=fg_hex,
                              bold=(cat == "STINE"))
        cell.fill      = PatternFill("solid", start_color=bg_hex)
        cell.alignment = Alignment(
            horizontal="left" if ci == 1 else "center",
            vertical="center",
        )
        b_bottom = Side(style="thick", color="FF0000") if is_corte else thin_pr
        cell.border = Border(left=thin_pr, right=thin_pr, top=thin_pr, bottom=b_bottom)
        if col in ("kg_ha", "densidad") and isinstance(val, (int, float)) and not pd.isna(val):
            cell.number_format = "#,##0"
        elif col in ("qq_ha", "prod_rel", "humedad") and isinstance(val, (int, float)) and not pd.isna(val):
            cell.number_format = "0.0"

# Rodapé
n_data_pr = len(df_apres)
rodape_rows_pr = [
    ("Promedio General", {col: rodape_pr.get(col, "") for col, _ in COLS_PR}),
    ("CV (%) ANOVA",     {COLS_PR[0][0]: "CV (%) ANOVA",     COLS_PR[1][0]: cv_fmt_pr}),
    ("LSD qq/ha (5%)",   {COLS_PR[0][0]: "LSD qq/ha (5%)",   COLS_PR[1][0]: lsd_fmt_pr}),
    ("Localidades",      {COLS_PR[0][0]: "Localidades",      COLS_PR[1][0]: n_locs_pr}),
]
for rj, (_, rdata) in enumerate(rodape_rows_pr):
    for ci, (col, _) in enumerate(COLS_PR, 1):
        val = rdata.get(col, None)
        # Limpa el HTML de la fila Promedio General (que tenía <b>)
        if isinstance(val, str):
            val = val.replace("<b>", "").replace("</b>", "")
        cell = ws_pr.cell(row=n_data_pr + 2 + rj, column=ci, value=val)
        cell.font      = Font(name="Arial", size=10, bold=(rj == 0))
        cell.fill      = PatternFill("solid", start_color="F0F0F0")
        cell.alignment = Alignment(
            horizontal="left" if ci == 1 else "center",
            vertical="center",
        )
        cell.border = BORDER_PR

buf_pr = io.BytesIO()
wb_pr.save(buf_pr)
buf_pr.seek(0)
st.download_button(
    label="📥 Descargar Excel (con formato)",
    data=buf_pr.getvalue(),
    file_name=f"presentacion_ARG_{date.today().strftime('%Y-%m-%d')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    key="dl_presentacion",
)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 8 — ADAPTABILIDAD Y ESTABILIDAD (Eberhart & Russell + Lin & Binns)
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Adaptabilidad y Estabilidad",
    "¿Cómo reacciona cada cultivar a los diferentes ambientes?",
    "Cultivares responsivos se destacan en ambientes favorables. "
    "Cultivares estables mantienen el desempeño aun en condiciones adversas. "
    "Los mejores combinan ambas características.",
)

# ── Cálculo del índice ambiental + E&R + Pi ──────────────────────────────────
# Cada (Ensayo, localidad, ano) = un ambiente único
df_er_base = df[df["rendimiento"].notna()][[
    "genotipo", "Ensayo", "localidad", "ano", "rendimiento"
]].copy()

df_er_base["chave_amb"] = (
    df_er_base["Ensayo"].astype(str) + " · "
    + df_er_base["localidad"].astype(str) + " · "
    + df_er_base["ano"].astype(str)
)

# Agrega (genotipo, ambiente) por si hay duplicaciones internas
df_er = (
    df_er_base.groupby(["genotipo", "chave_amb", "Ensayo", "localidad", "ano"], as_index=False)
    ["rendimiento"].mean()
)

# Índice ambiental: media del ambiente − media general
media_geral_er = df_er["rendimiento"].mean()
media_amb_er   = df_er.groupby("chave_amb")["rendimiento"].mean()
df_er["idx_amb"] = df_er["chave_amb"].map(media_amb_er) - media_geral_er

# Filtra cultivares con suficientes ambientes (E&R necesita varios puntos)
MIN_AMBIENTES_ER = 4
contagem_er = df_er.groupby("genotipo")["chave_amb"].nunique()
cultivares_er_validos = contagem_er[contagem_er >= MIN_AMBIENTES_ER].index.tolist()
df_er = df_er[df_er["genotipo"].isin(cultivares_er_validos)]

if df_er.empty or len(cultivares_er_validos) < 2:
    st.warning(
        f"⚠️ No hay suficientes cultivares con al menos {MIN_AMBIENTES_ER} ambientes "
        f"para calcular adaptabilidad y estabilidad. Reduzca el filtro o amplíe la selección."
    )
else:
    # ── Calcula b, s² (E&R) por cultivar ─────────────────────────────────────
    rows_er = []
    for cult, grp in df_er.groupby("genotipo"):
        y = grp["rendimiento"].values
        x = grp["idx_amb"].values
        n = len(y)
        try:
            X = np.column_stack([np.ones(n), x])
            beta, _, rank_er, _ = np.linalg.lstsq(X, y, rcond=None)
            a_, b_ = beta
            y_hat  = X @ beta
            ss_res = np.sum((y - y_hat) ** 2)
            gl_res = n - 2
            # Desvío de la regresión (Eberhart & Russell): s²di = (SS_res/gl_res) - 1
            s2_ = (ss_res / gl_res - 1) if gl_res > 0 else np.nan
            s2_ = max(s2_, 0)  # no negativo
        except Exception:
            b_, s2_ = np.nan, np.nan

        # Categoría
        empresa_  = _empresa_de(cult)
        es_stine_ = empresa_ == "ST"
        destac_   = (cult in genos_destaque) if genos_destaque else False
        if es_stine_:   cat_ = "STINE"
        elif destac_:   cat_ = "Destacados"
        else:           cat_ = "Otros"

        rows_er.append({
            "genotipo":  cult,
            "categoria": cat_,
            "b":         round(b_, 3)  if not np.isnan(b_)  else None,
            "s2":        round(s2_, 3) if not np.isnan(s2_) else None,
            "n_amb":     grp["chave_amb"].nunique(),
            "media":     round(y.mean(), 2),
        })

    df_er_res = pd.DataFrame(rows_er).dropna(subset=["b", "s2"])

    # ── Lin & Binns — Pi por cultivar (superioridad) ──────────────────────────
    maximo_amb = df_er.groupby("chave_amb")["rendimiento"].max().rename("max_amb")
    df_pi = df_er.join(maximo_amb, on="chave_amb")
    df_pi["diff"] = df_pi["max_amb"] - df_pi["rendimiento"]

    pi_rows = []
    for cult, grp in df_pi.groupby("genotipo"):
        n_a = grp["chave_amb"].nunique()
        pi  = grp["diff"].sum() / (2 * n_a) if n_a > 0 else np.nan
        delta = grp["diff"].mean()
        pi_rows.append({
            "genotipo":     cult,
            "Pi":           round(pi, 2)    if not np.isnan(pi)    else None,
            "delta_lider":  round(delta, 1) if not np.isnan(delta) else None,
        })
    df_pi_res = pd.DataFrame(pi_rows)

    # Mescla E&R + Pi
    df_final_er = df_er_res.merge(df_pi_res, on="genotipo", how="left")

    # Clasificación por cuadrante
    s2_medio_er = df_final_er["s2"].median()

    def _quadrante(b_v, s2_v, s2_med):
        if pd.isna(b_v) or pd.isna(s2_v): return "—"
        if b_v >= 1.0 and s2_v <= s2_med:  return "🟢 Alta Performance"
        if b_v >= 1.0 and s2_v >  s2_med:  return "🟡 Ambiente Favorable"
        if b_v <  1.0 and s2_v <= s2_med:  return "🔵 Amplia Adaptación"
        return "🔴 Atención"

    df_final_er["Cuadrante"] = df_final_er.apply(
        lambda r: _quadrante(r["b"], r["s2"], s2_medio_er), axis=1
    )

    # Tamaño del punto basado en Pi (invertido: menor Pi → punto mayor)
    pi_max_er = df_final_er["Pi"].max() if df_final_er["Pi"].notna().any() else 1
    pi_min_er = df_final_er["Pi"].min() if df_final_er["Pi"].notna().any() else 0
    if pi_max_er > pi_min_er:
        df_final_er["pi_size"] = 8 + 24 * (
            1 - (df_final_er["Pi"] - pi_min_er) / (pi_max_er - pi_min_er + 1e-9)
        )
    else:
        df_final_er["pi_size"] = 14

    # ────────────────────────────────────────────────────────────────────────
    # PARTE 1 — GRÁFICO DE REGRESIÓN E&R
    # ────────────────────────────────────────────────────────────────────────
    st.markdown("#### Índice Ambiental (Regresión de Eberhart & Russell)")
    caption_dark(
        "Cada recta representa un cultivar. La inclinación (b) indica adaptabilidad — "
        "rectas más inclinadas responden más a ambientes favorables."
    )

    with st.popover("ℹ️ Cómo interpretar · Regresión E&R", use_container_width=False):
        st.markdown("""
**📌 Lo que muestra este gráfico**

Cada recta representa la relación entre el rendimiento de un cultivar y la calidad del ambiente —
cuanto mejor el ambiente (eje X), cuánto más rinde el cultivar (eje Y).

---

**📐 Cómo leer los elementos**

- **Eje X** → rendimiento medio del ambiente — ambientes a la derecha son más favorables
- **Eje Y** → rendimiento del cultivar
- **Cada recta** → comportamiento de un cultivar a lo largo de los ambientes
- **Puntos** → observaciones reales del cultivar en cada ambiente
- **Línea tracejada gris** → referencia b = 1,0 — cultivar que sigue exactamente la media
- **Línea vertical punteada** → media general del conjunto

---

**📐 Cómo interpretar la inclinación (b)**

- **Recta más inclinada que la referencia (b > 1)** → cultivar **responsivo** — gana más que la media en ambientes favorables, pero pierde más en ambientes pobres
- **Recta paralela a la referencia (b ≈ 1)** → **adaptación amplia** — sigue la media en cualquier ambiente
- **Recta menos inclinada que la referencia (b < 1)** → cultivar **poco responsivo** — estable, pero no aprovecha ambientes de alto potencial

---

**📐 Posición vertical de la recta**

- **Recta arriba de la tracejada** → cultivar produce **arriba de la media general** en todos los ambientes
- **Recta abajo de la tracejada** → cultivar produce **abajo de la media general** en todos los ambientes

| Posición | Inclinación | Interpretación |
|----------|-------------|----------------|
| Arriba + b > 1 | Más inclinada | Alto potencial — lidera y aún crece más en buenos ambientes |
| Arriba + b < 1 | Más plana | Productivo y estable — buen piso aun en ambientes adversos |
| Abajo + b > 1 | Más inclinada | Empieza atrás pero se acerca a los líderes en ambientes favorables |
| Abajo + b < 1 | Más plana | Abajo de la media y poco responsivo — perfil de riesgo |

---

**📐 Dispersión de los puntos**

- **Puntos próximos a la recta** → cultivar previsible (s² bajo) — lo que la recta promete es lo que entrega
- **Puntos dispersos** → comportamiento imprevisible (s² alto) — aun en ambientes similares, el cultivar reacciona de modo distinto
""")

    # Selector de cultivares — default: top 10 por media
    top10_er_default = (
        df_er.groupby("genotipo")["rendimiento"].mean()
        .sort_values(ascending=False).head(10).index.tolist()
    )
    cultivares_er_disp = sorted(df_final_er["genotipo"].tolist())
    sel_cult_er = st.multiselect(
        "Seleccione los cultivares para mostrar:",
        options=cultivares_er_disp,
        default=[c for c in top10_er_default if c in cultivares_er_disp],
        key="er_sel_cult",
    )

    if not sel_cult_er:
        st.info("Seleccione al menos un cultivar para mostrar el gráfico.")
    else:
        fig_er = go.Figure()

        # Range del índice ambiental
        idx_min_er = df_er["idx_amb"].min()
        idx_max_er = df_er["idx_amb"].max()
        x_idx_er   = np.linspace(idx_min_er, idx_max_er, 100)
        x_real_er  = x_idx_er + media_geral_er  # eje X en valores reales (qq/ha)

        # Paleta neutra (sin verde/naranja para no confundir con los status)
        PALETA_ER = [
            "#9B59B6", "#E91E63", "#00BCD4", "#795548",
            "#607D8B", "#FF5722", "#009688", "#673AB7",
            "#F06292", "#4DB6AC", "#A1887F", "#78909C",
        ]

        for i_c, cult in enumerate(sel_cult_er):
            cor_c = PALETA_ER[i_c % len(PALETA_ER)]
            grp_c = df_er[df_er["genotipo"] == cult]
            if grp_c.empty:
                continue
            y_c = grp_c["rendimiento"].values
            x_c = grp_c["idx_amb"].values
            X_c = np.column_stack([np.ones(len(y_c)), x_c])
            beta_c, _, _, _ = np.linalg.lstsq(X_c, y_c, rcond=None)
            a_c, b_c = beta_c

            row_info = df_final_er[df_final_er["genotipo"] == cult]
            s2_v = row_info["s2"].iloc[0]  if not row_info.empty else np.nan
            pi_v = row_info["Pi"].iloc[0]  if not row_info.empty else np.nan

            y_line = a_c + b_c * x_idx_er

            # Pontos
            x_obs = grp_c["idx_amb"].values + media_geral_er
            fig_er.add_trace(go.Scatter(
                x=x_obs,
                y=grp_c["rendimiento"].values,
                mode="markers",
                name=cult,
                marker=dict(color=cor_c, size=7, opacity=0.6,
                            line=dict(color="#FFFFFF", width=0.8)),
                legendgroup=cult,
                showlegend=False,
                customdata=np.stack([
                    grp_c["Ensayo"], grp_c["localidad"], grp_c["ano"],
                ], axis=-1),
                hovertemplate=(
                    f"<b>{cult}</b><br>"
                    "Media del ambiente: %{x:.1f} qq/ha<br>"
                    "Rendimiento: %{y:.1f} qq/ha<br>"
                    "Ensayo: %{customdata[0]}<br>"
                    "Localidad: %{customdata[1]}<br>"
                    "Campaña: %{customdata[2]}<extra></extra>"
                ),
            ))
            # Reta
            fig_er.add_trace(go.Scatter(
                x=x_real_er, y=y_line,
                mode="lines",
                name=cult,
                line=dict(color=cor_c, width=2),
                legendgroup=cult,
                showlegend=True,
                hovertemplate=(
                    f"<b>{cult}</b><br>"
                    f"b: {b_c:.3f} · s²: {s2_v:.3f} · Pi: {pi_v:.1f}<extra></extra>"
                ),
            ))

        # Linha de referência b=1
        y_ref_er = media_geral_er + 1.0 * x_idx_er
        fig_er.add_trace(go.Scatter(
            x=x_real_er, y=y_ref_er,
            mode="lines",
            name="Referencia (b=1)",
            line=dict(color="#555555", width=1.8, dash="dash"),
            hoverinfo="skip",
        ))
        # Linha vertical na média geral
        fig_er.add_vline(
            x=media_geral_er,
            line=dict(color="#444444", width=1.5, dash="dot"),
            annotation_text=f"Media general: {media_geral_er:.1f} qq/ha",
            annotation_position="top",
            annotation_font=dict(size=11, color="#222222", weight="bold"),
        )

        fig_er.update_layout(
            xaxis=dict(
                title=dict(text="<b>Rendimiento medio del ambiente (qq/ha)</b>",
                           font=dict(size=14, color="#111111")),
                tickfont=dict(size=12, color="#111111"),
                gridcolor="#E5E5E5",
            ),
            yaxis=dict(
                title=dict(text="<b>Rendimiento del cultivar (qq/ha)</b>",
                           font=dict(size=14, color="#111111")),
                tickfont=dict(size=12, color="#111111"),
                gridcolor="#E5E5E5",
            ),
            height=520,
            legend=dict(
                orientation="v", x=1.01, y=1, xanchor="left",
                font=dict(size=12, color="#111111"),
                itemsizing="constant",
            ),
            margin=dict(t=40, b=60, l=60, r=160),
            plot_bgcolor="#FFFFFF",
            paper_bgcolor="#FFFFFF",
            font=dict(family="Helvetica Neue, sans-serif", size=13, color="#111111"),
        )

        st.plotly_chart(fig_er, use_container_width=True)
        caption_dark(
            "ℹ️ Recta más inclinada que la referencia (b > 1) = responsivo · "
            "recta más plana (b < 1) = estable · "
            "puntos dispersos = comportamiento imprevisible (s² alto)."
        )

        # ────────────────────────────────────────────────────────────────────
        # PARTE 2 — RÉGUAS DE ADAPTABILIDADE
        # ────────────────────────────────────────────────────────────────────
        st.markdown("<br>", unsafe_allow_html=True)
        st.markdown("#### Regla de Adaptabilidad")
        caption_dark(
            "Posición del marcador basada en el coeficiente b de la regresión · "
            "b = 1 = referencia (centro)"
        )

        with st.popover("ℹ️ Cómo interpretar · Regla de Adaptabilidad", use_container_width=False):
            st.markdown("""
**📌 Lo que muestra esta regla**

Posiciona cada cultivar en el espectro de **sensibilidad al ambiente**, basado en el coeficiente **b** de Eberhart & Russell.

> ⚠️ **Importante:** ambos extremos de la regla son solo **posiciones en el espectro**, no calificaciones. Un cultivar muy estable (b bajo) NO es "peor" que uno muy responsivo (b alto) — son perfiles distintos. Las colores azul/gris fueron elegidos justamente para evitar la lectura "rojo = malo / verde = bueno".

| Posición | b | Significado práctico |
|----------|---|----------------------|
| Muy estable    | b < 0.7    | Poco sensible al ambiente — producción consistente entre ambientes |
| Estable        | b 0.7–0.9  | Levemente estable — responde menos a las variaciones del ambiente |
| Referencia     | b ≈ 1.0    | Sigue el ambiente — comportamiento medio del conjunto |
| Responsivo     | b 1.1–1.3  | Responde más a las mejorías del ambiente |
| Muy responsivo | b > 1.3    | Mayor amplitud entre ambientes buenos y malos |

> El **b no mide rendimiento** — un cultivar con b bajo puede ser muy productivo o poco productivo. Combine con la media del cultivar y el Pi de Lin & Binns para una recomendación completa.
""")

        def _regua_svg_arg(cultivar: str, b_val: float, media_sc: float, n_amb: int,
                            cor_cult: str, W: int = 580) -> str:
            b_pct  = max(0.0, min(1.0, b_val / 2.0))
            H      = 130
            pad_l, pad_r = 50, 50
            bar_w  = W - pad_l - pad_r
            bar_h  = 30
            bar_y  = 62
            mx     = pad_l + b_pct * bar_w

            if b_val < 0.7:    classe = "Poco sensible al ambiente — producción estable entre ambientes"
            elif b_val < 0.9:  classe = "Levemente estable — responde menos a las variaciones del ambiente"
            elif b_val < 1.1:  classe = "Sigue el ambiente — comportamiento medio del conjunto"
            elif b_val < 1.3:  classe = "Responsivo — responde proporcionalmente más a las mejorías"
            else:              classe = "Altamente responsivo — mayor amplitud entre ambientes"

            gid = cultivar.replace(" ", "_").replace("/", "_").replace(".", "_")
            svg = f"""<svg id="svg_{gid}" viewBox="0 0 {W} {H}" xmlns="http://www.w3.org/2000/svg" style="width:100%;max-width:{W}px;">
  <defs>
    <linearGradient id="g_{gid}" x1="0%" y1="0%" x2="100%" y2="0%">
      <stop offset="0%"   stop-color="#D6EAF8"/>
      <stop offset="25%"  stop-color="#85C1E9"/>
      <stop offset="50%"  stop-color="#3498DB"/>
      <stop offset="75%"  stop-color="#2874A6"/>
      <stop offset="100%" stop-color="#1F618D"/>
    </linearGradient>
    <filter id="sh_{gid}"><feDropShadow dx="0" dy="2" stdDeviation="3" flood-color="rgba(0,0,0,0.15)"/></filter>
  </defs>
  <text x="{W//2}" y="18" text-anchor="middle" font-family="Helvetica Neue,sans-serif" font-size="13" font-weight="700" fill="#1A1A1A">{cultivar}</text>
  <text x="{W//2}" y="36" text-anchor="middle" font-family="Helvetica Neue,sans-serif" font-size="13" fill="#1A1A1A">b = {b_val:.3f}  ·  {media_sc:.1f} qq/ha  ·  {n_amb} amb.</text>
  <rect x="{pad_l}" y="{bar_y}" width="{bar_w}" height="{bar_h}" rx="15" ry="15" fill="url(#g_{gid})" filter="url(#sh_{gid})"/>
  <line x1="{pad_l + bar_w//2}" y1="{bar_y+4}" x2="{pad_l + bar_w//2}" y2="{bar_y+bar_h-4}" stroke="white" stroke-width="1.5" stroke-dasharray="4,3" opacity="0.8"/>
  <polygon points="{mx},{bar_y-3} {mx-10},{bar_y-16} {mx+10},{bar_y-16}" fill="{cor_cult}" stroke="white" stroke-width="1.5"/>
  <circle cx="{mx}" cy="{bar_y-3}" r="3.5" fill="white"/>
  <text x="{W//2}" y="{bar_y+bar_h+18}" text-anchor="middle" font-family="Helvetica Neue,sans-serif" font-size="12" font-weight="600" fill="#1A1A1A">{classe}</text>
</svg>"""
            return svg, gid

        def _regua_referencia_arg(W: int = 900) -> str:
            H = 155
            pad_l, pad_r = 80, 80
            bar_w = W - pad_l - pad_r
            bar_h = 32
            bar_y = 60
            cx    = pad_l + bar_w // 2
            zonas = [
                (pad_l,                  "Muy\nestable",   "#5499C7"),
                (pad_l + bar_w*0.375,    "Estable",        "#2874A6"),
                (cx,                     "Referencia\nb=1","#555555"),
                (pad_l + bar_w*0.625,    "Responsivo",     "#1F618D"),
                (pad_l + bar_w,          "Muy\nresponsivo","#154360"),
            ]
            ticks = ""
            for tx, lbl, cor in zonas:
                lines = lbl.split("\n")
                y0 = bar_y + bar_h + 24   # espacio mayor entre tick y texto
                for li, ln in enumerate(lines):
                    ticks += (
                        f'<text x="{tx}" y="{y0 + li*15}" text-anchor="middle" '
                        f'font-family="Helvetica Neue,sans-serif" font-size="12" '
                        f'fill="{cor}" font-weight="700">{ln}</text>'
                    )
                ticks += (
                    f'<line x1="{tx}" y1="{bar_y+bar_h}" x2="{tx}" y2="{bar_y+bar_h+8}" '
                    f'stroke="{cor}" stroke-width="2"/>'
                )
            return f"""<svg viewBox="0 0 {W} {H}" xmlns="http://www.w3.org/2000/svg" style="width:100%;max-width:{W}px;">
  <defs>
    <linearGradient id="ref_ruler_arg" x1="0%" y1="0%" x2="100%" y2="0%">
      <stop offset="0%"   stop-color="#D6EAF8"/>
      <stop offset="25%"  stop-color="#85C1E9"/>
      <stop offset="50%"  stop-color="#3498DB"/>
      <stop offset="75%"  stop-color="#2874A6"/>
      <stop offset="100%" stop-color="#1F618D"/>
    </linearGradient>
    <filter id="sh_ref_arg"><feDropShadow dx="0" dy="2" stdDeviation="4" flood-color="rgba(0,0,0,0.12)"/></filter>
  </defs>
  <text x="{W//2}" y="20" text-anchor="middle" font-family="Helvetica Neue,sans-serif" font-size="14" font-weight="700" fill="#1A1A1A">Cómo interpretar la regla</text>
  <text x="{pad_l}" y="42" text-anchor="start" font-family="Helvetica Neue,sans-serif" font-size="12" fill="#6B7280">Menos sensible al ambiente</text>
  <text x="{W-pad_r}" y="42" text-anchor="end" font-family="Helvetica Neue,sans-serif" font-size="12" fill="#6B7280">Más sensible al ambiente</text>
  <rect x="{pad_l}" y="{bar_y}" width="{bar_w}" height="{bar_h}" rx="16" ry="16" fill="url(#ref_ruler_arg)" filter="url(#sh_ref_arg)"/>
  <line x1="{cx}" y1="{bar_y+5}" x2="{cx}" y2="{bar_y+bar_h-5}" stroke="white" stroke-width="1.5" stroke-dasharray="4,3" opacity="0.8"/>
  {ticks}
</svg>"""

        # Régua de referência (centralizada)
        import streamlit.components.v1 as components_er
        components_er.html(
            f"<div style='display:flex;justify-content:center;padding:8px 0 4px;'>"
            f"{_regua_referencia_arg()}</div>",
            height=175,
        )
        st.markdown("<div style='margin:8px 0;'></div>", unsafe_allow_html=True)

        # Réguas individuais — 2 por linha
        b_map_er = {}
        for cult in sel_cult_er:
            grp_c = df_er[df_er["genotipo"] == cult]
            if len(grp_c) >= 2:
                y_c = grp_c["rendimiento"].values
                x_c = grp_c["idx_amb"].values
                X_c = np.column_stack([np.ones(len(y_c)), x_c])
                beta_c, _, _, _ = np.linalg.lstsq(X_c, y_c, rcond=None)
                b_map_er[cult] = {
                    "b":     beta_c[1],
                    "media": grp_c["rendimiento"].mean(),
                    "n":     grp_c["chave_amb"].nunique(),
                }
        cults_reg = [c for c in sel_cult_er if c in b_map_er]

        for i_pair in range(0, len(cults_reg), 2):
            par = cults_reg[i_pair:i_pair + 2]
            cols_par = st.columns(2)   # siempre 2 columnas (segunda queda vacía si impar)
            for ci_pair, cult in enumerate(par):
                info_c = b_map_er[cult]
                cor_c  = PALETA_ER[sel_cult_er.index(cult) % len(PALETA_ER)]
                svg_c, gid_c = _regua_svg_arg(cult, info_c["b"], info_c["media"], info_c["n"], cor_c)
                # nombre limpio para el archivo PNG
                fn_png = "regla_" + cult.replace(" ", "_").replace("/", "_").replace(".", "_") + ".png"
                container_c = (
                    f"<div style='background:#FFFFFF;padding:12px 8px 8px;"
                    f"border-radius:8px;width:100%;box-sizing:border-box;'>"
                    f"{svg_c}"
                    f"<div style='text-align:center;margin-top:8px;'>"
                    f"<button onclick='baixar_{gid_c}()' "
                    f"style=\"padding:7px 16px;background:#ECF0F1;color:#2C3E50;"
                    f"border:1px solid #BDC3C7;border-radius:5px;cursor:pointer;"
                    f"font-size:12px;font-weight:600;"
                    f"font-family:Helvetica Neue,sans-serif;\">"
                    f"📥 Descargar PNG</button></div></div>"
                    f"<script>"
                    f"function baixar_{gid_c}() {{"
                    f"  const svg = document.getElementById('svg_{gid_c}');"
                    f"  const xml = new XMLSerializer().serializeToString(svg);"
                    f"  const canvas = document.createElement('canvas');"
                    f"  canvas.width = 1160; canvas.height = 260;"
                    f"  const ctx = canvas.getContext('2d');"
                    f"  ctx.fillStyle = '#FFFFFF';"
                    f"  ctx.fillRect(0, 0, canvas.width, canvas.height);"
                    f"  const img = new Image();"
                    f"  img.onload = function() {{"
                    f"    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);"
                    f"    const a = document.createElement('a');"
                    f"    a.download = '{fn_png}';"
                    f"    a.href = canvas.toDataURL('image/png');"
                    f"    a.click();"
                    f"  }};"
                    f"  const blob = new Blob([xml], {{type: 'image/svg+xml;charset=utf-8'}});"
                    f"  img.src = URL.createObjectURL(blob);"
                    f"}}"
                    f"</script>"
                )
                with cols_par[ci_pair]:
                    components_er.html(container_c, height=200)

    # ────────────────────────────────────────────────────────────────────────
    # PARTE 3 — DISPERSIÓN POR CUADRANTES (b × s², tamaño = Pi)
    # ────────────────────────────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown("#### Dispersión por Cuadrantes — Adaptabilidad × Estabilidad")
    caption_dark(
        "Posición = b (adaptabilidad) × s² (estabilidad) · "
        "Tamaño del punto = superioridad Lin & Binns (mayor = mejor)."
    )

    st.info(
        "💡 **Las colores aquí tienen sentido distinto al de la Regla de Adaptabilidad.** "
        "En la regla, rojo y verde indican apenas *dónde* está el cultivar en el espectro de "
        "sensibilidad — ningún extremo es malo. Aquí, las colores indican el **desempeño combinado**: "
        "verde = responsivo Y estable (ideal) · rojo = poco responsivo E imprevisible (atención).",
        icon=None,
    )

    with st.popover("ℹ️ Cómo interpretar · Cuadrantes", use_container_width=False):
        st.markdown("""
**📌 Lo que muestra este gráfico**

Cada punto es un cultivar. La posición + tamaño + tabla cuentan toda la historia.

---

**📐 Cómo leer los ejes**

- **Eje X (horizontal) → Adaptabilidad (b)** — cuánto el cultivar reacciona a la calidad del ambiente
  - Pontos a la **derecha de 1.0** → **responsivo**
  - Pontos a la **izquierda de 1.0** → **poco responsivo** (estable)

- **Eje Y (vertical) → Estabilidad (s²)** — cuánto el cultivar "sale de la línea" (impredecibilidad)
  - Pontos **abajo** de la línea → comportamiento **previsible**
  - Pontos **arriba** de la línea → comportamiento **imprevisible**

---

**🟩 Los 4 perfiles**

| Perfil | Posición | Significa |
|--------|----------|-----------|
| 🟢 **Alta Performance** | Derecha + abajo | Responsivo y previsible — el mejor perfil |
| 🟡 **Ambiente Favorable** | Derecha + arriba | Buen potencial pero imprevisible — apostar solo en alto potencial |
| 🔵 **Amplia Adaptación** | Izquierda + abajo | Consistente y seguro — buena escolha para ambientes adversos |
| 🔴 **Atención** | Izquierda + arriba | No aprovecha buenos ambientes y aún imprevisible — recomendación con cautela |

---

**🔵 Tamaño del punto — Lin & Binns (Pi)**

- **Punto mayor** → cultivar estuvo cerca del líder en la mayoría de los ambientes — alta superioridad
- **Punto menor** → cultivar quedó consistentemente atrás de los mejores en cada ambiente
""")

    COR_CAT_ER = {
        "STINE":      "#27AE60",
        "Destacados": "#F39C12",
        "Otros":      "#AEB6BF",
    }
    COR_BORDA_ER = {
        "STINE":      "#1E8449",
        "Destacados": "#B9770E",
        "Otros":      "#7F8C8D",
    }

    fig_disp = go.Figure()
    for cat_, cor_cat in COR_CAT_ER.items():
        df_c = df_final_er[df_final_er["categoria"] == cat_]
        if df_c.empty:
            continue
        fig_disp.add_trace(go.Scatter(
            x=df_c["b"],
            y=df_c["s2"],
            mode="markers+text",
            name=cat_,
            text=df_c["genotipo"],
            textposition="top center",
            textfont=dict(size=11, color="#111111", weight="bold"),
            marker=dict(
                color=cor_cat,
                size=df_c["pi_size"],
                line=dict(color=COR_BORDA_ER[cat_], width=1.5),
                opacity=0.90,
            ),
            customdata=df_c[["genotipo", "b", "s2", "Pi", "n_amb", "Cuadrante"]].values,
            hovertemplate=(
                "<b>%{customdata[0]}</b><br>"
                "b: %{customdata[1]:.3f}<br>"
                "s²: %{customdata[2]:.3f}<br>"
                "Pi: %{customdata[3]:.1f}<br>"
                "Ambientes: %{customdata[4]}<br>"
                "Perfil: %{customdata[5]}<extra></extra>"
            ),
        ))

    fig_disp.add_vline(x=1.0,         line=dict(color="#888", width=1.2, dash="dash"))
    fig_disp.add_hline(y=s2_medio_er, line=dict(color="#888", width=1.2, dash="dash"))

    x_min_disp  = df_final_er["b"].min()  - 0.1
    x_max_disp  = df_final_er["b"].max()  + 0.1
    s2_max_disp = df_final_er["s2"].max() if df_final_er["s2"].notna().any() else 1

    # Fajas coloreadas por cuadrante (fondo, capa "below")
    # Extensión un poco más allá de los datos para garantizar cobertura completa
    pad_x_disp = (x_max_disp - x_min_disp) * 0.5
    pad_y_disp = s2_max_disp * 0.5

    # 🔵 Amplia Adaptación (b < 1, s² ≤ medio) — abajo izquierda
    fig_disp.add_shape(
        type="rect", layer="below",
        x0=x_min_disp - pad_x_disp, x1=1.0,
        y0=-pad_y_disp,             y1=s2_medio_er,
        fillcolor="rgba(41,128,185,0.10)",
        line=dict(width=0),
    )
    # 🟢 Alta Performance (b ≥ 1, s² ≤ medio) — abajo derecha
    fig_disp.add_shape(
        type="rect", layer="below",
        x0=1.0,                       x1=x_max_disp + pad_x_disp,
        y0=-pad_y_disp,               y1=s2_medio_er,
        fillcolor="rgba(39,174,96,0.10)",
        line=dict(width=0),
    )
    # 🔴 Atención (b < 1, s² > medio) — arriba izquierda
    fig_disp.add_shape(
        type="rect", layer="below",
        x0=x_min_disp - pad_x_disp, x1=1.0,
        y0=s2_medio_er,             y1=s2_max_disp + pad_y_disp,
        fillcolor="rgba(231,76,60,0.10)",
        line=dict(width=0),
    )
    # 🟡 Ambiente Favorable (b ≥ 1, s² > medio) — arriba derecha
    fig_disp.add_shape(
        type="rect", layer="below",
        x0=1.0,                       x1=x_max_disp + pad_x_disp,
        y0=s2_medio_er,               y1=s2_max_disp + pad_y_disp,
        fillcolor="rgba(243,156,18,0.10)",
        line=dict(width=0),
    )

    fig_disp.add_annotation(x=1.0, y=0.0, xref="paper", yref="paper",
                             xanchor="right", yanchor="bottom",
                             xshift=-6, yshift=6,
                             text="🟢 Alta Performance",   showarrow=False,
                             font=dict(size=12, color="#27AE60", weight="bold"),
                             bgcolor="rgba(255,255,255,0.85)")
    fig_disp.add_annotation(x=1.0, y=1.0, xref="paper", yref="paper",
                             xanchor="right", yanchor="top",
                             xshift=-6, yshift=-6,
                             text="🟡 Ambiente Favorable", showarrow=False,
                             font=dict(size=12, color="#F39C12", weight="bold"),
                             bgcolor="rgba(255,255,255,0.85)")
    fig_disp.add_annotation(x=0.0, y=0.0, xref="paper", yref="paper",
                             xanchor="left", yanchor="bottom",
                             xshift=6, yshift=6,
                             text="🔵 Amplia Adaptación",  showarrow=False,
                             font=dict(size=12, color="#2980B9", weight="bold"),
                             bgcolor="rgba(255,255,255,0.85)")
    fig_disp.add_annotation(x=0.0, y=1.0, xref="paper", yref="paper",
                             xanchor="left", yanchor="top",
                             xshift=6, yshift=-6,
                             text="🔴 Atención",            showarrow=False,
                             font=dict(size=12, color="#E74C3C", weight="bold"),
                             bgcolor="rgba(255,255,255,0.85)")

    fig_disp.update_layout(
        xaxis=dict(
            title=dict(text="<b>b — Adaptabilidad (b = 1: adaptación amplia)</b>",
                       font=dict(size=14, color="#111111")),
            tickfont=dict(size=12, color="#111111", weight="bold"),
            gridcolor="#E5E5E5",
            range=[x_min_disp, x_max_disp],
        ),
        yaxis=dict(
            title=dict(text="<b>s² — Estabilidad (menor = más estable)</b>",
                       font=dict(size=14, color="#111111")),
            tickfont=dict(size=12, color="#111111", weight="bold"),
            gridcolor="#E5E5E5",
            range=[0, s2_max_disp * 1.20],   # más espacio arriba para que el nombre del cultivar no quede cortado
        ),
        height=560,
        legend=dict(
            title=dict(text="<b>Categoría</b>", font=dict(size=12, color="#111111")),
            orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0,
            font=dict(size=12, color="#111111", weight="bold"),
        ),
        margin=dict(t=60, b=60, l=70, r=40),
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
        font=dict(family="Helvetica Neue, sans-serif", size=13, color="#111111"),
    )

    st.plotly_chart(fig_disp, use_container_width=True)
    caption_dark(
        f"ℹ️ **Eberhart & Russell:** b = adaptabilidad (referencia = 1,0) · s² = desvío de la regresión · "
        f"s² medio del conjunto = {s2_medio_er:.3f}. **Lin & Binns:** tamaño del punto proporcional al Pi — "
        f"puntos **mayores** = mayor superioridad. Cultivares con menos de **{MIN_AMBIENTES_ER}** ambientes "
        f"fueron excluidos."
    )

    # ────────────────────────────────────────────────────────────────────────
    # PARTE 4 — TABLA RESUMO
    # ────────────────────────────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown("#### Tabla Resumen")

    def _label_responsiv(b_v):
        if pd.isna(b_v):  return "—"
        if b_v > 1.15:    return f"Alta ({b_v:.2f})"
        if b_v >= 0.85:   return f"Amplia ({b_v:.2f})"
        return f"Baja ({b_v:.2f})"

    def _label_estabil(s2_v, s2_med):
        if pd.isna(s2_v):           return "—"
        if s2_v <= s2_med * 0.5:    return f"Alta ({s2_v:.2f})"
        if s2_v <= s2_med:          return f"Media ({s2_v:.2f})"
        return f"Baja ({s2_v:.2f})"

    df_tab_er = df_final_er.sort_values("Pi", ascending=True).reset_index(drop=True)
    df_tab_er["Ranking"] = df_tab_er.index + 1
    medalhas_er = {1: "🥇", 2: "🥈", 3: "🥉"}
    df_tab_er["Ranking"] = df_tab_er["Ranking"].apply(
        lambda r: f"{medalhas_er.get(r, '')} {r}º".strip()
    )
    df_tab_er["Δ Líder (qq/ha)"] = df_tab_er["delta_lider"].apply(
        lambda d: 0.0 if (pd.notna(d) and d < 0.01) else (
            round(-d, 1) if pd.notna(d) else None
        )
    )

    df_resumen_er = pd.DataFrame({
        "Cultivar":         df_tab_er["genotipo"],
        "Categoría":        df_tab_er["categoria"],
        "Ambientes":        df_tab_er["n_amb"],
        "Media (qq/ha)":    df_tab_er["media"],
        "Responsividad":    df_tab_er["b"].apply(_label_responsiv),
        "Estabilidad":      df_tab_er.apply(lambda r: _label_estabil(r["s2"], s2_medio_er), axis=1),
        "Ranking":          df_tab_er["Ranking"],
        "Δ Líder (qq/ha)":  df_tab_er["Δ Líder (qq/ha)"],
        "Perfil":           df_tab_er["Cuadrante"],
    })

    ag_table(df_resumen_er, height=min(600, 80 + len(df_resumen_er) * 36))
    caption_dark(
        "ℹ️ **Δ Líder (qq/ha)** = diferencia media respecto al mejor en cada ambiente — "
        "0,0 significa que fue el mejor en todos los ambientes. "
        "**Ranking** basado en el índice Pi de Lin & Binns. "
        "**Responsividad** y **Estabilidad** por los coeficientes b y s² de Eberhart & Russell."
    )

    st.markdown("<br>", unsafe_allow_html=True)
    caption_dark("📥 Exporte la tabla completa de adaptabilidad y estabilidad.")
    bytes_er, fn_er = exportar_excel(
        {"Adaptabilidad_Estabilidad": df_resumen_er},
        "adaptabilidad_estabilidad_ARG",
    )
    st.download_button(
        label="📥 Descargar Excel",
        data=bytes_er,
        file_name=fn_er,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_adapt_estab",
    )

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 9 — HEATMAP (Cultivar × Localidad)
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo(
    "Heatmap",
    "¿Cómo es el desempeño de cada cultivar en cada localidad?",
    "Visualice de un golpe el comportamiento de cada cultivar a través de las localidades. "
    "Identifique adaptaciones específicas y ambientes problemáticos.",
)

with st.popover("ℹ️ Cómo interpretar · Heatmap", use_container_width=False):
    st.markdown("""
**📌 Lo que muestra esta tabla**

Cada celda combina **un cultivar (fila)** con **una localidad (columna)**. La intensidad
del color indica el desempeño en aquella combinación. Celdas vacías significan
que el cultivar no fue probado en aquella localidad.

---

**📊 Métricas disponibles**

- **Rendimiento (qq/ha o kg/ha)** — valor absoluto. Escala diverging centrada en el **promedio del conjunto** — rojo abajo, amarillo en el promedio, verde arriba.
- **Producción Relativa (%)** — rendimiento del cultivar comparado al **líder del ambiente** (mejor cultivar de aquel Ensayo + localidad + año = 100%). Todos los demás tendrán PR ≤ 100%. Escala 60% (rojo) → 100% (verde).

---

**🎨 Paleta unificada**

Las dos métricas usan la misma paleta del panel BR: **rojo → amarillo → verde**.

---

**➕ Mostrar diferencia (opcional)**

Cuando habilitado, debajo del valor principal se muestra:
- En modo **Rendimiento**: diferencia al **promedio del conjunto** (en qq/ha o kg/ha)
- En modo **Producción Relativa**: diferencia al **líder del ambiente** en qq/ha o kg/ha (cuando el cultivar es el líder, aparece "líder" en lugar del valor)

---

**🎯 Lo que observar**

- **Filas con verde dominante** → cultivar consistente que se acerca al líder en muchos ambientes
- **Filas con celdas mucho más rojas o verdes** → cultivar con **adaptación específica** — funciona muy bien (o mucho peor) en ambientes particulares
- **Columnas con verde dominante** → localidad **favorable** (alto potencial)
- **Columnas con rojo dominante** → localidad **adversa** (baja productividad)
- **Celdas vacías** → faltan datos del cultivar en aquella localidad

---

**🎨 Colores de los cultivares (eje vertical)**

- 🟢 Verde — STINE
- 🟠 Naranja — destacados en la barra lateral
- ⚫ Gris — demás cultivares
""")

# ── Controles ────────────────────────────────────────────────────────────────
col_modo_hm, col_unidad_hm, col_diff_hm = st.columns(3)

with col_modo_hm:
    modo_hm = st.selectbox(
        "Métrica",
        options=["Rendimiento", "Producción Relativa (%)"],
        key="hm_modo",
        help="Rendimiento absoluto (qq/ha o kg/ha) o Producción Relativa al promedio del ensayo.",
    )

with col_unidad_hm:
    if modo_hm == "Rendimiento":
        usar_kgha_hm = st.checkbox(
            "Mostrar en kg/ha",
            value=False,
            key="hm_usar_kgha",
            help="Convierte qq/ha a kg/ha (multiplicando por 100).",
        )
    else:
        usar_kgha_hm = False
        st.markdown("&nbsp;", unsafe_allow_html=True)  # placeholder

with col_diff_hm:
    mostrar_diff_hm = st.checkbox(
        "Mostrar diferencia",
        value=False,
        key="hm_mostrar_diff",
        help="Muestra debajo del valor la diferencia (en qq/ha o kg/ha) "
             "respecto al promedio general del conjunto.",
    )

unidade_label_hm = "kg/ha" if usar_kgha_hm else "qq/ha"
fator_hm = 100 if usar_kgha_hm else 1

# ── Cálculo de los datos ─────────────────────────────────────────────────────
df_hm = df[df["rendimiento"].notna()].copy()
# Valor absoluto en qq/ha o kg/ha (siempre calculado para usar en la diferencia)
df_hm["valor_abs_hm"] = df_hm["rendimiento"] * fator_hm

# Líder por ambiente (Ensayo, localidad, año) — base de la Prod. Relativa estilo BR
GRP_HM = ["Ensayo", "localidad", "ano"]
df_hm["lider_amb_hm"]  = df_hm.groupby(GRP_HM)["rendimiento"].transform("max")
# Diferencia vs líder del ambiente, en qq/ha o kg/ha (siempre <= 0; 0 = es el líder)
df_hm["diff_lider_hm"] = (df_hm["rendimiento"] - df_hm["lider_amb_hm"]) * fator_hm
# PR = % del líder del ambiente
df_hm["pr_lider_hm"]   = np.where(
    df_hm["lider_amb_hm"] > 0,
    df_hm["rendimiento"] / df_hm["lider_amb_hm"] * 100,
    np.nan,
)

if modo_hm == "Producción Relativa (%)":
    df_hm["valor_hm"]    = df_hm["pr_lider_hm"]
    titulo_metrica       = "Prod. Rel. (% del líder)"
else:
    df_hm["valor_hm"]    = df_hm["valor_abs_hm"]
    titulo_metrica       = f"Rendimiento ({unidade_label_hm})"

# Filtra cultivares con al menos 2 observaciones
contagem_hm = df_hm.groupby("genotipo")["localidad"].count()
cultivares_hm_validos = contagem_hm[contagem_hm >= 2].index.tolist()
df_hm = df_hm[df_hm["genotipo"].isin(cultivares_hm_validos)]

if df_hm.empty:
    st.warning("⚠️ No hay datos suficientes para construir el heatmap.")
else:
    # Pivot principal (valor de la métrica)
    matriz_hm = df_hm.pivot_table(
        index="genotipo",
        columns="localidad",
        values="valor_hm",
        aggfunc="mean",
    )
    # Pivot absoluto (rendimiento medio por cultivar × localidad)
    matriz_abs_hm = df_hm.pivot_table(
        index="genotipo",
        columns="localidad",
        values="valor_abs_hm",
        aggfunc="mean",
    )
    # Pivot de la diferencia al líder del ambiente (para modo PR con diferencia)
    matriz_diff_lider_hm = df_hm.pivot_table(
        index="genotipo",
        columns="localidad",
        values="diff_lider_hm",
        aggfunc="mean",
    )

    # Ordena cultivares y localidades
    ordem_cult_hm = matriz_hm.mean(axis=1).sort_values(ascending=False).index.tolist()
    matriz_hm            = matriz_hm.reindex(ordem_cult_hm)
    matriz_abs_hm        = matriz_abs_hm.reindex(ordem_cult_hm)
    matriz_diff_lider_hm = matriz_diff_lider_hm.reindex(ordem_cult_hm)

    ordem_loc_hm  = matriz_hm.mean(axis=0).sort_values(ascending=False).index.tolist()
    matriz_hm            = matriz_hm[ordem_loc_hm]
    matriz_abs_hm        = matriz_abs_hm[ordem_loc_hm]
    matriz_diff_lider_hm = matriz_diff_lider_hm[ordem_loc_hm]

    # Promedio general (referencia para modo Rendimiento)
    media_geral_abs_hm = float(df_hm["valor_abs_hm"].mean())

    caption_dark(
        f"📊 Mostrando **{len(matriz_hm)}** cultivares × **{len(matriz_hm.columns)}** localidades · "
        f"métrica: **{titulo_metrica}** · promedio del conjunto: "
        f"**{media_geral_abs_hm:,.1f} {unidade_label_hm}**".replace(",", "X").replace(".", ",").replace("X", ".")
    )

    # ── Configuración de la escala — paleta del BR ────────────────────────────
    # Rojo → amarillo → verde (idéntica al panel BR)
    colorscale_hm = [
        [0.0, "#d73027"],   # rojo
        [0.5, "#fee08b"],   # amarillo
        [1.0, "#1a9850"],   # verde
    ]
    valores_validos_hm = matriz_hm.values[~np.isnan(matriz_hm.values)]
    if modo_hm == "Producción Relativa (%)":
        # Escala 60 → 100 (la base es el líder del ambiente, valores siempre ≤ 100)
        zmin_hm = 60.0
        zmax_hm = 100.0
        zmid_hm = None
    else:
        # Diverging centrada en el promedio del conjunto
        p_low_hm   = float(np.percentile(valores_validos_hm, 2))
        p_high_hm  = float(np.percentile(valores_validos_hm, 98))
        delta_max  = max(media_geral_abs_hm - p_low_hm, p_high_hm - media_geral_abs_hm)
        zmin_hm    = media_geral_abs_hm - delta_max
        zmax_hm    = media_geral_abs_hm + delta_max
        zmid_hm    = media_geral_abs_hm

    # ── Construcción del texto de cada celda ─────────────────────────────────
    text_data_hm = np.empty(matriz_hm.shape, dtype=object)
    for i_h in range(matriz_hm.shape[0]):
        for j_h in range(matriz_hm.shape[1]):
            v_h     = matriz_hm.iloc[i_h, j_h]
            v_abs_h = matriz_abs_hm.iloc[i_h, j_h]
            d_lid_h = matriz_diff_lider_hm.iloc[i_h, j_h]
            if pd.isna(v_h):
                text_data_hm[i_h, j_h] = ""
                continue

            # Línea principal con el valor de la métrica
            if modo_hm == "Producción Relativa (%)":
                s_principal = f"{v_h:.0f}%"
            elif usar_kgha_hm:
                s_principal = f"{int(round(v_h)):,}".replace(",", ".")
            else:
                s_principal = f"{v_h:.1f}".replace(".", ",")

            # Diferencia (opcional)
            if mostrar_diff_hm:
                if modo_hm == "Producción Relativa (%)":
                    # vs líder del ambiente: si es 0 (o muy próximo) = es el líder
                    if pd.notna(d_lid_h) and d_lid_h >= -0.05:
                        s_diff = "líder"
                    else:
                        if usar_kgha_hm:
                            s_diff = f"{int(round(d_lid_h)):+,}".replace(",", ".")
                        else:
                            s_diff = f"{d_lid_h:+.1f}".replace(".", ",")
                else:
                    # vs promedio del conjunto
                    diff_h = v_abs_h - media_geral_abs_hm
                    if usar_kgha_hm:
                        s_diff = f"{int(round(diff_h)):+,}".replace(",", ".")
                    else:
                        s_diff = f"{diff_h:+.1f}".replace(".", ",")
                text_data_hm[i_h, j_h] = (
                    f"<b>{s_principal}</b>"
                    f"<br><span style='font-size:9px;'>{s_diff}</span>"
                )
            else:
                text_data_hm[i_h, j_h] = f"<b>{s_principal}</b>"

    # ── Heatmap ───────────────────────────────────────────────────────────────
    # customdata: en modo PR, diferença vs líder; en modo Rendimiento, vs promedio
    if modo_hm == "Producción Relativa (%)":
        custom_hm     = matriz_diff_lider_hm.values
        hover_diff_lbl = "Δ líder"
    else:
        custom_hm     = matriz_abs_hm.values - media_geral_abs_hm
        hover_diff_lbl = "Δ promedio"

    hover_diff_hm = ""
    if mostrar_diff_hm:
        hover_diff_hm = f"<br>{hover_diff_lbl}: %{{customdata:+.1f}} {unidade_label_hm}"

    fig_hm = go.Figure(data=go.Heatmap(
        z=matriz_hm.values,
        x=list(matriz_hm.columns),
        y=list(matriz_hm.index),
        customdata=custom_hm,
        colorscale=colorscale_hm,
        zmin=zmin_hm, zmax=zmax_hm, zmid=zmid_hm,
        text=text_data_hm,
        texttemplate="%{text}",
        textfont=dict(size=10, color="#1A1A1A"),
        hoverongaps=False,
        hovertemplate=(
            "<b>%{y}</b> en <b>%{x}</b><br>"
            f"{titulo_metrica}: %{{z:.2f}}"
            f"{hover_diff_hm}<extra></extra>"
        ),
        colorbar=dict(
            title=dict(text=f"<b>{titulo_metrica}</b>", side="right",
                       font=dict(size=12, color="#111111")),
            tickfont=dict(size=11, color="#111111"),
            thickness=14, len=0.85,
        ),
        xgap=2, ygap=2,
    ))

    # ── Layout ────────────────────────────────────────────────────────────────
    altura_hm = max(500, len(matriz_hm) * (32 if mostrar_diff_hm else 26) + 140)

    fig_hm.update_layout(
        height=altura_hm,
        plot_bgcolor="#FFFFFF",
        paper_bgcolor="#FFFFFF",
        font=dict(family="Helvetica Neue, sans-serif", size=12, color="#111111"),
        xaxis=dict(
            title=dict(text="<b>Localidad</b>", font=dict(size=14, color="#111111")),
            tickfont=dict(size=11, color="#111111", weight="bold"),
            tickangle=-45,
            side="bottom",
            showgrid=False,
        ),
        yaxis=dict(
            title="",
            automargin=True,
            showgrid=False,
            showticklabels=False,
            autorange="reversed",   # mejor cultivar arriba
        ),
        margin=dict(t=60, b=140, l=200, r=120),
    )

    # Annotations coloridas dos cultivares no eixo Y
    COR_TEXTO_HM = {
        "STINE":      "#1E8449",
        "Destacados": "#B9770E",
        "Otros":      "#566573",
    }
    for cultivar in matriz_hm.index:
        empresa_c   = _empresa_de(cultivar)
        es_stine_c  = empresa_c == "ST"
        destacado_c = (cultivar in genos_destaque) if genos_destaque else False
        if es_stine_c:    cat_hm = "STINE"
        elif destacado_c: cat_hm = "Destacados"
        else:             cat_hm = "Otros"
        cor_txt_hm = COR_TEXTO_HM[cat_hm]
        fig_hm.add_annotation(
            x=0, xref="paper",
            y=cultivar, yref="y",
            text=f"<b>{cultivar}</b>",
            showarrow=False,
            xanchor="right",
            yanchor="middle",
            xshift=-6,
            font=dict(size=11, color=cor_txt_hm, weight="bold"),
        )

    st.plotly_chart(fig_hm, use_container_width=True)

    caption_dark(
        "ℹ️ **Verde** = mejor desempeño · **rojo** = peor · **amarillo** = en el medio · "
        "celdas vacías = cultivar no fue probado en aquella localidad. "
        "**Cultivares** ordenados por media descendente · **localidades** ordenadas por promedio del conjunto."
    )

    # ── Tabla de exportación ──────────────────────────────────────────────────
    st.markdown("<br>", unsafe_allow_html=True)
    caption_dark("📥 Exporte la matriz completa del heatmap.")

    df_hm_export = matriz_hm.round(2).reset_index().rename(columns={"genotipo": "Cultivar"})
    nome_metrica_export = (
        "ProdRelativa" if modo_hm == "Producción Relativa (%)" else
        f"Rendimiento_{unidade_label_hm.replace('/', '_')}"
    )
    bytes_hm, fn_hm = exportar_excel(
        {"Heatmap": df_hm_export},
        f"heatmap_{nome_metrica_export}_ARG",
    )
    st.download_button(
        label="📥 Descargar Excel",
        data=bytes_hm,
        file_name=fn_hm,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="dl_heatmap",
    )

# ════════════════════════════════════════════════════════════════════════════════
# (PRÓXIMAS SEÇÕES SERÃO ADICIONADAS AQUI INCREMENTALMENTE)
# ════════════════════════════════════════════════════════════════════════════════
