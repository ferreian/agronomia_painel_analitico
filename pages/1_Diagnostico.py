"""
pages/1_Diagnostico.py — Diagnóstico de Datos · Stine Argentina
"""
import io
from datetime import date

import numpy as np
import pandas as pd
import streamlit as st

from utils.theme import aplicar_tema, page_header, secao_titulo
from utils.loader import carregar_base

st.set_page_config(
    page_title="Diagnóstico · Stine ARG",
    page_icon="🔄",
    layout="wide",
    initial_sidebar_state="expanded",
)

aplicar_tema()
page_header(
    "Diagnóstico de Datos",
    "Estado de carga y verificación de inconsistencias.",
    imagem="App development-bro.png",
)

st.markdown("""
<style>
.resumo-card { background:#fff; border:1px solid #E5E7EB; border-radius:10px; padding:1rem 1.2rem; }
.resumo-card-ok   { border-left: 4px solid #27AE60; }
.resumo-card-warn { border-left: 4px solid #F59E0B; }
.resumo-card-err  { border-left: 4px solid #E74C3C; }
</style>
""", unsafe_allow_html=True)

# ── Botón de actualización ───────────────────────────────────────────────────
col_btn, col_info = st.columns([1, 3])
with col_btn:
    if st.button("▶ Actualizar datos", type="primary", use_container_width=True):
        st.cache_data.clear()
        st.rerun()
with col_info:
    st.info("Si actualizó el archivo Base_APP_ARG.xlsx o el de-para de regiones, "
            "haga clic en Actualizar para forzar la recarga.", icon="ℹ️")

st.divider()

# ── Carga ────────────────────────────────────────────────────────────────────
with st.spinner("Cargando base ARG..."):
    # IMPORTANTE: lemos la base CRUDA (sin defensas) para reportar
    # inconsistencias reales que el equipo ARG necesita corregir.
    # Las demás páginas usan carregar_base() (con defensas activas).
    dados = carregar_base(aplicar_defesas=False)

if not dados["ok"]:
    st.error(f"❌ Error al cargar la base: {dados.get('erro', '')}")
    st.stop()

df_full = dados["df"]
campanhas_disp = dados["campanhas"]

# ── Filtro de campaña (sidebar) ──────────────────────────────────────────────
with st.sidebar:
    st.markdown(
        '<p style="font-size:11px;font-weight:600;color:#6B7280;text-transform:uppercase;'
        'letter-spacing:0.05em;padding:0.5rem 0 0.2rem;">Filtrar análisis</p>',
        unsafe_allow_html=True,
    )
    opcoes = ["Todas las campañas"] + campanhas_disp
    camp_sel = st.selectbox("Campaña", options=opcoes, key="diag_camp")

if camp_sel != "Todas las campañas":
    df = df_full[df_full["ano"] == camp_sel].copy()
else:
    df = df_full.copy()

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 1 — STATUS DE CARGA POR CAMPAÑA
# ════════════════════════════════════════════════════════════════════════════════
secao_titulo("Datos", "Estado de Carga",
             "Verificación de las campañas presentes en la base.")

cols = st.columns(len(campanhas_disp))
for i, c in enumerate(campanhas_disp):
    sub = df_full[df_full["ano"] == c]
    with cols[i]:
        n_lin   = len(sub)
        n_ens   = sub["Ensayo"].nunique()    if "Ensayo"    in sub.columns else 0
        n_loc   = sub["localidad"].nunique() if "localidad" in sub.columns else 0
        st.markdown(f"""
<div class="resumo-card resumo-card-ok">
  <p style="font-size:12px;color:#6B7280;font-weight:600;text-transform:uppercase;
            letter-spacing:0.05em;margin:0 0 4px;">Campaña {c}</p>
  <p style="font-size:18px;font-weight:700;margin:0;color:#1A1A1A;">✅ {n_lin:,} registros</p>
  <p style="font-size:13px;color:#374151;margin:4px 0 0;">
    {n_ens} ensayos · {n_loc} localidades
  </p>
</div>
""", unsafe_allow_html=True)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 2 — VISIÓN CONSOLIDADA
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Consolidación", "Cómo está la base hoy",
             f"Retrato de {'todas las campañas' if camp_sel == 'Todas las campañas' else f'la campaña {camp_sel}'}.")

col_m1, col_m2, col_m3, col_m4, col_m5 = st.columns(5)
col_m1.metric("Registros",   f"{len(df):,}")
col_m2.metric("Campañas",    df["ano"].nunique() if "ano" in df.columns else 0)
col_m3.metric("Localidades", df["localidad"].nunique() if "localidad" in df.columns else 0)
col_m4.metric("Cultivares",  df["genotipo"].nunique() if "genotipo" in df.columns else 0)
col_m5.metric("Regiones",    df["region"].nunique() if "region" in df.columns else 0)

resumo = (
    df.groupby("ano", dropna=False)
      .agg(Registros=("ano", "count"),
           Ensayos=("Ensayo", "nunique"),
           Localidades=("localidad", "nunique"),
           Cultivares=("genotipo", "nunique"),
           Regiones=("region", "nunique"))
      .reset_index()
      .rename(columns={"ano": "Campaña"})
)
st.dataframe(resumo, use_container_width=True, hide_index=True)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 3 — CALIDAD: ÍNDICE AMBIENTAL
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Calidad", "Índice Ambiental",
             "El índice ambiental representa el potencial promedio de un ensayo. "
             "Debe ser constante dentro del mismo ensayo/localidad y aproximarse a la "
             "media de rendimiento de los materiales evaluados.")

# 3.1 Inconsistência: múltiplos valores no mesmo ensaio/localidad/campaña
COLS_CHAVE = ["Ensayo", "localidad", "ano"]
g = df.groupby(COLS_CHAVE)["indice_ambiental"].nunique().reset_index(name="n_valores")
ensaios_inconsistentes = g[g["n_valores"] > 1]

# 3.2 Divergência declarado vs calculado
df_calc = (df.groupby(COLS_CHAVE)
             .agg(ia_declarado=("indice_ambiental", "first"),
                  ia_calculado=("rendimiento", "mean"),
                  n_materiales=("genotipo", "nunique"))
             .reset_index())
df_calc["divergencia_pct"] = (
    (df_calc["ia_declarado"] - df_calc["ia_calculado"]).abs()
    / df_calc["ia_calculado"].replace(0, np.nan) * 100
)
divergentes = df_calc[df_calc["divergencia_pct"] > 5].sort_values("divergencia_pct", ascending=False)

# Métricas
c1, c2, c3 = st.columns(3)
c1.metric("Ensayos verificados", f"{len(df_calc):,}")
c2.metric("Inconsistentes (varios valores)", f"{len(ensaios_inconsistentes):,}",
          delta=None if len(ensaios_inconsistentes) == 0 else f"-{len(ensaios_inconsistentes)}",
          delta_color="inverse")
c3.metric("Divergencia > 5% (declarado vs calculado)", f"{len(divergentes):,}",
          delta=None if len(divergentes) == 0 else f"-{len(divergentes)}",
          delta_color="inverse")

if len(ensaios_inconsistentes) > 0:
    with st.expander(f"⚠️ {len(ensaios_inconsistentes)} ensayo(s) con varios valores de índice ambiental",
                     expanded=False):
        st.caption("Estos ensayos tienen filas con valores diferentes de índice ambiental. "
                   "Probable error de digitación.")
        det = (df.merge(ensaios_inconsistentes[COLS_CHAVE], on=COLS_CHAVE)
                 [COLS_CHAVE + ["genotipo", "rendimiento", "indice_ambiental"]]
                 .sort_values(COLS_CHAVE))
        st.dataframe(det, use_container_width=True, hide_index=True)

if len(divergentes) > 0:
    with st.expander(f"⚠️ {len(divergentes)} ensayo(s) con divergencia > 5%", expanded=False):
        st.caption("Diferencia entre el índice ambiental declarado y la media real de rendimiento "
                   "del ensayo. Inspeccione los casos extremos.")
        st.dataframe(
            divergentes.assign(
                ia_declarado    = divergentes["ia_declarado"].round(2),
                ia_calculado    = divergentes["ia_calculado"].round(2),
                divergencia_pct = divergentes["divergencia_pct"].round(1),
            ),
            use_container_width=True,
            hide_index=True,
        )

if len(ensaios_inconsistentes) == 0 and len(divergentes) == 0:
    st.success("✅ Índice ambiental consistente en todos los ensayos.")

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 4 — CALIDAD: OUTLIERS DE RENDIMIENTO
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Calidad", "Outliers de Rendimiento",
             "Valores absurdos (probables errores de digitación) y desvíos extremos "
             "dentro de cada ensayo (±3 desvíos estándar).")

# 4.1 Valores absurdos (fora do range razoável de milho)
RENDIM_MIN, RENDIM_MAX = 20, 200
mask_absurdo = df["rendimiento"].notna() & ~df["rendimiento"].between(RENDIM_MIN, RENDIM_MAX)
absurdos = df.loc[mask_absurdo, COLS_CHAVE + ["genotipo", "rendimiento"]].copy()

# 4.2 Outliers ±3DP dentro de cada ensaio (apenas ensaios com >=4 materiais)
def detectar_outliers_ensaio(grp, n_min=4, k=3):
    s = grp["rendimiento"]
    if s.notna().sum() < n_min:
        return pd.DataFrame()
    media, dp = s.mean(), s.std()
    if pd.isna(dp) or dp == 0:
        return pd.DataFrame()
    return grp[(s < media - k*dp) | (s > media + k*dp)]

outliers_ensaio = (df[~mask_absurdo]
                   .groupby(COLS_CHAVE, group_keys=False)
                   .apply(detectar_outliers_ensaio))

c1, c2 = st.columns(2)
c1.metric(f"Valores fuera de [{RENDIM_MIN}, {RENDIM_MAX}] qq/ha", f"{len(absurdos):,}",
          delta=None if len(absurdos) == 0 else f"-{len(absurdos)}",
          delta_color="inverse")
c2.metric("Outliers ±3DP dentro del ensayo", f"{len(outliers_ensaio):,}",
          delta=None if len(outliers_ensaio) == 0 else f"-{len(outliers_ensaio)}",
          delta_color="inverse")

if len(absurdos) > 0:
    with st.expander(f"🔴 {len(absurdos)} valor(es) absurdo(s) — revisar digitación",
                     expanded=True):
        st.caption(f"Rendimientos fuera del rango razonable para maíz "
                   f"({RENDIM_MIN}-{RENDIM_MAX} qq/ha). Posible coma/punto invertido.")
        st.dataframe(absurdos.sort_values("rendimiento", ascending=False),
                     use_container_width=True, hide_index=True)

if len(outliers_ensaio) > 0:
    with st.expander(f"⚠️ {len(outliers_ensaio)} outlier(s) ±3DP dentro del ensayo",
                     expanded=False):
        st.caption("Materiales con rendimiento muy distinto del promedio del propio ensayo. "
                   "Pueden ser errores o materiales realmente discrepantes.")
        cols_show = COLS_CHAVE + ["genotipo", "rendimiento"]
        st.dataframe(outliers_ensaio[cols_show].sort_values(COLS_CHAVE),
                     use_container_width=True, hide_index=True)

if len(absurdos) == 0 and len(outliers_ensaio) == 0:
    st.success("✅ Sin outliers críticos de rendimiento.")

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 5 — CALIDAD: OUTLIERS DE HUMEDAD
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Calidad", "Outliers de Humedad",
             "Valores de humedad fuera del rango típico de cosecha (10–35%).")

HUM_MIN, HUM_MAX = 10, 35
mask_h_abs = df["humedad"].notna() & ~df["humedad"].between(HUM_MIN, HUM_MAX)
hum_absurdos = df.loc[mask_h_abs, COLS_CHAVE + ["genotipo", "humedad"]].copy()

c1, c2, c3 = st.columns(3)
c1.metric("Registros con humedad", f"{df['humedad'].notna().sum():,}")
c2.metric("Sin humedad informada", f"{df['humedad'].isna().sum():,}")
c3.metric(f"Fuera de [{HUM_MIN}, {HUM_MAX}] %", f"{len(hum_absurdos):,}",
          delta=None if len(hum_absurdos) == 0 else f"-{len(hum_absurdos)}",
          delta_color="inverse")

if len(hum_absurdos) > 0:
    with st.expander(f"⚠️ {len(hum_absurdos)} valor(es) fuera del rango", expanded=True):
        st.dataframe(hum_absurdos.sort_values("humedad"),
                     use_container_width=True, hide_index=True)
else:
    st.success("✅ Humedades dentro del rango típico de cosecha.")

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 6 — ERRORES DE DIGITACIÓN
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Calidad", "Errores de Digitación",
             "Detección de variantes del mismo valor en columnas categóricas — "
             "espacios, puntuación o capitalización inconsistentes.")

def detectar_variantes(serie: pd.Series) -> pd.DataFrame:
    """
    Agrupa valores que se reducen al mismo 'normalizado' (sin espacios extras,
    sin puntuación al final, en mayúsculas). Si hay >1 grafía por grupo, son variantes.
    """
    s = serie.dropna().astype(str)
    if s.empty:
        return pd.DataFrame()
    df_v = pd.DataFrame({"original": s.unique()})
    df_v["normalizado"] = (df_v["original"]
                            .str.strip()
                            .str.rstrip(".")
                            .str.replace(r"\s+", " ", regex=True)
                            .str.upper())
    grupos = df_v.groupby("normalizado")["original"].agg(list).reset_index()
    grupos["n_variantes"] = grupos["original"].apply(len)
    return grupos[grupos["n_variantes"] > 1].sort_values("n_variantes", ascending=False)

# 6.1 Genotipo
var_geno = detectar_variantes(df["genotipo"])
# 6.2 Localidad
var_loc  = detectar_variantes(df["localidad"])

c1, c2 = st.columns(2)
c1.metric("Cultivares con variantes", f"{len(var_geno):,}",
          delta=None if len(var_geno) == 0 else f"-{len(var_geno)}",
          delta_color="inverse")
c2.metric("Localidades con variantes", f"{len(var_loc):,}",
          delta=None if len(var_loc) == 0 else f"-{len(var_loc)}",
          delta_color="inverse")

if len(var_geno) > 0:
    with st.expander(f"⚠️ {len(var_geno)} cultivar(es) con grafías distintas", expanded=True):
        st.caption("El mismo cultivar aparece escrito de formas distintas. Revisar y unificar en la base.")
        var_geno_show = var_geno.assign(
            variantes=var_geno["original"].apply(lambda lst: " · ".join(lst))
        )[["normalizado", "variantes", "n_variantes"]]
        st.dataframe(var_geno_show, use_container_width=True, hide_index=True)

if len(var_loc) > 0:
    with st.expander(f"⚠️ {len(var_loc)} localidad(es) con grafías distintas", expanded=False):
        var_loc_show = var_loc.assign(
            variantes=var_loc["original"].apply(lambda lst: " · ".join(lst))
        )[["normalizado", "variantes", "n_variantes"]]
        st.dataframe(var_loc_show, use_container_width=True, hide_index=True)

# 6.3 Ensayos con muy pocas filas (posible error de carga)
ensayos_pequenos = df.groupby("Ensayo").size().reset_index(name="n_filas")
ensayos_pequenos = ensayos_pequenos[ensayos_pequenos["n_filas"] <= 2].sort_values("n_filas")

if len(ensayos_pequenos) > 0:
    with st.expander(f"ℹ️ {len(ensayos_pequenos)} ensayo(s) con ≤ 2 filas — verificar",
                     expanded=False):
        st.caption("Ensayos con muy pocas filas pueden indicar error de carga "
                   "(no se cargaron todos los materiales).")
        st.dataframe(ensayos_pequenos, use_container_width=True, hide_index=True)

# 6.4 Region — verificar si quedó algo sin de-para
sem_depara = df[df["region"] == df["region_original_raw"]].copy() \
    if "region_original_raw" in df.columns else pd.DataFrame()
# Considerar "sem de-para" apenas as que não estão na lista de mapeadas e provincia/macroregion são NaN
if "provincia" in df.columns:
    sem_depara = df[df["provincia"].isna()]
    sem_depara_unique = sem_depara["region_original_raw" if "region_original_raw" in df.columns else "region"].unique()
    if len(sem_depara_unique) > 0:
        with st.expander(f"⚠️ {len(sem_depara_unique)} región(es) sin mapeo en el de-para",
                         expanded=False):
            st.caption("Estas regiones aparecen en la base pero no están en config/depara_region.xlsx.")
            st.dataframe(pd.DataFrame({"region_original": sem_depara_unique}),
                         use_container_width=True, hide_index=True)

if len(var_geno) == 0 and len(var_loc) == 0 and len(ensayos_pequenos) == 0:
    st.success("✅ Sin errores de digitación detectados.")

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 6.5 — ERRORES EN COLUMNA ENSAYO
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Calidad", "Errores en columna Ensayo",
             "Verificación específica del formato y consistencia de los códigos de ensayo "
             "(separadores, año interno vs columna 'ano', prefijos).")

import re as _re

# 6.5.1 Detecta o padrão de separador maioritário e flagga os divergentes
def _separador_ano(texto: str) -> str | None:
    """Retorna '/' ou '-' conforme o separador entre os 2 dígitos de ano dentro do Ensayo."""
    if not isinstance(texto, str):
        return None
    m = _re.search(r"\d{2}([/-])\d{2}", texto)
    return m.group(1) if m else None

if "Ensayo" in df.columns:
    df_ens = df.copy()
    df_ens["_sep"] = df_ens["Ensayo"].apply(_separador_ano)

    # Separador majoritário
    contagem_sep = df_ens["_sep"].dropna().value_counts()
    sep_padrao = contagem_sep.idxmax() if len(contagem_sep) > 0 else "/"

    # Linhas com separador divergente
    mask_sep_div = df_ens["_sep"].notna() & (df_ens["_sep"] != sep_padrao)
    ensayo_sep_div = df_ens.loc[mask_sep_div, ["Ensayo", "ano", "localidad", "_sep"]].drop_duplicates("Ensayo")
    ensayo_sep_div = ensayo_sep_div.rename(columns={"_sep": "separador_usado"})
    ensayo_sep_div["separador_esperado"] = sep_padrao

    # 6.5.2 Ano dentro do Ensayo divergente da coluna 'ano'
    def _ano_interno(texto: str) -> str | None:
        if not isinstance(texto, str):
            return None
        m = _re.search(r"(\d{2}[/-]\d{2})", texto)
        if not m:
            return None
        # Normaliza separador para '-' (formato da coluna 'ano')
        return m.group(1).replace("/", "-")

    df_ens["_ano_interno"] = df_ens["Ensayo"].apply(_ano_interno)
    mask_ano_div = (df_ens["_ano_interno"].notna()
                    & df_ens["ano"].notna()
                    & (df_ens["_ano_interno"] != df_ens["ano"]))
    ensayo_ano_susp = (df_ens.loc[mask_ano_div, ["Ensayo", "ano", "_ano_interno"]]
                       .drop_duplicates("Ensayo")
                       .rename(columns={"_ano_interno": "ano_dentro_del_nombre"}))

    # 6.5.3 Prefijos
    df_ens["_prefijo"] = df_ens["Ensayo"].str.extract(r"^([A-Za-z]+)", expand=False)
    # Variantes de capitalização (REDES vs Red)
    var_pref = detectar_variantes(df_ens["_prefijo"])

    # Tabela resumo de prefijos (para o time ARG completar)
    prefijos_resumo = (df_ens.groupby("_prefijo", dropna=True)
                       .agg(n_ensayos=("Ensayo", "nunique"),
                            n_filas=("Ensayo", "count"),
                            campañas=("ano", lambda s: ", ".join(sorted(s.dropna().unique()))))
                       .reset_index()
                       .rename(columns={"_prefijo": "prefijo"})
                       .sort_values("n_filas", ascending=False))
    prefijos_resumo["significado"] = ""  # vazio para o time ARG preencher

    # ── Métricas ────────────────────────────────────────────────────────────
    c1, c2, c3 = st.columns(3)
    c1.metric("Ensayos con separador divergente", f"{len(ensayo_sep_div):,}",
              delta=None if len(ensayo_sep_div) == 0 else f"-{len(ensayo_sep_div)}",
              delta_color="inverse")
    c2.metric("Ensayos con año interno divergente", f"{len(ensayo_ano_susp):,}",
              delta=None if len(ensayo_ano_susp) == 0 else f"-{len(ensayo_ano_susp)}",
              delta_color="inverse")
    c3.metric("Prefijos distintos detectados", f"{len(prefijos_resumo):,}")

    # ── Detalhes ────────────────────────────────────────────────────────────
    if len(ensayo_sep_div) > 0:
        with st.expander(f"⚠️ {len(ensayo_sep_div)} ensayo(s) con separador distinto del estándar "
                         f"('{sep_padrao}')", expanded=True):
            st.caption(f"La mayoría de los ensayos usa '{sep_padrao}' como separador del año "
                       f"(ej.: 'AG-24{sep_padrao}25-211'). Estos no siguen el patrón.")
            st.dataframe(ensayo_sep_div, use_container_width=True, hide_index=True)

    if len(ensayo_ano_susp) > 0:
        with st.expander(f"🔴 {len(ensayo_ano_susp)} ensayo(s) con año dentro del nombre "
                         f"distinto de la columna 'ano'", expanded=True):
            st.caption("El año codificado dentro del nombre del ensayo no coincide con la campaña "
                       "registrada en la columna 'ano'. Probable error de digitación.")
            st.dataframe(ensayo_ano_susp, use_container_width=True, hide_index=True)

    if len(var_pref) > 0:
        with st.expander(f"⚠️ {len(var_pref)} prefijo(s) con capitalización distinta",
                         expanded=False):
            st.caption("Mismo prefijo escrito de formas distintas (ej.: 'REDES' vs 'Red'). "
                       "Verificar si son lo mismo o cosas distintas.")
            var_pref_show = var_pref.assign(
                variantes=var_pref["original"].apply(lambda lst: " · ".join(lst))
            )[["normalizado", "variantes", "n_variantes"]]
            st.dataframe(var_pref_show, use_container_width=True, hide_index=True)

    with st.expander(f"📋 Resumen de prefijos detectados ({len(prefijos_resumo)})", expanded=False):
        st.caption("Tabla resumen de los prefijos encontrados. La columna 'significado' está vacía "
                   "a propósito — el equipo ARG la completará en la planilla exportada.")
        st.dataframe(prefijos_resumo, use_container_width=True, hide_index=True)

    if len(ensayo_sep_div) == 0 and len(ensayo_ano_susp) == 0 and len(var_pref) == 0:
        st.success("✅ Sin errores en la columna Ensayo.")

else:
    ensayo_sep_div   = pd.DataFrame()
    ensayo_ano_susp  = pd.DataFrame()
    var_pref         = pd.DataFrame()
    prefijos_resumo  = pd.DataFrame()

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 7 — COBERTURA DE CAMPOS
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Cobertura", "Completitud por Campaña",
             "Porcentaje de registros con cada campo informado. Útil para saber "
             "qué análisis están disponibles en cada campaña.")

CAMPOS = ["rendimiento", "humedad", "indice_ambiental", "densidad",
          "latitud", "longitud", "fecha_de_siembra", "potencial"]
CAMPOS = [c for c in CAMPOS if c in df_full.columns]

cobertura = []
for camp in campanhas_disp:
    sub = df_full[df_full["ano"] == camp]
    n = len(sub)
    linha = {"Campaña": camp, "Registros": n}
    for c in CAMPOS:
        pct = round(sub[c].notna().sum() / max(n, 1) * 100, 1)
        linha[c] = f"{pct}%"
    cobertura.append(linha)

# Linha total
linha_tot = {"Campaña": "Total", "Registros": len(df_full)}
for c in CAMPOS:
    pct = round(df_full[c].notna().sum() / max(len(df_full), 1) * 100, 1)
    linha_tot[c] = f"{pct}%"
cobertura.append(linha_tot)

st.dataframe(pd.DataFrame(cobertura), use_container_width=True, hide_index=True)

st.caption(
    "💡 Campos con baja cobertura (<50%) limitan los análisis disponibles. "
    "Por ejemplo, sin densidad, no es posible analizar el efecto de la población de plantas."
)

# ════════════════════════════════════════════════════════════════════════════════
# SEÇÃO 8 — EXPORTACIÓN
# ════════════════════════════════════════════════════════════════════════════════
st.divider()
secao_titulo("Exportación", "Descargar Diagnóstico en Excel",
             "Genera un archivo .xlsx con todas las inconsistencias detectadas, "
             "una pestaña por tipo de problema. Respeta el filtro de campaña seleccionado.")


def _gerar_excel_diagnostico() -> bytes:
    """Gera o Excel de diagnóstico em memória e retorna os bytes."""

    # ── Sumário executivo ───────────────────────────────────────────────────
    resumo_diag = [
        {"Verificación": "Ensayos con varios valores de índice ambiental",
         "Casos": len(ensaios_inconsistentes), "Pestaña": "IA_Inconsistente"},
        {"Verificación": "Ensayos con divergencia IA > 5%",
         "Casos": len(divergentes), "Pestaña": "IA_Divergente"},
        {"Verificación": f"Rendimiento fuera de [{RENDIM_MIN}, {RENDIM_MAX}] qq/ha",
         "Casos": len(absurdos), "Pestaña": "Rendim_Absurdos"},
        {"Verificación": "Outliers de rendimiento ±3DP en el ensayo",
         "Casos": len(outliers_ensaio), "Pestaña": "Rendim_Outliers"},
        {"Verificación": f"Humedad fuera de [{HUM_MIN}, {HUM_MAX}] %",
         "Casos": len(hum_absurdos), "Pestaña": "Humedad_Outliers"},
        {"Verificación": "Cultivares con grafías distintas",
         "Casos": len(var_geno), "Pestaña": "Variantes_Cultivar"},
        {"Verificación": "Localidades con grafías distintas",
         "Casos": len(var_loc), "Pestaña": "Variantes_Localidad"},
        {"Verificación": "Ensayos con ≤ 2 filas",
         "Casos": len(ensayos_pequenos), "Pestaña": "Ensayos_Pequenos"},
        {"Verificación": "Ensayos con separador distinto del estándar",
         "Casos": len(ensayo_sep_div), "Pestaña": "Ensayo_Separadores"},
        {"Verificación": "Ensayos con año interno distinto de la columna 'ano'",
         "Casos": len(ensayo_ano_susp), "Pestaña": "Ensayo_Ano_Suspeito"},
        {"Verificación": "Prefijos detectados (resumen para completar significado)",
         "Casos": len(prefijos_resumo), "Pestaña": "Ensayo_Prefijos"},
    ]
    df_resumo = pd.DataFrame(resumo_diag)

    # ── Mapa de abas ────────────────────────────────────────────────────────
    abas = {"Resumen": df_resumo}

    if len(ensaios_inconsistentes) > 0:
        det_ia = (df.merge(ensaios_inconsistentes[COLS_CHAVE], on=COLS_CHAVE)
                    [COLS_CHAVE + ["genotipo", "rendimiento", "indice_ambiental"]]
                    .sort_values(COLS_CHAVE))
        abas["IA_Inconsistente"] = det_ia

    if len(divergentes) > 0:
        abas["IA_Divergente"] = divergentes.assign(
            ia_declarado    = divergentes["ia_declarado"].round(2),
            ia_calculado    = divergentes["ia_calculado"].round(2),
            divergencia_pct = divergentes["divergencia_pct"].round(1),
        )

    if len(absurdos) > 0:
        abas["Rendim_Absurdos"] = absurdos.sort_values("rendimiento", ascending=False)

    if len(outliers_ensaio) > 0:
        abas["Rendim_Outliers"] = (outliers_ensaio[COLS_CHAVE + ["genotipo", "rendimiento"]]
                                    .sort_values(COLS_CHAVE))

    if len(hum_absurdos) > 0:
        abas["Humedad_Outliers"] = hum_absurdos.sort_values("humedad")

    if len(var_geno) > 0:
        abas["Variantes_Cultivar"] = var_geno.assign(
            variantes=var_geno["original"].apply(lambda lst: " · ".join(lst))
        )[["normalizado", "variantes", "n_variantes"]]

    if len(var_loc) > 0:
        abas["Variantes_Localidad"] = var_loc.assign(
            variantes=var_loc["original"].apply(lambda lst: " · ".join(lst))
        )[["normalizado", "variantes", "n_variantes"]]

    if len(ensayos_pequenos) > 0:
        abas["Ensayos_Pequenos"] = ensayos_pequenos

    if len(ensayo_sep_div) > 0:
        abas["Ensayo_Separadores"] = ensayo_sep_div

    if len(ensayo_ano_susp) > 0:
        abas["Ensayo_Ano_Suspeito"] = ensayo_ano_susp

    if len(prefijos_resumo) > 0:
        # Esta aba SIEMPRE va, aunque no haya "problemas" — el equipo ARG la usa
        # para completar la columna 'significado' de cada prefijo.
        abas["Ensayo_Prefijos"] = prefijos_resumo

    # ── Cobertura também vai (sempre útil) ──────────────────────────────────
    abas["Cobertura"] = pd.DataFrame(cobertura)

    # ── Gera Excel em memória ───────────────────────────────────────────────
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        for nome_aba, df_aba in abas.items():
            df_aba.to_excel(writer, sheet_name=nome_aba[:31], index=False)
            # Auto-ajuste de largura de colunas
            ws = writer.sheets[nome_aba[:31]]
            for col_idx, col in enumerate(df_aba.columns, start=1):
                max_len = max(
                    df_aba[col].astype(str).map(len).max() if len(df_aba) > 0 else 0,
                    len(str(col)),
                )
                ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = min(max_len + 3, 50)

    buffer.seek(0)
    return buffer.getvalue()


# ── Nome do arquivo ──────────────────────────────────────────────────────────
hoje = date.today().strftime("%Y-%m-%d")
sufixo = "todas" if camp_sel == "Todas las campañas" else camp_sel.replace("/", "-")
nome_arquivo = f"diagnostico_ARG_{sufixo}_{hoje}.xlsx"

# ── Resumo do que vai ser exportado ─────────────────────────────────────────
total_problemas = (len(ensaios_inconsistentes) + len(divergentes)
                   + len(absurdos) + len(outliers_ensaio) + len(hum_absurdos)
                   + len(var_geno) + len(var_loc) + len(ensayos_pequenos)
                   + len(ensayo_sep_div) + len(ensayo_ano_susp))

col_exp1, col_exp2 = st.columns([2, 1])
with col_exp1:
    if total_problemas == 0:
        st.success("✅ No se detectaron problemas. El Excel contendrá solo el resumen y la cobertura.")
    else:
        st.info(f"📋 Total de inconsistencias detectadas: **{total_problemas}** "
                f"({'todas las campañas' if camp_sel == 'Todas las campañas' else f'campaña {camp_sel}'})",
                icon="📊")

with col_exp2:
    st.download_button(
        label="📥 Descargar Excel",
        data=_gerar_excel_diagnostico(),
        file_name=nome_arquivo,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
    )
