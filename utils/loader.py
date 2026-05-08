"""
utils/loader.py
Função de carregamento da base ARG — compartilhada entre todas as páginas.

A base ARG é um único Excel (data/Base_APP_ARG.xlsx) contendo as 3 campanhas
(23-24, 24-25, 25-26) em uma única tabela. A coluna 'ano' identifica a campanha.

O carregamento aplica:
  1) Padronização da coluna 'region' via config/depara_region.xlsx
     (também adiciona 'provincia' e 'macroregion')
  2) Limpeza de inconsistências leves (case da coluna 'fecha_de_siembra',
     conversão de 'humedad' para numérico)
  3) Conversão segura de tipos (latitud, longitud, rendimiento, densidad)

Defesas opcionais (aplicar_defesas=True, padrão):
  4) Normalização de 'genotipo' (strip + remover ponto final + colapsar espaços + UPPER)
  5) Padronização em CAIXA ALTA das colunas 'localidad' e 'Ensayo'
     (elimina duplicatas por capitalização inconsistente)
  6) Recálculo de 'indice_ambiental' como média de 'rendimiento'
     por (Ensayo, localidad, ano). O valor original é preservado em
     'indice_ambiental_declarado'.

A página de Diagnóstico chama com aplicar_defesas=False para ler a base
"crua" e poder reportar os problemas reais para o time ARG. As demais
páginas chamam com aplicar_defesas=True (default) para trabalhar com
dados já tratados.
"""

from pathlib import Path

import pandas as pd
import streamlit as st

BASE_DIR   = Path(__file__).parent.parent
DATA_DIR   = BASE_DIR / "data"
CONFIG_DIR = BASE_DIR / "config"

ARQ_BASE          = DATA_DIR   / "Base_APP_ARG.xlsx"
ARQ_DEPARA_REGION = CONFIG_DIR / "depara_region.xlsx"


# ── Funções auxiliares ───────────────────────────────────────────────────────
def _carregar_depara_region() -> pd.DataFrame:
    """
    Lê o de-para de regiões do config/.
    A primeira linha do arquivo é tratada como aviso opcional — se a primeira
    linha não tiver as colunas esperadas, pula para a segunda como cabeçalho.
    Retorna DataFrame vazio se o arquivo não existir (degrada com aviso).
    """
    if not ARQ_DEPARA_REGION.exists():
        return pd.DataFrame(columns=["region_original", "region_padrao", "provincia", "macroregion"])

    cols_esperadas = ["region_original", "region_padrao", "provincia", "macroregion"]

    # Tenta primeiro com header na linha 0
    df = pd.read_excel(ARQ_DEPARA_REGION, sheet_name="depara_region")

    # Se as colunas esperadas não estiverem presentes, tenta header na linha 1
    # (caso o arquivo tenha um aviso/instrução na primeira linha)
    if not any(c in df.columns for c in cols_esperadas):
        df = pd.read_excel(ARQ_DEPARA_REGION, sheet_name="depara_region", header=1)

    # Garante colunas esperadas mesmo se o arquivo for editado
    for c in cols_esperadas:
        if c not in df.columns:
            df[c] = pd.NA
    return df[cols_esperadas]


def _padronizar_region(df: pd.DataFrame, depara: pd.DataFrame) -> pd.DataFrame:
    """
    Aplica o de-para de regiões:
      - Substitui 'region' pelo valor padronizado
      - Adiciona 'provincia' e 'macroregion'
      - Mantém o valor original em 'region_original_raw' para auditoria.
    """
    if depara.empty:
        df["region_original_raw"] = df["region"]
        df["provincia"]   = pd.NA
        df["macroregion"] = pd.NA
        return df

    df["region_original_raw"] = df["region"]
    df = df.merge(
        depara,
        how="left",
        left_on="region",
        right_on="region_original",
    )
    df["region"] = df["region_padrao"].fillna(df["region_original_raw"])
    df = df.drop(columns=["region_original", "region_padrao"])
    return df


def _normalizar_tipos(df: pd.DataFrame) -> pd.DataFrame:
    """
    Conversões pontuais de tipo identificadas na inspeção da base:
      - humedad veio como object (tem strings tipo '15.10000000001')
      - latitud / longitud também como object
      - rendimiento e densidad já vêm como float, mas garantimos
    """
    for col in ["latitud", "longitud", "rendimiento", "densidad", "humedad", "indice_ambiental"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def _normalizar_categoricas(df: pd.DataFrame) -> pd.DataFrame:
    """
    Limpeza leve aplicada SEMPRE (independente de aplicar_defesas):
      - fecha_de_siembra: 'TARDIO' -> 'Tardio'
      - genotipo / localidad / Ensayo: trim de espaços extras
      - ano: normaliza '23/24' -> '23-24' (após reorganização da base ARG
        em 05/2026, o time passou a usar barra; mantemos o formato com hífen
        que é consistente com o painel BR)
    """
    if "fecha_de_siembra" in df.columns:
        df["fecha_de_siembra"] = df["fecha_de_siembra"].astype("string").str.strip().str.title()

    for col in ["genotipo", "localidad", "Ensayo"]:
        if col in df.columns:
            df[col] = df[col].astype("string").str.strip()

    # Normaliza separador do ano: aceita '23/24' ou '23-24', sempre devolve '23-24'
    if "ano" in df.columns:
        df["ano"] = df["ano"].astype("string").str.strip().str.replace("/", "-", regex=False)

    return df


# ── DEFESAS OPCIONAIS ────────────────────────────────────────────────────────
def _normalizar_genotipo(df: pd.DataFrame) -> pd.DataFrame:
    """
    Normalização agressiva de 'genotipo':
      - Remove espaços ao redor
      - Remove ponto final ('ST 9939 VIP3.' -> 'ST 9939 VIP3')
      - Colapsa múltiplos espaços (' NK  842  VIP3 ' -> 'NK 842 VIP3')
      - Converte para CAIXA ALTA ('NK 835 Vip3' -> 'NK 835 VIP3')

    Preserva o valor original em 'genotipo_original_raw' para auditoria.
    """
    if "genotipo" not in df.columns:
        return df

    df["genotipo_original_raw"] = df["genotipo"]
    s = df["genotipo"].astype("string")
    s = s.str.strip()
    s = s.str.rstrip(".")
    s = s.str.replace(r"\s+", " ", regex=True)
    s = s.str.upper()
    df["genotipo"] = s
    return df


def _padronizar_caixa_alta(df: pd.DataFrame) -> pd.DataFrame:
    """
    Converte para CAIXA ALTA as colunas categóricas que alimentam filtros
    e agrupamentos, eliminando duplicatas por capitalização inconsistente
    ('Chivilcoy' vs 'chivilcoy', 'Red' vs 'REDES').

    Colunas afetadas: localidad, Ensayo.

    NÃO altera: region, provincia, macroregion (já padronizadas via de-para
    em Title Case com acentos), fecha_de_siembra (já em Title Case),
    Pais, potencial (códigos).
    """
    for col in ["localidad", "Ensayo"]:
        if col in df.columns:
            df[col] = df[col].astype("string").str.upper()
    return df


def _recalcular_indice_ambiental(df: pd.DataFrame) -> pd.DataFrame:
    """
    Recalcula 'indice_ambiental' como a média de 'rendimiento' dentro de
    (Ensayo, localidad, ano). Preserva o valor original em
    'indice_ambiental_declarado' para comparação posterior.
    """
    if not all(c in df.columns for c in ["Ensayo", "localidad", "ano", "rendimiento"]):
        return df

    df["indice_ambiental_declarado"] = df.get("indice_ambiental")

    media = (df.groupby(["Ensayo", "localidad", "ano"])["rendimiento"]
               .transform("mean"))
    df["indice_ambiental"] = media.round(2)
    return df


# ── API pública ──────────────────────────────────────────────────────────────
@st.cache_data(show_spinner=False)
def carregar_base(aplicar_defesas: bool = True) -> dict:
    """
    Carrega e prepara a base ARG completa (todas as campanhas).

    Args:
        aplicar_defesas: se True (padrão), aplica normalização de genotipo
            e recálculo do índice ambiental. Use False na página de
            Diagnóstico para ler a base "crua" e detectar inconsistências.

    Retorna:
        {
            "ok": bool,
            "df": pd.DataFrame | None,
            "depara_region_aplicado": bool,
            "defesas_aplicadas": bool,
            "n_linhas": int,
            "campanhas": list[str],
            "erro": str | None,
        }
    """
    if not ARQ_BASE.exists():
        return {
            "ok": False, "df": None,
            "depara_region_aplicado": False, "defesas_aplicadas": False,
            "n_linhas": 0, "campanhas": [],
            "erro": f"Arquivo não encontrado: {ARQ_BASE}",
        }

    try:
        df = pd.read_excel(ARQ_BASE, sheet_name=0)
    except Exception as e:
        return {
            "ok": False, "df": None,
            "depara_region_aplicado": False, "defesas_aplicadas": False,
            "n_linhas": 0, "campanhas": [],
            "erro": f"Erro ao ler {ARQ_BASE.name}: {e}",
        }

    # 1) Padroniza regiões (sempre)
    depara = _carregar_depara_region()
    df = _padronizar_region(df, depara)

    # 2) Tipos (sempre)
    df = _normalizar_tipos(df)

    # 3) Categóricas — limpeza leve (sempre)
    df = _normalizar_categoricas(df)

    # 4-5) Defesas opcionais
    if aplicar_defesas:
        df = _normalizar_genotipo(df)
        df = _padronizar_caixa_alta(df)
        df = _recalcular_indice_ambiental(df)

    return {
        "ok": True,
        "df": df,
        "depara_region_aplicado": not depara.empty,
        "defesas_aplicadas": aplicar_defesas,
        "n_linhas": len(df),
        "campanhas": sorted(df["ano"].dropna().unique().tolist()) if "ano" in df.columns else [],
        "erro": None,
    }
