"""
diagnostico_outliers.py
=======================
Genera un diagnóstico exhaustivo de retornos mensuales con |r| > 1.0
detectados en el pipeline `quant_pipeline.py`.

NO modifica los datos. Solo produce trazabilidad y clasificación
metodológica para revisión humana antes de aplicar cualquier filtro.

Output:
  output/debug/_outliers_diagnostico.xlsx con 9 hojas:
    1. Outliers_Completos
    2. Resumen_por_Ticker
    3. Resumen_por_Mes
    4. Categoria_A_Datos_Invalidos
    5. Categoria_B_Eventos_Mal_Ajustados
    6. Categoria_C_Movimientos_Reales
    7. Categoria_D_Dudosos
    8. Septiembre_2012_Diagnostico
    9. Decisiones_Metodologicas

Uso:
  python scripts/diagnostico_outliers.py
"""

from __future__ import annotations

from pathlib import Path
import json
import pandas as pd
import numpy as np


# ----------------------------------------------------------------------------
# Configuración
# ----------------------------------------------------------------------------

ROOT = Path(__file__).resolve().parents[1]
THRESHOLD = 1.0  # |r| > 1.0 (100% mensual)


# Tabla de eventos corporativos verificables (curada manualmente).
# Formato: ticker -> (descripcion, fecha_evento_iso_o_None, tipo)
# tipos: M&A | LBO | merger | bankruptcy | spin-off | reverse_split |
#        reorg | meme | recovery | corporate_news | IPO_recent |
#        sector_rally | unclear
EVENTOS_CORPORATIVOS = {
    "CBE":  ("Cooper Industries adquirida por Eaton Corp",                "2012-11-30", "M&A"),
    "TIE":  ("Titanium Metals adquirida por Precision Castparts",         "2012-12-19", "M&A"),
    "MEE":  ("Massey Energy adquirida por Alpha Natural Resources",       "2011-06-01", "M&A"),
    "CPWR": ("Compuware privatizada por Thoma Bravo",                     "2014-12-15", "LBO"),
    "BMC":  ("BMC Software privatizada por Bain+Golden Gate",             "2013-09-10", "LBO"),
    "PBG":  ("Pepsi Bottling Group adquirida por PepsiCo",                "2010-02-26", "M&A"),
    "EP":   ("El Paso Corp adquirida por Kinder Morgan",                  "2012-05-25", "M&A"),
    "MI":   ("Marshall & Ilsley adquirida por BMO Harris",                "2011-07-05", "M&A"),
    "GR":   ("Goodrich Corp adquirida por United Technologies",           "2012-07-26", "M&A"),
    "TEG":  ("Integrys Energy adquirida por Wisconsin Energy (→WEC)",     "2015-06-29", "M&A"),
    "STI":  ("SunTrust Banks merge con BB&T → Truist",                    "2019-12-06", "merger"),
    "COL":  ("Rockwell Collins adquirida por United Technologies",        "2018-11-26", "M&A"),
    "KG":   ("King Pharmaceuticals adquirida por Pfizer",                 "2011-02-28", "M&A"),
    "TE":   ("TECO Energy adquirida por Emera",                           "2016-07-01", "M&A"),
    "HAR":  ("Harman International adquirida por Samsung Electronics",    "2017-03-10", "M&A"),
    "PTV":  ("Pactiv Corp delisted",                                      "2010-11-16", "M&A"),
    "BBBY": ("Bed Bath & Beyond entró en Chapter 11",                     "2023-04-23", "bankruptcy"),
    "LUMN": ("Lumen Technologies — reorganización deuda",                 None,         "reorg"),
    "SNDK": ("SanDisk — spin-off de Western Digital",                     "2025-02-21", "spin-off"),
    "OGN":  ("Organon — spin-off de Merck",                               "2021-06-03", "spin-off"),
    "NBR":  ("Nabors Industries — reverse split",                         None,         "reverse_split"),
    "APA":  ("APA Corp — reorganización Apache",                          "2021-03-01", "reorg"),
    "INTC": ("Intel — anomalía abr-2026 sin causa documentada",           None,         "unclear"),
    # Movimientos reales:
    "GME":  ("GameStop short squeeze (ene-2021, may-2024)",               None,         "meme"),
    "CVNA": ("Carvana — rebote meme tras casi-quiebra (2023)",            None,         "recovery"),
    "MRNA": ("Moderna — anuncio eficacia vacuna COVID-19",                "2020-11-16", "corporate_news"),
    "PLTR": ("Palantir — primer mes post-IPO direct listing",             "2020-09-30", "IPO_recent"),
    "SMCI": ("Super Micro Computer — boom IA con Nvidia",                 None,         "sector_rally"),
    "NKTR": ("Nektar Therapeutics — resultados trial clínico",            None,         "corporate_news"),
    "ENPH": ("Enphase Energy — boom solar 2020",                          None,         "sector_rally"),
    "RIG":  ("Transocean — rebote petróleo post-COVID",                   "2020-11",    "sector_rally"),
    "RRC":  ("Range Resources — rebote gas/petróleo COVID",               "2020-04",    "sector_rally"),
    "EQT":  ("EQT Corp — rebote gas natural COVID",                       "2020-04",    "sector_rally"),
    "COTY": ("Coty — rebote consumo discrecional COVID",                  "2020-11",    "sector_rally"),
}


# ----------------------------------------------------------------------------
# Carga de inputs
# ----------------------------------------------------------------------------

def cargar_universo() -> pd.DataFrame:
    """Lee CSV de universo. Devuelve DataFrame con columna `year`."""
    path = ROOT / "data/metadata/sp500_jan1_2010_2026_combined.csv"
    df = pd.read_csv(path)
    df["date"] = pd.to_datetime(df["date"])
    df["year"] = df["date"].dt.year
    return df


def universo_por_anio(univ: pd.DataFrame) -> dict:
    """{ year: set(tickers) }"""
    out = {}
    for year, sub in univ.groupby("year"):
        out[int(year)] = set(sub["symbol"].tolist())
    return out


def cargar_retornos_mensuales() -> pd.DataFrame:
    """Lee retornos mensuales del Excel intermedio de Fase 1."""
    path = ROOT / "output/debug/fase1_retornos_mensuales.xlsx"
    df = pd.read_excel(path, sheet_name="Retornos_Mensuales", index_col=0)
    df.index = pd.to_datetime(df.index)
    return df


def cargar_precios_mensuales() -> pd.DataFrame:
    """Lee precios mensuales del Excel intermedio de Fase 1."""
    path = ROOT / "output/debug/fase1_retornos_mensuales.xlsx"
    df = pd.read_excel(path, sheet_name="Precios_Mensuales", index_col=0)
    df.index = pd.to_datetime(df.index)
    return df


def cargar_parquet(ticker: str):
    """Devuelve (precio_diario_close: Series, volumen_diario: Series) o (None, None)."""
    path = ROOT / "data/raw" / f"{ticker}.parquet"
    if not path.exists():
        return None, None
    df = pd.read_parquet(path)
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"])
        df = df.set_index("Date").sort_index()
    if "Close" not in df.columns:
        return None, None
    s = df["Close"].dropna()
    v = df["Volume"] if "Volume" in df.columns else pd.Series(dtype=float)
    return s, v


# ----------------------------------------------------------------------------
# Detección de outliers
# ----------------------------------------------------------------------------

def detectar_outliers(retornos: pd.DataFrame, threshold: float) -> pd.DataFrame:
    """Lista de (ticker, fecha, retorno) con |r| > threshold."""
    rows = []
    excluir = {"rf_mensual", "^GSPC"}
    for col in retornos.columns:
        if col in excluir:
            continue
        s = retornos[col]
        bad = s[s.abs() > threshold]
        for fecha, r in bad.items():
            rows.append({
                "ticker": col,
                "fecha": fecha,
                "retorno_mensual": float(r),
            })
    return pd.DataFrame(rows).sort_values(["ticker", "fecha"]).reset_index(drop=True)


# ----------------------------------------------------------------------------
# Enriquecimiento de cada outlier con metadatos
# ----------------------------------------------------------------------------

def enriquecer_outlier(row: dict,
                       precios_mensuales: pd.DataFrame,
                       universo_csv: pd.DataFrame,
                       universo_anios: dict) -> dict:
    """Añade metadatos a cada outlier:
       precio_anterior, precio_actual, precio_posterior,
       volumen_mes, sector, listado_en_fecha, evento_corporativo,
       p_min_serie, p_max_serie, ratio_pmax_pmin, n_saltos_diarios,
       data_inicio, data_fin.
    """
    ticker = row["ticker"]
    fecha = row["fecha"]

    # Precios mensuales antes/después
    if ticker in precios_mensuales.columns:
        s_m = precios_mensuales[ticker].dropna().sort_index()
        idx = s_m.index.searchsorted(fecha)
        # `fecha` es el cierre de mes — buscar exactamente
        if fecha in s_m.index:
            p_actual = float(s_m.loc[fecha])
            pos = list(s_m.index).index(fecha)
            p_anterior = float(s_m.iloc[pos - 1]) if pos > 0 else np.nan
            p_posterior = float(s_m.iloc[pos + 1]) if pos + 1 < len(s_m) else np.nan
        else:
            p_actual = p_anterior = p_posterior = np.nan
    else:
        p_actual = p_anterior = p_posterior = np.nan

    # Datos del parquet diario
    s_d, v_d = cargar_parquet(ticker)
    saltos_locales = 0  # saltos en ventana ±30 días del outlier
    if s_d is not None and len(s_d):
        p_min_serie = float(s_d.min())
        p_max_serie = float(s_d.max())
        ratio = p_max_serie / p_min_serie if p_min_serie > 0 else np.inf
        # Volumen mes (suma del mes)
        if v_d is not None and len(v_d):
            v_mes = v_d.loc[(v_d.index.year == fecha.year) &
                            (v_d.index.month == fecha.month)]
            volumen_mes = float(v_mes.sum()) if len(v_mes) else np.nan
        else:
            volumen_mes = np.nan
        data_inicio = s_d.index.min().date().isoformat()
        data_fin = s_d.index.max().date().isoformat()
        # Saltos diarios — globales y locales
        dr = s_d / s_d.shift(1)
        n_saltos = int(((dr > 5) | (dr < 0.2)).sum())
        # Saltos locales (±30 días alrededor del outlier)
        ventana = dr.loc[fecha - pd.Timedelta(days=30):
                         fecha + pd.Timedelta(days=30)]
        saltos_locales = int(((ventana > 5) | (ventana < 0.2)).sum())
        # listado_segun_serie_diaria: la fecha del outlier debe caer
        # dentro del rango de la serie y NO debe haber saltos absurdos
        # cerca del outlier
        in_range = (s_d.index.min() <= fecha <= s_d.index.max())
        listado_serie = bool(in_range and saltos_locales == 0)
    else:
        p_min_serie = p_max_serie = ratio = volumen_mes = np.nan
        data_inicio = data_fin = None
        n_saltos = 0
        listado_serie = False

    # Listado según CSV (universo del año o año siguiente, porque CSV
    # son snapshots anuales y una empresa que entra al SPX a mitad de
    # año X aparece en el snapshot de enero X+1)
    year = fecha.year
    listado_csv = (ticker in universo_anios.get(year, set()) or
                   ticker in universo_anios.get(year + 1, set()))

    # listado_en_fecha definitivo: True si CUALQUIERA de las dos
    # verificaciones lo confirma. La serie diaria es más precisa pero
    # el CSV captura entradas al índice (CVNA en SPX desde 2021 aunque
    # cotice desde 2017).
    listado = listado_csv or listado_serie

    # Sector / nombre del CSV (assetClass como proxy)
    info_csv = universo_csv[universo_csv["symbol"] == ticker]
    if len(info_csv):
        nombre = str(info_csv.iloc[0]["name"])
        sector = str(info_csv.iloc[0]["assetClass"])  # solo Equity en este universo
    else:
        nombre = "(no en CSV)"
        sector = "(desconocido)"

    # Evento corporativo
    ev = EVENTOS_CORPORATIVOS.get(ticker)
    if ev:
        evento_desc, evento_fecha, evento_tipo = ev
    else:
        evento_desc, evento_fecha, evento_tipo = "(sin evento documentado)", None, None

    row.update({
        "nombre": nombre,
        "sector": sector,
        "precio_anterior_mensual": p_anterior,
        "precio_actual_mensual": p_actual,
        "precio_posterior_mensual": p_posterior,
        "volumen_mes_diario_sum": volumen_mes,
        "p_min_serie": p_min_serie,
        "p_max_serie": p_max_serie,
        "ratio_pmax_pmin": ratio,
        "n_saltos_diarios_global": n_saltos,
        "n_saltos_diarios_local_30d": saltos_locales,
        "data_inicio_serie": data_inicio,
        "data_fin_serie": data_fin,
        "fuente_dato": "yfinance/parquet",
        "listado_csv_anual": listado_csv,
        "listado_segun_serie_diaria": listado_serie,
        "listado_en_fecha": listado,
        "evento_corporativo": evento_desc,
        "evento_fecha": evento_fecha,
        "evento_tipo": evento_tipo,
    })
    return row


# ----------------------------------------------------------------------------
# Clasificación metodológica
# ----------------------------------------------------------------------------

def clasificar(row: dict) -> tuple[str, str, str]:
    """Devuelve (categoria, decision, justificacion).

    Reglas (orden importa):
      1. Cat C primero: si hay evento real documentado + listado +
         continuidad local (saltos<2 alrededor del outlier).
      2. Cat A: ratio global > 100 AND saltos globales > 5 (delisting+reuso).
      3. Cat A: NO listado + evento M&A/LBO/merger/bankruptcy.
      4. Cat A: ratio global > 1000.
      5. Cat B: spin-off / reverse_split / reorg explícito.
      6. Cat B: ratio 10–1000 con saltos globales < 3 (split mal ajustado).
      7. Cat D: resto.
    """
    ratio = row.get("ratio_pmax_pmin", np.nan)
    n_saltos = row.get("n_saltos_diarios_global", 0)
    n_saltos_local = row.get("n_saltos_diarios_local_30d", 0)
    listado = row.get("listado_en_fecha", False)
    ev_tipo = row.get("evento_tipo")
    ev_desc = row.get("evento_corporativo", "")
    ev_fecha = row.get("evento_fecha")
    fecha = row["fecha"]

    # ---- Categoría C: movimiento real verificable (PRIORIDAD) ----
    # Se evalúa primero para no perder casos como GME 2021 (que tiene
    # ratio global alto por incluir el squeeze + post-squeeze, pero la
    # ventana local del outlier es limpia).
    real_types = ("meme", "recovery", "corporate_news",
                  "IPO_recent", "sector_rally")
    if ev_tipo in real_types and listado and n_saltos_local == 0:
        return (
            "C_movimiento_real",
            "mantener_en_modelo_base",
            f"Movimiento real verificable: {ev_desc}. Activo listado en "
            f"{fecha.date()} (CSV o serie diaria continua); ventana local "
            f"de ±30 días sin saltos diarios extremos. Se mantiene en modelo "
            f"base; sólo se filtra en variante robusta documentada."
        )

    # ---- Categoría A: datos inválidos / corruptos ----
    if ratio is not None and not pd.isna(ratio):
        if ratio > 100 and n_saltos > 5:
            return (
                "A_dato_invalido",
                "filtrar_como_dato_invalido",
                f"Ratio P_max/P_min={ratio:.0f}x con {n_saltos} saltos diarios "
                f"bidireccionales globales: serie contaminada por reuso de "
                f"ticker tras delisting. Evento documentado: {ev_desc}."
            )

    if not listado and ev_tipo in ("M&A", "LBO", "merger", "bankruptcy"):
        return (
            "A_dato_invalido",
            "filtrar_como_dato_invalido",
            f"Activo NO listado en universo en {fecha.date()} (verificación "
            f"CSV+serie); evento corporativo {ev_tipo} ({ev_fecha}): {ev_desc}. "
            f"Precios posteriores no representan activo invertible."
        )

    if ratio is not None and not pd.isna(ratio) and ratio > 1000:
        return (
            "A_dato_invalido",
            "filtrar_como_dato_invalido",
            f"Ratio P_max/P_min={ratio:.0f}x es físicamente incompatible con "
            f"un componente del SPX. Datos corruptos en la fuente yfinance."
        )

    # ---- Categoría B: evento corporativo mal ajustado ----
    if ev_tipo in ("spin-off", "reverse_split", "reorg"):
        return (
            "B_evento_mal_ajustado",
            "filtrar_por_evento_corporativo_mal_ajustado",
            f"Evento corporativo {ev_tipo} ({ev_fecha}): {ev_desc}. "
            f"yfinance no ajusta retroactivamente este tipo de evento de "
            f"forma fiable; el precio histórico previo no es comparable."
        )

    if (ratio is not None and not pd.isna(ratio) and
        10 < ratio <= 1000 and n_saltos < 3):
        return (
            "B_evento_mal_ajustado",
            "filtrar_por_evento_corporativo_mal_ajustado",
            f"Ratio P_max/P_min={ratio:.0f}x con pocos saltos diarios "
            f"globales ({n_saltos}): consistente con split/spin-off/dividendo "
            f"especial no ajustado correctamente en la serie. Evento: {ev_desc}."
        )

    # ---- Categoría D: dudoso ----
    return (
        "D_dudoso",
        "filtrar_por_prudencia_caso_dudoso",
        f"Evidencia incompleta. Ratio={ratio:.1f}x, saltos_global={n_saltos}, "
        f"saltos_local={n_saltos_local}, listado={listado}, evento={ev_desc}. "
        f"No es posible determinar con seguridad si es error o movimiento "
        f"real; por prudencia se filtra en modelo base."
    )


# ----------------------------------------------------------------------------
# Análisis temporal y específico
# ----------------------------------------------------------------------------

def resumen_por_mes(df: pd.DataFrame) -> pd.DataFrame:
    """Agregación mensual de outliers."""
    df = df.copy()
    df["mes"] = df["fecha"].dt.to_period("M").astype(str)
    rows = []
    for mes, g in df.groupby("mes"):
        cat_dom = g["categoria"].mode().iloc[0] if len(g) else "n/a"
        rows.append({
            "mes": mes,
            "n_outliers": len(g),
            "n_tickers": g["ticker"].nunique(),
            "categoria_dominante": cat_dom,
            "n_A_invalidos": (g["categoria"] == "A_dato_invalido").sum(),
            "n_B_mal_ajustados": (g["categoria"] == "B_evento_mal_ajustado").sum(),
            "n_C_reales": (g["categoria"] == "C_movimiento_real").sum(),
            "n_D_dudosos": (g["categoria"] == "D_dudoso").sum(),
            "tickers": ", ".join(sorted(g["ticker"].unique())),
        })
    return pd.DataFrame(rows).sort_values("mes")


def resumen_por_ticker(df: pd.DataFrame) -> pd.DataFrame:
    """Agregación por ticker."""
    rows = []
    for ticker, g in df.groupby("ticker"):
        cat_dom = g["categoria"].mode().iloc[0]
        dec_dom = g["decision_metodologica"].mode().iloc[0]
        rows.append({
            "ticker": ticker,
            "nombre": g.iloc[0]["nombre"],
            "n_outliers": len(g),
            "categoria_dominante": cat_dom,
            "decision_dominante": dec_dom,
            "fecha_min": g["fecha"].min().date().isoformat(),
            "fecha_max": g["fecha"].max().date().isoformat(),
            "r_max": g["retorno_mensual"].max(),
            "r_min": g["retorno_mensual"].min(),
            "evento_corporativo": g.iloc[0]["evento_corporativo"],
            "evento_tipo": g.iloc[0]["evento_tipo"],
            "ratio_pmax_pmin": g.iloc[0]["ratio_pmax_pmin"],
            "n_saltos_diarios_global": g.iloc[0]["n_saltos_diarios_global"],
        })
    return pd.DataFrame(rows).sort_values("n_outliers", ascending=False)


def diagnostico_septiembre_2012(df: pd.DataFrame) -> pd.DataFrame:
    """Análisis del periodo donde el usuario observó variabilidad anómala."""
    # Periodo: 2011-Q3 a 2013-Q1 (incluye sept 2012 ± 1 año)
    mask = (df["fecha"] >= "2011-07-01") & (df["fecha"] <= "2013-03-31")
    sub = df[mask].copy().sort_values("fecha")
    if not len(sub):
        return pd.DataFrame()
    rows = []
    for _, r in sub.iterrows():
        rows.append({
            "fecha": r["fecha"].date().isoformat(),
            "ticker": r["ticker"],
            "nombre": r["nombre"],
            "retorno_mensual": r["retorno_mensual"],
            "listado_en_fecha": r["listado_en_fecha"],
            "evento_corporativo": r["evento_corporativo"],
            "evento_fecha": r["evento_fecha"],
            "evento_tipo": r["evento_tipo"],
            "ratio_pmax_pmin": r["ratio_pmax_pmin"],
            "n_saltos_diarios_global": r["n_saltos_diarios_global"],
            "n_saltos_diarios_local_30d": r["n_saltos_diarios_local_30d"],
            "categoria": r["categoria"],
            "decision_metodologica": r["decision_metodologica"],
            "diagnostico_origen": _origen_dato(r),
        })
    return pd.DataFrame(rows)


def _origen_dato(r) -> str:
    """Identifica origen probable del problema."""
    ratio = r.get("ratio_pmax_pmin", np.nan)
    n_saltos = r.get("n_saltos_diarios_global", 0)
    if not pd.isna(ratio) and ratio > 100 and n_saltos > 5:
        return "yfinance: ticker reusado tras delisting (precio fantasma)"
    if not r["listado_en_fecha"]:
        return "universo: ticker fuera de snapshot del año, pero parquet lo conserva"
    if r["evento_tipo"] in ("M&A", "LBO", "merger", "bankruptcy"):
        return "yfinance: serie continúa post-evento corporativo"
    if r["evento_tipo"] in ("spin-off", "reverse_split"):
        return "yfinance: ajuste de precio histórico inconsistente"
    return "indeterminado"


def tabla_decisiones_metodologicas() -> pd.DataFrame:
    """Tabla resumen de las reglas aplicadas."""
    return pd.DataFrame([
        {
            "criterio": "ratio P_max/P_min > 100x AND saltos diarios > 5",
            "categoria": "A — Dato inválido / corrupto",
            "decision": "filtrar_como_dato_invalido",
            "justificacion": (
                "Patrón inequívoco de reuso de ticker tras delisting. La serie "
                "no representa un activo invertible. Filtrar en modelo base."
            ),
        },
        {
            "criterio": "Activo NO listado en universo de la fecha + evento M&A/LBO/merger/quiebra",
            "categoria": "A — Dato inválido / corrupto",
            "decision": "filtrar_como_dato_invalido",
            "justificacion": (
                "El activo no formaba parte del universo en esa fecha; precios "
                "posteriores son fantasma. Filtrar en modelo base."
            ),
        },
        {
            "criterio": "ratio P_max/P_min > 1000x (sin importar saltos)",
            "categoria": "A — Dato inválido / corrupto",
            "decision": "filtrar_como_dato_invalido",
            "justificacion": (
                "Imposible para componente del SPX en ningún horizonte real. "
                "Datos corruptos. Filtrar en modelo base."
            ),
        },
        {
            "criterio": "evento_tipo ∈ {meme, recovery, corporate_news, IPO_recent, sector_rally} + listado + ratio<500 + saltos<2",
            "categoria": "C — Movimiento real extremo",
            "decision": "mantener_en_modelo_base",
            "justificacion": (
                "Movimiento real con causa pública verificable (squeeze, "
                "noticia, IPO, sector rally). Mantener en modelo base; "
                "filtrar SOLO en variante robusta documentada."
            ),
        },
        {
            "criterio": "evento_tipo ∈ {spin-off, reverse_split, reorg}",
            "categoria": "B — Evento corporativo mal ajustado",
            "decision": "filtrar_por_evento_corporativo_mal_ajustado",
            "justificacion": (
                "yfinance no ajusta retroactivamente este tipo de evento de "
                "forma fiable. Filtrar en modelo base."
            ),
        },
        {
            "criterio": "10 < ratio ≤ 1000 con saltos < 3",
            "categoria": "B — Evento corporativo mal ajustado",
            "decision": "filtrar_por_evento_corporativo_mal_ajustado",
            "justificacion": (
                "Patrón consistente con split/spin-off/dividendo especial no "
                "ajustado. Filtrar en modelo base."
            ),
        },
        {
            "criterio": "Resto",
            "categoria": "D — Caso dudoso",
            "decision": "filtrar_por_prudencia_caso_dudoso",
            "justificacion": (
                "Evidencia incompleta. Por prudencia se filtra en modelo "
                "base; en variante robusta exhaustiva se podría re-evaluar."
            ),
        },
    ])


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------

def main() -> None:
    print(f"[diagnostico] Threshold |r| > {THRESHOLD}")

    print("[diagnostico] Cargando inputs...")
    universo_csv = cargar_universo()
    universo_anios = universo_por_anio(universo_csv)
    retornos = cargar_retornos_mensuales()
    precios_m = cargar_precios_mensuales()
    print(f"  Universo:     {universo_csv['symbol'].nunique()} tickers únicos, "
          f"{len(universo_anios)} años")
    print(f"  Retornos:     {retornos.shape}")

    print("[diagnostico] Detectando outliers...")
    outliers = detectar_outliers(retornos, THRESHOLD)
    print(f"  {len(outliers)} outliers en {outliers['ticker'].nunique()} tickers")

    print("[diagnostico] Enriqueciendo metadatos...")
    enriched = []
    for i, row in outliers.iterrows():
        d = enriquecer_outlier(row.to_dict(), precios_m, universo_csv,
                               universo_anios)
        cat, dec, just = clasificar(d)
        d["categoria"] = cat
        d["decision_metodologica"] = dec
        d["justificacion"] = just
        enriched.append(d)
    df_outliers = pd.DataFrame(enriched)
    df_outliers = df_outliers.sort_values(["categoria", "ticker", "fecha"])

    print("[diagnostico] Generando hojas resumen...")
    df_por_ticker = resumen_por_ticker(df_outliers)
    df_por_mes = resumen_por_mes(df_outliers)
    df_sept2012 = diagnostico_septiembre_2012(df_outliers)
    df_decisiones = tabla_decisiones_metodologicas()

    cat_a = df_outliers[df_outliers["categoria"] == "A_dato_invalido"]
    cat_b = df_outliers[df_outliers["categoria"] == "B_evento_mal_ajustado"]
    cat_c = df_outliers[df_outliers["categoria"] == "C_movimiento_real"]
    cat_d = df_outliers[df_outliers["categoria"] == "D_dudoso"]

    print(f"  A (datos inválidos):       {len(cat_a)} outliers / {cat_a['ticker'].nunique()} tickers")
    print(f"  B (eventos mal ajustados): {len(cat_b)} outliers / {cat_b['ticker'].nunique()} tickers")
    print(f"  C (movimientos reales):    {len(cat_c)} outliers / {cat_c['ticker'].nunique()} tickers")
    print(f"  D (dudosos):               {len(cat_d)} outliers / {cat_d['ticker'].nunique()} tickers")

    print("[diagnostico] Escribiendo Excel...")
    out_path = ROOT / "output/debug/_outliers_diagnostico.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as w:
        df_outliers.to_excel(w, sheet_name="Outliers_Completos", index=False)
        df_por_ticker.to_excel(w, sheet_name="Resumen_por_Ticker", index=False)
        df_por_mes.to_excel(w, sheet_name="Resumen_por_Mes", index=False)
        cat_a.to_excel(w, sheet_name="Cat_A_Datos_Invalidos", index=False)
        cat_b.to_excel(w, sheet_name="Cat_B_Eventos_Mal_Ajust", index=False)
        cat_c.to_excel(w, sheet_name="Cat_C_Movimientos_Reales", index=False)
        cat_d.to_excel(w, sheet_name="Cat_D_Dudosos", index=False)
        df_sept2012.to_excel(w, sheet_name="Sept_2012_Diagnostico", index=False)
        df_decisiones.to_excel(w, sheet_name="Decisiones_Metodologicas", index=False)
    print(f"[diagnostico] OK -> {out_path}")
    print()
    print("=== RESPUESTAS A PREGUNTAS DE TRAZABILIDAD ===")
    print(f"¿Cuántos outliers había?            {len(df_outliers)}")
    print(f"¿En qué fechas se concentran?")
    top_meses = df_por_mes.nlargest(5, 'n_outliers')[['mes','n_outliers']]
    for _, r in top_meses.iterrows():
        print(f"   {r['mes']}: {r['n_outliers']} outliers")
    print(f"¿Qué tickers los causan?            {df_outliers['ticker'].nunique()} tickers")
    print(f"   top 5: {list(df_por_ticker.head(5)['ticker'])}")
    print(f"¿Cuántos eran errores de datos?     {len(cat_a)} (Cat A)")
    print(f"   más {len(cat_b)} eventos mal ajustados (Cat B)")
    print(f"¿Cuántos eran movimientos reales?   {len(cat_c)} (Cat C)")
    print(f"¿Dudosos?                            {len(cat_d)} (Cat D)")


if __name__ == "__main__":
    main()
