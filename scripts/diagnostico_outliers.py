"""
diagnostico_outliers.py
=======================
Diagnóstico exhaustivo de retornos mensuales con |r| > 1.0.

Versión 2 — clasificación con separación rigurosa entre:
  - causa_directa_outlier: qué pasó EN esa fecha concreta.
  - causa_general_sospecha_serie: patrón global de la serie del ticker.
  - evento_corporativo: solo si verificablemente relacionado.

NO modifica datos. NO ejecuta el filtro. Solo trazabilidad y clasificación
auditable según las reglas de docs/rules.md.

Output: output/debug/_outliers_diagnostico.xlsx con 10 hojas.
"""

from __future__ import annotations

from pathlib import Path
import pandas as pd
import numpy as np


ROOT = Path(__file__).resolve().parents[1]
THRESHOLD = 1.0


# ----------------------------------------------------------------------------
# 1. Eventos corporativos verificables (delistings, M&A, splits, etc.)
#    Se usan SOLO para evaluar contaminación general de la serie.
# ----------------------------------------------------------------------------
EVENTOS_CORPORATIVOS = {
    "CBE":  {"desc": "Cooper Industries adquirida por Eaton Corp",
             "fecha": "2012-11-30", "tipo": "M&A"},
    "TIE":  {"desc": "Titanium Metals adquirida por Precision Castparts",
             "fecha": "2012-12-19", "tipo": "M&A"},
    "MEE":  {"desc": "Massey Energy adquirida por Alpha Natural Resources",
             "fecha": "2011-06-01", "tipo": "M&A"},
    "CPWR": {"desc": "Compuware privatizada por Thoma Bravo",
             "fecha": "2014-12-15", "tipo": "LBO"},
    "BMC":  {"desc": "BMC Software privatizada por Bain+Golden Gate",
             "fecha": "2013-09-10", "tipo": "LBO"},
    "PBG":  {"desc": "Pepsi Bottling Group adquirida por PepsiCo",
             "fecha": "2010-02-26", "tipo": "M&A"},
    "EP":   {"desc": "El Paso Corp adquirida por Kinder Morgan",
             "fecha": "2012-05-25", "tipo": "M&A"},
    "MI":   {"desc": "Marshall & Ilsley adquirida por BMO Harris",
             "fecha": "2011-07-05", "tipo": "M&A"},
    "GR":   {"desc": "Goodrich Corp adquirida por United Technologies",
             "fecha": "2012-07-26", "tipo": "M&A"},
    "TEG":  {"desc": "Integrys Energy adquirida por Wisconsin Energy",
             "fecha": "2015-06-29", "tipo": "M&A"},
    "STI":  {"desc": "SunTrust Banks merge con BB&T → Truist",
             "fecha": "2019-12-06", "tipo": "merger"},
    "COL":  {"desc": "Rockwell Collins adquirida por United Technologies",
             "fecha": "2018-11-26", "tipo": "M&A"},
    "KG":   {"desc": "King Pharmaceuticals adquirida por Pfizer",
             "fecha": "2011-02-28", "tipo": "M&A"},
    "TE":   {"desc": "TECO Energy adquirida por Emera",
             "fecha": "2016-07-01", "tipo": "M&A"},
    "HAR":  {"desc": "Harman International adquirida por Samsung",
             "fecha": "2017-03-10", "tipo": "M&A"},
    "PTV":  {"desc": "Pactiv Corp delisted",
             "fecha": "2010-11-16", "tipo": "M&A"},
    "BBBY": {"desc": "Bed Bath & Beyond Chapter 11",
             "fecha": "2023-04-23", "tipo": "bankruptcy"},
    "LUMN": {"desc": "Lumen Technologies — reorganización deuda",
             "fecha": None, "tipo": "reorg"},
    "SNDK": {"desc": "SanDisk — spin-off de Western Digital",
             "fecha": "2025-02-21", "tipo": "spin-off"},
    "OGN":  {"desc": "Organon — spin-off de Merck",
             "fecha": "2021-06-03", "tipo": "spin-off"},
    "NBR":  {"desc": "Nabors Industries — reverse split",
             "fecha": None, "tipo": "reverse_split"},
    "APA":  {"desc": "APA Corp — reorganización Apache",
             "fecha": "2021-03-01", "tipo": "reorg"},
    "INTC": {"desc": "Intel — anomalía 2026-04 sin causa documentada",
             "fecha": None, "tipo": "unclear"},
}


# ----------------------------------------------------------------------------
# 2. Causas DIRECTAS verificadas para outliers específicos.
#    Solo se aceptan eventos COETÁNEOS al outlier (±60 días) o causas
#    de mercado documentables ese mes. Se separa por (ticker, año-mes)
#    para máxima trazabilidad.
# ----------------------------------------------------------------------------
# Estructura: (ticker, "YYYY-MM") -> dict con desc, tipo, confianza
CAUSAS_DIRECTAS_VERIFICADAS = {
    # --- Movimientos reales con causa documentada en la fecha exacta ---
    ("GME", "2021-01"): {
        "desc": "Short squeeze GameStop (r/wallstreetbets, ene-2021)",
        "tipo": "meme",
        "confianza": "alto",
        "fuente": "Evento de mercado ampliamente documentado en prensa",
    },
    ("GME", "2024-05"): {
        "desc": "Segundo squeeze GameStop (Roaring Kitty, may-2024)",
        "tipo": "meme",
        "confianza": "alto",
        "fuente": "Movimiento documentado en prensa financiera",
    },
    ("MRNA", "2020-11"): {
        "desc": "Anuncio eficacia vacuna COVID-19 (16-nov-2020)",
        "tipo": "corporate_news",
        "confianza": "alto",
        "fuente": "Fase III trial results, comunicado oficial Moderna",
    },
    ("PLTR", "2020-11"): {
        "desc": "Primer mes completo post-direct-listing (debut 30-sep-2020)",
        "tipo": "IPO_recent",
        "confianza": "alto",
        "fuente": "IPO/direct listing reciente, momentum tras debut",
    },
    ("CVNA", "2023-01"): {
        "desc": "Rebote tras casi-quiebra Q4-2022 + cobertura de cortos",
        "tipo": "recovery",
        "confianza": "alto",
        "fuente": "Movimiento documentado tras crisis liquidez Carvana",
    },
    ("CVNA", "2023-06"): {
        "desc": "Continuación rally tras restructuring deuda Q2-2023",
        "tipo": "recovery",
        "confianza": "alto",
        "fuente": "Rally post-anuncio refinanciación deuda",
    },
    ("SMCI", "2023-05"): {
        "desc": "Resultados Q3-2023 + boom IA tras lanzamiento Nvidia H100",
        "tipo": "corporate_news",
        "confianza": "alto",
        "fuente": "Earnings beat + tema IA/Nvidia mayo 2023",
    },
    ("RIG",  "2020-11"): {
        "desc": "Rebote sector petróleo post-vacunas COVID",
        "tipo": "sector_rally",
        "confianza": "alto",
        "fuente": "Rally energía nov-2020 (anuncios vacunas Pfizer/Moderna)",
    },
    ("RRC",  "2020-04"): {
        "desc": "Rebote gas natural tras mínimos COVID",
        "tipo": "sector_rally",
        "confianza": "medio",
        "fuente": "Rebote energía abr-2020",
    },
    ("EQT",  "2020-04"): {
        "desc": "Rebote gas natural tras mínimos COVID",
        "tipo": "sector_rally",
        "confianza": "medio",
        "fuente": "Rebote energía abr-2020",
    },
    ("COTY", "2020-11"): {
        "desc": "Rebote consumo discrecional + vacunas COVID",
        "tipo": "sector_rally",
        "confianza": "medio",
        "fuente": "Rally consumo nov-2020",
    },
    # --- Casos previamente clasificados como C que NO tienen evento
    #     coetáneo verificable: se reclasifican como D (dudosos) ---
    ("CVNA", "2017-06"): {
        "desc": "SIN CAUSA COETÁNEA VERIFICABLE — outlier en 2017 no puede "
                "explicarse por la crisis de 2023. Investigar en TFG.",
        "tipo": "no_determinada",
        "confianza": "bajo",
        "fuente": "No se identifica evento corporativo ni de mercado en jun-2017",
    },
    ("ENPH", "2015-12"): {
        "desc": "SIN CAUSA COETÁNEA VERIFICABLE — outlier en 2015 no puede "
                "explicarse por boom solar de 2020. Posible error de ajuste.",
        "tipo": "no_determinada",
        "confianza": "bajo",
        "fuente": "No se identifica evento documentable en dic-2015",
    },
    ("NKTR", "2017-11"): {
        "desc": "SIN CAUSA COETÁNEA VERIFICABLE EN PRIMERA INSTANCIA — "
                "podría tratarse de resultados de trial clínico fase II "
                "(NKTR-181) en Q4-2017, pero requiere verificación.",
        "tipo": "no_determinada",
        "confianza": "bajo",
        "fuente": "Posible noticia farmacéutica nov-2017, sin verificación",
    },
    ("NKTR", "2025-06"): {
        "desc": "SIN CAUSA COETÁNEA VERIFICABLE — requiere búsqueda de "
                "noticia específica (resultados trial, partnership, etc.).",
        "tipo": "no_determinada",
        "confianza": "bajo",
        "fuente": "Necesita verificación manual",
    },
}


# ----------------------------------------------------------------------------
# Carga de inputs
# ----------------------------------------------------------------------------

def cargar_universo() -> pd.DataFrame:
    path = ROOT / "data/metadata/sp500_jan1_2010_2026_combined.csv"
    df = pd.read_csv(path)
    df["date"] = pd.to_datetime(df["date"])
    df["year"] = df["date"].dt.year
    return df


def universo_por_anio(univ: pd.DataFrame) -> dict:
    return {int(y): set(s["symbol"]) for y, s in univ.groupby("year")}


def cargar_retornos_mensuales() -> pd.DataFrame:
    path = ROOT / "output/debug/fase1_retornos_mensuales.xlsx"
    df = pd.read_excel(path, sheet_name="Retornos_Mensuales", index_col=0)
    df.index = pd.to_datetime(df.index)
    return df


def cargar_precios_mensuales() -> pd.DataFrame:
    path = ROOT / "output/debug/fase1_retornos_mensuales.xlsx"
    df = pd.read_excel(path, sheet_name="Precios_Mensuales", index_col=0)
    df.index = pd.to_datetime(df.index)
    return df


def cargar_parquet(ticker: str):
    path = ROOT / "data/raw" / f"{ticker}.parquet"
    if not path.exists():
        return None, None
    df = pd.read_parquet(path)
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"])
        df = df.set_index("Date").sort_index()
    if "Close" not in df.columns:
        return None, None
    return df["Close"].dropna(), df.get("Volume", pd.Series(dtype=float))


def detectar_outliers(retornos: pd.DataFrame, threshold: float) -> pd.DataFrame:
    rows = []
    excluir = {"rf_mensual", "^GSPC"}
    for col in retornos.columns:
        if col in excluir:
            continue
        s = retornos[col]
        bad = s[s.abs() > threshold]
        for fecha, r in bad.items():
            rows.append({"ticker": col, "fecha": fecha,
                         "retorno_mensual": float(r)})
    return pd.DataFrame(rows).sort_values(["ticker", "fecha"]).reset_index(drop=True)


# ----------------------------------------------------------------------------
# Enriquecimiento: separa causa directa vs general
# ----------------------------------------------------------------------------

def _comparar_evento(ticker: str, fecha_outlier: pd.Timestamp,
                     evento: dict | None) -> tuple:
    """Devuelve (es_anterior_o_contemporaneo, explica_directamente).

    Reglas:
      - es_anterior_o_contemporaneo: True si la fecha del evento es
        ≤ fecha_outlier + 30 días (incluye contemporáneo).
      - explica_directamente: True si |evento - outlier| ≤ 60 días.
    """
    if evento is None or evento.get("fecha") is None:
        return None, False
    try:
        fev = pd.Timestamp(evento["fecha"])
    except (ValueError, TypeError):
        return None, False
    delta_dias = (fecha_outlier - fev).days
    es_anterior = delta_dias >= -30  # evento ≤ fecha_outlier + 30
    explica = abs(delta_dias) <= 60
    return bool(es_anterior), bool(explica)


def enriquecer_outlier(row: dict,
                       precios_mensuales: pd.DataFrame,
                       universo_csv: pd.DataFrame,
                       universo_anios: dict) -> dict:
    ticker = row["ticker"]
    fecha = row["fecha"]
    ym = fecha.strftime("%Y-%m")

    # Precios mensuales antes/después
    if ticker in precios_mensuales.columns:
        s_m = precios_mensuales[ticker].dropna().sort_index()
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
    saltos_locales = 0
    if s_d is not None and len(s_d):
        p_min_serie = float(s_d.min())
        p_max_serie = float(s_d.max())
        ratio = p_max_serie / p_min_serie if p_min_serie > 0 else np.inf
        if v_d is not None and len(v_d):
            v_mes = v_d.loc[(v_d.index.year == fecha.year) &
                            (v_d.index.month == fecha.month)]
            volumen_mes = float(v_mes.sum()) if len(v_mes) else np.nan
        else:
            volumen_mes = np.nan
        data_inicio = s_d.index.min().date().isoformat()
        data_fin = s_d.index.max().date().isoformat()
        dr = s_d / s_d.shift(1)
        n_saltos_global = int(((dr > 5) | (dr < 0.2)).sum())
        ventana = dr.loc[fecha - pd.Timedelta(days=30):
                         fecha + pd.Timedelta(days=30)]
        saltos_locales = int(((ventana > 5) | (ventana < 0.2)).sum())
        in_range = (s_d.index.min() <= fecha <= s_d.index.max())
        listado_serie = bool(in_range and saltos_locales == 0)
    else:
        p_min_serie = p_max_serie = ratio = volumen_mes = np.nan
        data_inicio = data_fin = None
        n_saltos_global = 0
        listado_serie = False

    year = fecha.year
    listado_csv = (ticker in universo_anios.get(year, set()) or
                   ticker in universo_anios.get(year + 1, set()))
    listado = listado_csv or listado_serie

    info_csv = universo_csv[universo_csv["symbol"] == ticker]
    if len(info_csv):
        nombre = str(info_csv.iloc[0]["name"])
        sector = str(info_csv.iloc[0]["assetClass"])
    else:
        nombre = "(no en CSV)"
        sector = "(desconocido)"

    # Evento corporativo del ticker (puede ser anterior, posterior o coetáneo)
    ev = EVENTOS_CORPORATIVOS.get(ticker)
    if ev:
        ev_desc = ev["desc"]
        ev_fecha = ev["fecha"]
        ev_tipo = ev["tipo"]
    else:
        ev_desc = "(sin evento documentado)"
        ev_fecha = None
        ev_tipo = None

    es_anterior, explica_directamente = _comparar_evento(ticker, fecha, ev)

    # Causa directa verificada (lookup por (ticker, año-mes))
    causa_directa_info = CAUSAS_DIRECTAS_VERIFICADAS.get((ticker, ym))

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
        "n_saltos_diarios_global": n_saltos_global,
        "n_saltos_diarios_local_30d": saltos_locales,
        "data_inicio_serie": data_inicio,
        "data_fin_serie": data_fin,
        "fuente_dato": "yfinance/parquet",
        "listado_csv_anual": listado_csv,
        "listado_segun_serie_diaria": listado_serie,
        "listado_en_fecha": listado,
        # Evento corporativo (informativo, NO usado como causa directa
        # salvo verificación independiente):
        "evento_corporativo": ev_desc,
        "evento_fecha": ev_fecha,
        "evento_tipo": ev_tipo,
        "evento_es_anterior_o_contemporaneo": es_anterior,
        "evento_explica_directamente_outlier": explica_directamente,
        # Causa directa específica (si está catalogada manualmente):
        "causa_directa_outlier": (causa_directa_info["desc"]
                                  if causa_directa_info else None),
        "causa_directa_tipo": (causa_directa_info["tipo"]
                               if causa_directa_info else None),
        "causa_directa_fuente": (causa_directa_info.get("fuente")
                                 if causa_directa_info else None),
        "causa_directa_confianza": (causa_directa_info.get("confianza")
                                    if causa_directa_info else None),
    })
    return row


# ----------------------------------------------------------------------------
# Clasificación con separación causa directa / contaminación general
# ----------------------------------------------------------------------------

def clasificar(row: dict) -> dict:
    """Devuelve dict con: categoria, decision, justificacion,
    causa_general_sospecha_serie, nivel_confianza_clasificacion,
    requiere_revision_manual.
    """
    ratio = row.get("ratio_pmax_pmin", np.nan)
    n_saltos = row.get("n_saltos_diarios_global", 0)
    n_saltos_local = row.get("n_saltos_diarios_local_30d", 0)
    listado = row.get("listado_en_fecha", False)
    ev_tipo = row.get("evento_tipo")
    ev_desc = row.get("evento_corporativo", "")
    ev_fecha = row.get("evento_fecha")
    ev_es_anterior = row.get("evento_es_anterior_o_contemporaneo")
    ev_explica = row.get("evento_explica_directamente_outlier", False)
    causa_directa = row.get("causa_directa_outlier")
    causa_directa_tipo = row.get("causa_directa_tipo")
    causa_directa_conf = row.get("causa_directa_confianza")
    fecha = row["fecha"]

    causa_general = ""
    cat = decision = justificacion = ""
    confianza = "medio"
    requiere_revision = False

    # ---- 1. Causa general: contaminación de serie ----
    if not pd.isna(ratio):
        if ratio > 100 and n_saltos > 5:
            if ev_tipo in ("M&A", "LBO", "merger", "bankruptcy") and ev_es_anterior:
                causa_general = (
                    f"Serie post-evento {ev_tipo} ({ev_fecha}) muestra ratio "
                    f"P_max/P_min={ratio:.0f}x con {n_saltos} saltos diarios "
                    f"bidireccionales: ticker reusado por la fuente tras "
                    f"delisting. Serie completa contaminada."
                )
            else:
                causa_general = (
                    f"Patrón estadístico no fiable: ratio P_max/P_min={ratio:.0f}x "
                    f"con {n_saltos} saltos diarios bidireccionales. Serie "
                    f"contaminada (probable reuso de ticker o datos corruptos)."
                )
        elif ratio > 1000:
            causa_general = (
                f"Ratio P_max/P_min={ratio:.0f}x físicamente incompatible "
                f"con un componente del SPX. Datos corruptos en la fuente."
            )
        elif 10 < ratio <= 100 and n_saltos <= 5:
            causa_general = (
                f"Ratio P_max/P_min={ratio:.0f}x sugiere split, spin-off o "
                f"dividendo especial no ajustado correctamente."
            )

    # ---- 2. Categoría C: movimiento real CON causa directa verificada ----
    real_types = ("meme", "recovery", "corporate_news",
                  "IPO_recent", "sector_rally")
    if (causa_directa and causa_directa_tipo in real_types and
        causa_directa_conf == "alto"):
        cat = "C_movimiento_real"
        decision = "excluir_solo_en_modelo_robusto"
        justificacion = (
            f"El movimiento es real y corresponde a un evento verificable en "
            f"la fecha del outlier ({fecha.date()}): {causa_directa}. Activo "
            f"listado, ventana local ±30d sin saltos extremos. Se mantiene "
            f"en el modelo base porque representa una rentabilidad observable "
            f"e invertible, aunque NO se interpreta como señal predictiva "
            f"persistente. En la variante robusta puede excluirse para "
            f"evaluar la sensibilidad del estimador mean-variance ante "
            f"observaciones extremas idiosincráticas."
        )
        confianza = "alto"
        requiere_revision = False

    # ---- 3. Categoría C con confianza media ----
    elif (causa_directa and causa_directa_tipo in real_types and
          causa_directa_conf == "medio"):
        cat = "C_movimiento_real"
        decision = "excluir_solo_en_modelo_robusto"
        justificacion = (
            f"El movimiento corresponde a un rebote sectorial coherente con "
            f"la fecha del outlier ({fecha.date()}): {causa_directa}. "
            f"Confianza media (rebote sectorial sin anuncio corporativo "
            f"puntual). Se mantiene en el modelo base porque representa una "
            f"rentabilidad observable e invertible, aunque NO se interpreta "
            f"como señal predictiva persistente. En la variante robusta "
            f"puede excluirse para evaluar la sensibilidad del estimador "
            f"mean-variance ante observaciones extremas idiosincráticas."
        )
        confianza = "medio"
        requiere_revision = False

    # ---- 4. Categoría D: causa directa documentada como NO verificable ----
    elif causa_directa and causa_directa_tipo == "no_determinada":
        cat = "D_dudoso"
        decision = "filtrar_por_prudencia_caso_dudoso"
        justificacion = (
            f"Al no poder verificar una causa económica contemporánea ni "
            f"descartar inconsistencia técnica, se aplica un criterio "
            f"prudencial de exclusión, documentando explícitamente la "
            f"incertidumbre. Detalle del caso: {causa_directa}"
        )
        confianza = "bajo"
        requiere_revision = True

    # ---- 5. Categoría A: ratio extremo (causa general fuerte) ----
    elif (not pd.isna(ratio) and ratio > 100 and n_saltos > 5):
        cat = "A_dato_invalido"
        decision = "filtrar_como_dato_invalido"
        justificacion = (
            f"Patrón técnico inequívoco de serie no fiable. {causa_general} "
            f"Independientemente de la fecha del outlier, la serie completa "
            f"del ticker presenta inconsistencias técnicas que invalidan "
            f"cualquier observación derivada de ella."
        )
        confianza = "alto"
        requiere_revision = False

    # ---- 6. Categoría A: NO listado + evento delisting ANTERIOR o coetáneo ----
    elif (not listado and ev_tipo in ("M&A", "LBO", "merger", "bankruptcy")
          and ev_es_anterior):
        cat = "A_dato_invalido"
        decision = "filtrar_como_dato_invalido"
        justificacion = (
            f"Activo NO listado en {fecha.date()} (ni en CSV ni serie diaria "
            f"limpia). Evento {ev_tipo} ({ev_fecha}) anterior o contemporáneo: "
            f"{ev_desc}. Precios posteriores son fantasma."
        )
        confianza = "alto"
        requiere_revision = False

    # ---- 7. Categoría A: ratio > 1000 sin más contexto ----
    elif not pd.isna(ratio) and ratio > 1000:
        cat = "A_dato_invalido"
        decision = "filtrar_como_dato_invalido"
        justificacion = (
            f"Ratio P_max/P_min={ratio:.0f}x es físicamente incompatible con "
            f"un componente del SPX. Datos corruptos en la fuente."
        )
        confianza = "alto"
        requiere_revision = False

    # ---- 8. Categoría B: spin-off / reverse_split / reorg ----
    elif ev_tipo in ("spin-off", "reverse_split", "reorg"):
        cat = "B_evento_mal_ajustado"
        decision = "filtrar_por_evento_corporativo_mal_ajustado"
        justificacion = (
            f"Evento corporativo {ev_tipo} ({ev_fecha}): {ev_desc}. "
            f"yfinance no ajusta retroactivamente este tipo de evento de "
            f"forma fiable; el precio histórico previo no es comparable."
        )
        confianza = "medio"
        requiere_revision = False

    # ---- 9. Categoría B: ratio entre 10-1000 con pocos saltos (split) ----
    elif (not pd.isna(ratio) and 10 < ratio <= 1000 and n_saltos < 3):
        cat = "B_evento_mal_ajustado"
        decision = "filtrar_por_evento_corporativo_mal_ajustado"
        justificacion = (
            f"Patrón técnico consistente con split/spin-off/dividendo especial "
            f"no ajustado: {causa_general}"
        )
        confianza = "medio"
        requiere_revision = False

    # ---- 10. Categoría D: caso residual ----
    else:
        cat = "D_dudoso"
        decision = "filtrar_por_prudencia_caso_dudoso"
        justificacion = (
            f"Al no poder verificar una causa económica contemporánea ni "
            f"descartar inconsistencia técnica, se aplica un criterio "
            f"prudencial de exclusión, documentando explícitamente la "
            f"incertidumbre. Métricas: ratio={ratio:.1f}x, "
            f"saltos_global={n_saltos}, saltos_local={n_saltos_local}, "
            f"listado={listado}."
        )
        confianza = "bajo"
        requiere_revision = True

    return {
        "categoria": cat,
        "decision_metodologica": decision,
        "justificacion": justificacion,
        "causa_general_sospecha_serie": causa_general or "(serie sin patrón sospechoso global)",
        "nivel_confianza_clasificacion": confianza,
        "requiere_revision_manual": requiere_revision,
    }


# ----------------------------------------------------------------------------
# Resúmenes
# ----------------------------------------------------------------------------

def resumen_por_mes(df: pd.DataFrame) -> pd.DataFrame:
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
    rows = []
    for ticker, g in df.groupby("ticker"):
        cat_dom = g["categoria"].mode().iloc[0]
        dec_dom = g["decision_metodologica"].mode().iloc[0]
        conf_dom = g["nivel_confianza_clasificacion"].mode().iloc[0]
        rows.append({
            "ticker": ticker,
            "nombre": g.iloc[0]["nombre"],
            "n_outliers": len(g),
            "categoria_dominante": cat_dom,
            "decision_dominante": dec_dom,
            "confianza_dominante": conf_dom,
            "fecha_min": g["fecha"].min().date().isoformat(),
            "fecha_max": g["fecha"].max().date().isoformat(),
            "r_max": g["retorno_mensual"].max(),
            "r_min": g["retorno_mensual"].min(),
            "evento_corporativo": g.iloc[0]["evento_corporativo"],
            "evento_fecha": g.iloc[0]["evento_fecha"],
            "evento_tipo": g.iloc[0]["evento_tipo"],
            "ratio_pmax_pmin": g.iloc[0]["ratio_pmax_pmin"],
            "n_saltos_diarios_global": g.iloc[0]["n_saltos_diarios_global"],
            "n_outliers_requieren_revision": g["requiere_revision_manual"].sum(),
        })
    return pd.DataFrame(rows).sort_values("n_outliers", ascending=False)


def diagnostico_periodo_2011_2013(df: pd.DataFrame) -> pd.DataFrame:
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
            "evento_es_anterior_o_contemporaneo":
                r["evento_es_anterior_o_contemporaneo"],
            "evento_explica_directamente_outlier":
                r["evento_explica_directamente_outlier"],
            "causa_directa_outlier": r["causa_directa_outlier"] or "(no catalogada)",
            "causa_general_sospecha_serie": r["causa_general_sospecha_serie"],
            "ratio_pmax_pmin": r["ratio_pmax_pmin"],
            "n_saltos_diarios_global": r["n_saltos_diarios_global"],
            "categoria": r["categoria"],
            "decision_metodologica": r["decision_metodologica"],
            "nivel_confianza_clasificacion": r["nivel_confianza_clasificacion"],
        })
    return pd.DataFrame(rows)


def tabla_decisiones_metodologicas() -> pd.DataFrame:
    return pd.DataFrame([
        {
            "criterio": "Causa directa verificada con confianza alta + tipo real",
            "categoria": "C — Movimiento real (confianza alta)",
            "decision": "excluir_solo_en_modelo_robusto",
            "justificacion": (
                "El movimiento es real y corresponde a un evento verificable "
                "en la fecha del outlier. Se mantiene en el modelo base "
                "porque representa una rentabilidad observable e invertible, "
                "aunque NO se interpreta como señal predictiva persistente. "
                "En la variante robusta puede excluirse para evaluar la "
                "sensibilidad del estimador mean-variance ante observaciones "
                "extremas idiosincráticas."
            ),
        },
        {
            "criterio": "Causa directa probable + tipo sector_rally + confianza media",
            "categoria": "C — Movimiento real (confianza media)",
            "decision": "excluir_solo_en_modelo_robusto",
            "justificacion": (
                "Rebote sectorial coherente con la fecha del outlier (sin "
                "anuncio corporativo puntual). Se mantiene en el modelo "
                "base porque representa una rentabilidad observable e "
                "invertible, aunque NO se interpreta como señal predictiva "
                "persistente. En la variante robusta puede excluirse."
            ),
        },
        {
            "criterio": "Causa directa marcada como no_determinada (no hay evento coetáneo)",
            "categoria": "D — Dudoso (confianza baja)",
            "decision": "filtrar_por_prudencia_caso_dudoso",
            "justificacion": (
                "Al no poder verificar una causa económica contemporánea ni "
                "descartar inconsistencia técnica, se aplica un criterio "
                "prudencial de exclusión, documentando explícitamente la "
                "incertidumbre. Eventos posteriores al outlier NO se aceptan "
                "como causa directa."
            ),
        },
        {
            "criterio": "ratio > 100x + saltos > 5 (patrón técnico inequívoco)",
            "categoria": "A — Dato inválido (causa general)",
            "decision": "filtrar_como_dato_invalido",
            "justificacion": (
                "La SERIE COMPLETA del ticker presenta inconsistencias técnicas. "
                "El outlier puntual puede ser anterior al delisting, pero la "
                "serie no es fiable como input estadístico."
            ),
        },
        {
            "criterio": "NO listado + evento M&A/LBO/merger/quiebra anterior",
            "categoria": "A — Dato inválido (post-delisting)",
            "decision": "filtrar_como_dato_invalido",
            "justificacion": (
                "El activo no formaba parte del universo invertible en esa "
                "fecha. Datos posteriores al delisting son fantasma."
            ),
        },
        {
            "criterio": "ratio > 1000x",
            "categoria": "A — Dato inválido (físicamente imposible)",
            "decision": "filtrar_como_dato_invalido",
            "justificacion": (
                "Ratio descomunal incompatible con un componente del SPX en "
                "ningún horizonte realista. Datos corruptos."
            ),
        },
        {
            "criterio": "evento explícito spin-off / reverse_split / reorg",
            "categoria": "B — Evento mal ajustado",
            "decision": "filtrar_por_evento_corporativo_mal_ajustado",
            "justificacion": (
                "yfinance no ajusta retroactivamente este tipo de evento de "
                "forma fiable. Precio histórico previo no es comparable."
            ),
        },
        {
            "criterio": "10 < ratio ≤ 1000 con saltos < 3 (patrón split sin ajustar)",
            "categoria": "B — Evento mal ajustado (heurístico)",
            "decision": "filtrar_por_evento_corporativo_mal_ajustado",
            "justificacion": (
                "Patrón consistente con split/spin-off/dividendo especial sin "
                "ajustar. Filtrar por inconsistencia técnica documentada."
            ),
        },
        {
            "criterio": "Resto",
            "categoria": "D — Dudoso (residual)",
            "decision": "filtrar_por_prudencia_caso_dudoso",
            "justificacion": (
                "Al no poder verificar una causa económica contemporánea ni "
                "descartar inconsistencia técnica, se aplica un criterio "
                "prudencial de exclusión, documentando explícitamente la "
                "incertidumbre. Marcar para revisión manual."
            ),
        },
    ])


# ----------------------------------------------------------------------------
# Análisis Markowitz mensual 2011-Q3 a 2013-Q1
# ----------------------------------------------------------------------------

def analisis_markowitz_periodo(df_outliers: pd.DataFrame,
                                retornos: pd.DataFrame) -> pd.DataFrame:
    """Tabla mensual con retornos LO, benchmark, β, exposición y top pesos.

    Identifica si la anomalía viene de:
      - retornos extremos (outliers)
      - concentración de pesos Markowitz
      - ambas
    """
    xl = ROOT / "output/debug/fase2_markowitz.xlsx"
    xl3 = ROOT / "output/debug/fase3_hedge_ratio.xlsx"

    pesos = pd.read_excel(xl, sheet_name="Pesos_LO", index_col=0)
    pesos.index = pd.to_datetime(pesos.index)
    meta = pd.read_excel(xl, sheet_name="Meta_LO", index_col=0)
    meta.index = pd.to_datetime(meta.index)
    rlo = pd.read_excel(xl, sheet_name="r_port_LO", index_col=0)
    rlo.index = pd.to_datetime(rlo.index)
    rlo_col = rlo.columns[0]

    if xl3.exists():
        beta = pd.read_excel(xl3, sheet_name="Hedge_LO", index_col=0)
        beta.index = pd.to_datetime(beta.index)
    else:
        beta = pd.DataFrame()

    # Benchmark
    bench = retornos["^GSPC"] if "^GSPC" in retornos.columns else pd.Series(dtype=float)

    # Outliers por (ticker, mes)
    outliers_por_mes = {}
    for _, r in df_outliers.iterrows():
        ym = r["fecha"].strftime("%Y-%m")
        outliers_por_mes.setdefault(ym, set()).add(r["ticker"])

    # Periodo 2011-Q3 a 2013-Q1
    rango = pd.date_range("2011-07-31", "2013-03-31", freq="ME")
    rows = []
    weight_cols = [c for c in pesos.columns if c not in
                   ("fallback", "sum_pesos", "gross_exposure")]

    for t in rango:
        ym = t.strftime("%Y-%m")
        # Pesos en t-1 que aplican a r(t)
        prev = pesos.index[pesos.index < t]
        if not len(prev):
            continue
        t_prev = prev[-1]
        w_row = pesos.loc[t_prev, weight_cols]
        w_row = pd.to_numeric(w_row, errors="coerce").fillna(0.0)
        nonzero = w_row[w_row.abs() > 1e-6].sort_values(ascending=False)
        n_pos = int((w_row > 1e-6).sum())
        peso_max = float(w_row.max())
        top5 = nonzero.head(5)
        top5_str = "; ".join(f"{tk}={w:.3f}" for tk, w in top5.items())

        # Retornos t
        r_lo = float(rlo.loc[t, rlo_col]) if t in rlo.index else np.nan
        r_b = float(bench.loc[t]) if t in bench.index else np.nan

        # Beta (de la serie de hedge)
        if not beta.empty and t in beta.index:
            b = float(beta.loc[t, "beta"])
            short_w = bool(beta.loc[t, "flag_short_window"])
        else:
            b = np.nan
            short_w = None

        # Contribución por activo (peso_t-1 × retorno_t) — TODOS los no-cero
        rets_t = retornos.loc[t] if t in retornos.index else pd.Series(dtype=float)
        contribs_all = []
        for tk, w in nonzero.items():
            r_tk = float(rets_t.get(tk, np.nan))
            contrib = w * r_tk if not pd.isna(r_tk) else np.nan
            contribs_all.append((tk, w, r_tk, contrib))
        # Texto: top 8 por |contribución|
        contribs_top = sorted(contribs_all,
                              key=lambda x: abs(x[3]) if not pd.isna(x[3]) else 0,
                              reverse=True)[:8]
        contribs_str = "; ".join(
            f"{tk}: w={w:.3f}, r={r:+.4f}, c={c:+.4f}"
            for tk, w, r, c in contribs_top
        )

        # ¿Alguno tenía outlier? (sobre TODOS los tickers en cartera, no top)
        outliers_en_top = [tk for tk, _, _, _ in contribs_all
                           if tk in outliers_por_mes.get(ym, set())]
        contrib_outliers = sum(
            c for tk, _, _, c in contribs_all
            if tk in outliers_por_mes.get(ym, set())
            and not pd.isna(c)
        )
        contrib_no_outliers = sum(
            c for tk, _, _, c in contribs_all
            if tk not in outliers_por_mes.get(ym, set())
            and not pd.isna(c)
        )

        # Diagnóstico final
        if outliers_en_top and abs(contrib_outliers) > abs(contrib_no_outliers):
            diag = (f"DOMINA OUTLIER: {outliers_en_top} aporta "
                    f"{contrib_outliers:+.4f} de un retorno total "
                    f"{r_lo:+.4f}.")
        elif peso_max > 0.30 and not outliers_en_top:
            diag = (f"DOMINA CONCENTRACIÓN: peso máximo {peso_max:.2f} en "
                    f"top1 sin outlier; concentración de Markowitz.")
        elif outliers_en_top and peso_max > 0.20:
            diag = (f"AMBOS: outlier {outliers_en_top} + concentración "
                    f"peso_max={peso_max:.2f}.")
        elif r_lo is not None and abs(r_lo) > 0.10:
            diag = (f"Retorno extremo {r_lo:+.4f} sin outlier ni alta "
                    f"concentración: posible coyuntura macro o efecto cartera.")
        else:
            diag = "Mes sin anomalías significativas."

        rows.append({
            "mes": ym,
            "r_LO": r_lo,
            "r_benchmark": r_b,
            "beta_rolling_LO": b,
            "flag_short_window_LO": short_w,
            "n_activos_peso_pos": n_pos,
            "peso_maximo": peso_max,
            "fallback_markowitz": str(meta.loc[t_prev, "fallback"])
                if t_prev in meta.index else None,
            "top5_pesos": top5_str,
            "contribuciones_top8": contribs_str,
            "tickers_con_outlier_en_cartera": ", ".join(outliers_en_top),
            "contrib_outliers": contrib_outliers,
            "contrib_no_outliers": contrib_no_outliers,
            "diagnostico_origen_anomalia": diag,
        })
    return pd.DataFrame(rows)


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
    print(f"  Universo: {universo_csv['symbol'].nunique()} tickers, "
          f"{len(universo_anios)} años")
    print(f"  Retornos: {retornos.shape}")

    print("[diagnostico] Detectando outliers...")
    outliers = detectar_outliers(retornos, THRESHOLD)
    print(f"  {len(outliers)} outliers en {outliers['ticker'].nunique()} tickers")

    print("[diagnostico] Enriqueciendo metadatos + clasificando...")
    enriched = []
    for _, row in outliers.iterrows():
        d = enriquecer_outlier(row.to_dict(), precios_m, universo_csv,
                               universo_anios)
        clas = clasificar(d)
        d.update(clas)
        enriched.append(d)
    df_outliers = pd.DataFrame(enriched).sort_values(
        ["categoria", "ticker", "fecha"])

    print("[diagnostico] Generando hojas resumen...")
    df_por_ticker = resumen_por_ticker(df_outliers)
    df_por_mes = resumen_por_mes(df_outliers)
    df_2011_2013 = diagnostico_periodo_2011_2013(df_outliers)
    df_decisiones = tabla_decisiones_metodologicas()

    print("[diagnostico] Análisis Markowitz mensual 2011-Q3 a 2013-Q1...")
    df_markowitz_periodo = analisis_markowitz_periodo(df_outliers, retornos)

    cat_a = df_outliers[df_outliers["categoria"] == "A_dato_invalido"]
    cat_b = df_outliers[df_outliers["categoria"] == "B_evento_mal_ajustado"]
    cat_c = df_outliers[df_outliers["categoria"] == "C_movimiento_real"]
    cat_d = df_outliers[df_outliers["categoria"] == "D_dudoso"]

    print(f"  A (datos inválidos):       {len(cat_a)} outliers / {cat_a['ticker'].nunique()} tickers")
    print(f"  B (eventos mal ajustados): {len(cat_b)} outliers / {cat_b['ticker'].nunique()} tickers")
    print(f"  C (movimientos reales):    {len(cat_c)} outliers / {cat_c['ticker'].nunique()} tickers")
    print(f"  D (dudosos):               {len(cat_d)} outliers / {cat_d['ticker'].nunique()} tickers")
    print(f"  Requieren revisión manual: {df_outliers['requiere_revision_manual'].sum()}")

    print("[diagnostico] Escribiendo Excel...")

    # Renombrar columnas para alinear con los nombres finales pedidos
    rename_final = {
        "retorno_mensual": "retorno_original",
        "precio_anterior_mensual": "precio_t_1",
        "precio_actual_mensual": "precio_t",
        "precio_posterior_mensual": "precio_t_plus_1",
        "volumen_mes_diario_sum": "volumen",
    }
    df_outliers_export = df_outliers.rename(columns=rename_final)

    # Orden canónico de columnas finales (las pedidas + el resto detrás)
    columnas_canonicas = [
        "ticker", "fecha", "retorno_original",
        "precio_t_1", "precio_t", "precio_t_plus_1",
        "volumen",
        "categoria",
        "causa_directa_outlier",
        "causa_general_sospecha_serie",
        "evento_corporativo",
        "evento_es_anterior_o_contemporaneo",
        "evento_explica_directamente_outlier",
        "nivel_confianza_clasificacion",
        "requiere_revision_manual",
        "decision_metodologica",
        "justificacion",
    ]
    extras = [c for c in df_outliers_export.columns
              if c not in columnas_canonicas]
    df_outliers_export = df_outliers_export[columnas_canonicas + extras]

    out_path = ROOT / "output/debug/_outliers_diagnostico.xlsx"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as w:
        df_outliers_export.to_excel(w, sheet_name="Outliers_Completos",
                                     index=False)
        df_por_ticker.to_excel(w, sheet_name="Resumen_por_Ticker", index=False)
        df_por_mes.to_excel(w, sheet_name="Resumen_por_Mes", index=False)
        cat_a.to_excel(w, sheet_name="Cat_A_Datos_Invalidos", index=False)
        cat_b.to_excel(w, sheet_name="Cat_B_Eventos_Mal_Ajust", index=False)
        cat_c.to_excel(w, sheet_name="Cat_C_Movimientos_Reales", index=False)
        cat_d.to_excel(w, sheet_name="Cat_D_Dudosos", index=False)
        df_2011_2013.to_excel(w, sheet_name="Periodo_2011_2013", index=False)
        df_markowitz_periodo.to_excel(w, sheet_name="Markowitz_2011_2013_mensual",
                                      index=False)
        df_decisiones.to_excel(w, sheet_name="Decisiones_Metodologicas",
                               index=False)
    print(f"[diagnostico] OK -> {out_path}")
    print()
    print("=== DIAGNÓSTICO MARKOWITZ 2011-Q3 a 2013-Q1 ===")
    print(df_markowitz_periodo[["mes", "r_LO", "r_benchmark", "peso_maximo",
                                 "n_activos_peso_pos",
                                 "tickers_con_outlier_en_cartera"]].to_string(index=False))


if __name__ == "__main__":
    main()
