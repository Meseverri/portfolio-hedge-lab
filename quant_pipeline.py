"""
quant_pipeline.py
=================
Pipeline de backtesting Markowitz + BSM hedge en un solo fichero.

Reescritura completa siguiendo las especificaciones del proyecto TFG_V2:
  - NO-FORWARD-LOOKING estricto (datos solo hasta t en cada decisión).
  - Configuración única en config.json.
  - Logging estructurado por fase y a fichero pipeline.log.
  - 9 series finales: Benchmark, LO, LS, LO_PP, LS_PP, LO_CC, LS_CC, LO_Col, LS_Col.
  - Sizing de opciones gobernado por el signo de la beta rolling 36m.

La lógica numérica se inspira en src/markowitz.py, src/rolling_markowitz.py,
src/option_pricing.py y src/option_hedge.py, pero el script no importa
ningún módulo del proyecto: es totalmente autocontenido.
"""

from __future__ import annotations

import io
import json
import logging
import math
import os
import sys
import time
import warnings
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
from scipy.optimize import minimize
from scipy.stats import norm

VERSION = "1.0.0"
CONFIG_PATH = "config.json"
INITIAL_CAPITAL = 1_000_000.0

# ----------------------------------------------------------------------------
# Logging
# ----------------------------------------------------------------------------

logger = logging.getLogger("quant_pipeline")


def setup_logging(cfg: Dict[str, Any]) -> None:
    """Configura logger con StreamHandler (stdout) y FileHandler (pipeline.log)."""
    log_path = Path(cfg["data"]["log_file"])
    log_path.parent.mkdir(parents=True, exist_ok=True)

    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    fmt_console = logging.Formatter("%(message)s")
    fmt_file = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s",
                                 datefmt="%Y-%m-%dT%H:%M:%S")

    sh = logging.StreamHandler(sys.stdout)
    sh.setFormatter(fmt_console)
    sh.setLevel(logging.INFO)
    logger.addHandler(sh)

    fh = logging.FileHandler(log_path, mode="a", encoding="utf-8")
    fh.setFormatter(fmt_file)
    fh.setLevel(logging.INFO)
    logger.addHandler(fh)

    logger.propagate = False


def log_phase_start(phase: str, name: str) -> float:
    logger.info(f"[FASE {phase} | {name}] Iniciando...")
    return time.perf_counter()


def log_phase_end(phase: str, name: str, t0: float) -> None:
    elapsed = time.perf_counter() - t0
    logger.info(f"[FASE {phase} | {name}] ✓ Completado en {elapsed:.1f}s")


# ----------------------------------------------------------------------------
# Configuración
# ----------------------------------------------------------------------------


def _load_dotenv_files(paths: List[str] = (".env", "src/.env")) -> None:
    """Lee KEY=VALUE de los .env indicados y los inyecta en os.environ.

    No sobrescribe variables ya definidas en el entorno.
    """
    for p in paths:
        path = Path(p)
        if not path.exists():
            continue
        try:
            for raw in path.read_text(encoding="utf-8").splitlines():
                line = raw.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                if line.lower().startswith("export "):
                    line = line[7:].lstrip()
                key, _, value = line.partition("=")
                key = key.strip()
                value = value.strip().strip('"').strip("'")
                if key and key not in os.environ:
                    os.environ[key] = value
        except Exception:
            # un .env mal formado no debe romper el pipeline
            continue


def load_config() -> Dict[str, Any]:
    """Carga config.json y resuelve end_date='today'."""
    _load_dotenv_files()
    cfg_path = Path(CONFIG_PATH)
    if not cfg_path.exists():
        raise FileNotFoundError(f"No se encuentra {CONFIG_PATH} en {cfg_path.resolve()}")
    with open(cfg_path, encoding="utf-8") as f:
        cfg = json.load(f)
    if str(cfg.get("end_date", "")).strip().lower() in ("today", ""):
        cfg["end_date"] = datetime.now().strftime("%Y-%m-%d")
    return cfg


def ensure_dirs(cfg: Dict[str, Any]) -> None:
    """Crea data/raw, data/metadata, logs/, output/ y output/debug/."""
    Path(cfg["data"]["raw_dir"]).mkdir(parents=True, exist_ok=True)
    Path(cfg["data"]["metadata_dir"]).mkdir(parents=True, exist_ok=True)
    Path(cfg["data"]["log_file"]).parent.mkdir(parents=True, exist_ok=True)
    Path(cfg["data"]["missing_log"]).parent.mkdir(parents=True, exist_ok=True)
    Path(cfg["output"]["excel_file"]).parent.mkdir(parents=True, exist_ok=True)
    _debug_dir(cfg).mkdir(parents=True, exist_ok=True)


def _debug_dir(cfg: Dict[str, Any]) -> Path:
    """Directorio para Excels intermedios de debug por fase."""
    return Path(cfg["output"]["excel_file"]).parent / "debug"


def dump_phase_excel(cfg: Dict[str, Any], filename: str,
                     sheets: Dict[str, pd.DataFrame]) -> None:
    """Escribe un Excel intermedio en output/debug/{filename}.

    Cada par (sheet_name, df) se escribe como hoja. Si un df está vacío
    o es None, se omite con un warning. Nombres de hoja se truncan a 31
    caracteres (límite de Excel).
    """
    path = _debug_dir(cfg) / filename
    try:
        with pd.ExcelWriter(path, engine="openpyxl") as writer:
            for sheet, df in sheets.items():
                if df is None:
                    logger.warning(f"[DEBUG XLSX] {filename}: hoja '{sheet}' "
                                   "es None, se omite.")
                    continue
                if isinstance(df, pd.Series):
                    df = df.to_frame()
                if df.empty:
                    logger.warning(f"[DEBUG XLSX] {filename}: hoja '{sheet}' "
                                   "vacía, se omite.")
                    continue
                df.to_excel(writer, sheet_name=str(sheet)[:31])
        logger.info(f"[DEBUG XLSX] escrito {path} ({len(sheets)} hojas)")
    except Exception as exc:
        logger.warning(f"[DEBUG XLSX] error escribiendo {path}: {exc}")


# ----------------------------------------------------------------------------
# FASE 0 — Carga de datos
# ----------------------------------------------------------------------------


def load_universe(cfg: Dict[str, Any]) -> Dict[int, List[str]]:
    """Lee sp500_jan1_2010_2026_combined.csv → {año: [symbols]}."""
    path = Path(cfg["data"]["universe_file"])
    if not path.exists():
        raise FileNotFoundError(f"Universe file no encontrado: {path}")
    df = pd.read_csv(path)
    required = {"date", "symbol", "name", "region", "assetClass", "currency"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"universe_file le faltan columnas: {missing}")
    df = df.dropna(subset=["date", "symbol"]).copy()
    df["date"] = pd.to_datetime(df["date"], errors="coerce")
    df = df.dropna(subset=["date"])
    df["year"] = df["date"].dt.year.astype(int)
    df["symbol"] = df["symbol"].astype(str).str.strip()
    universe_map: Dict[int, List[str]] = {}
    for year, group in df.groupby("year"):
        symbols = sorted({s for s in group["symbol"].tolist() if s})
        universe_map[int(year)] = symbols
    logger.info(f"[FASE 0 | universo] Snapshots cargados: "
                f"{min(universe_map)}–{max(universe_map)}, "
                f"{len(set().union(*universe_map.values()))} tickers únicos.")
    return universe_map


def _missing_log_append(cfg: Dict[str, Any], ticker: str, motivo: str) -> None:
    line = f"{datetime.now().isoformat(timespec='seconds')} | {ticker} | {motivo}\n"
    with open(cfg["data"]["missing_log"], "a", encoding="utf-8") as f:
        f.write(line)
    logger.warning(f"Ticker {ticker} no disponible: {motivo}")


def _require_yfinance():
    """Importa yfinance una sola vez. Si falta, aborta con instrucción clara."""
    try:
        import yfinance as yf  # noqa: F401
    except ImportError as exc:
        msg = ("yfinance no está instalado en este intérprete. "
               "Ejecuta:  pip install yfinance pyarrow")
        logger.error(msg)
        raise RuntimeError(msg) from exc
    return yf


def _yf_download_one(ticker: str, start: str, end: str,
                     interval: str = "1d") -> pd.DataFrame:
    """Wrapper aislado de yfinance.download para un único ticker."""
    yf = _require_yfinance()
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        df = yf.download(
            ticker,
            start=start,
            end=end,
            interval=interval,
            auto_adjust=True,
            progress=False,
            threads=False,
        )
    if df is None or df.empty:
        return pd.DataFrame()
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = df.columns.get_level_values(0)
    df = df.reset_index()
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"]).dt.tz_localize(None)
    return df


def _ticker_parquet_path(cfg: Dict[str, Any], ticker: str) -> Path:
    safe = ticker.replace("/", "_")
    return Path(cfg["data"]["raw_dir"]) / f"{safe}.parquet"


def _read_ticker_parquet(path: Path) -> pd.Series:
    """Lee parquet → Series con DatetimeIndex y close ajustado."""
    df = pd.read_parquet(path)
    if df.empty:
        return pd.Series(dtype=float)
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"])
        df = df.set_index("Date").sort_index()
    elif df.index.name in ("Date", "date") or isinstance(df.index, pd.DatetimeIndex):
        df.index = pd.to_datetime(df.index)
        df = df.sort_index()
    col = "Close" if "Close" in df.columns else (
        "close" if "close" in df.columns else None
    )
    if col is None:
        return pd.Series(dtype=float)
    s = df[col].dropna()
    s.name = None
    return s


def fetch_prices(cfg: Dict[str, Any],
                 tickers: List[str]) -> Dict[str, pd.Series]:
    """Descarga (cache-first) precios diarios ajustados para una lista de tickers.

    Devuelve dict {ticker: Series(diaria de close ajustado)}.
    Tickers que fallan se loggean en missing_tickers.txt y se excluyen.
    Si cfg["_skip_downloads"] = True, sólo lee caché (no contacta yfinance).
    """
    # [NO-FL: descargamos todo el histórico, pero cada uso posterior corta a t]
    skip = bool(cfg.get("_skip_downloads", False))
    if not skip:
        _require_yfinance()
    start = cfg["start_date"]
    end = cfg["end_date"]
    out: Dict[str, pd.Series] = {}
    n_ok = 0
    n_fail = 0
    n_cached = 0
    failed: List[str] = []
    total = len(tickers)
    for i, t in enumerate(tickers, 1):
        if i % 25 == 0 or i == total:
            logger.info(f"[FASE 0 | precios] {t} ({i}/{total}) — "
                        f"ok={n_ok} fail={n_fail} cached_only={n_cached}")
        path = _ticker_parquet_path(cfg, t)
        try:
            if path.exists():
                s = _read_ticker_parquet(path)
                if not s.empty:
                    out[t] = s
                    n_ok += 1
                    if skip:
                        n_cached += 1
                    continue
            if skip:
                _missing_log_append(cfg, t, "skip_downloads:no_cache")
                n_fail += 1
                failed.append(t)
                continue
            df = _yf_download_one(t, start, end, interval="1d")
            if df.empty or "Close" not in df.columns:
                _missing_log_append(cfg, t, "yfinance_empty")
                n_fail += 1
                failed.append(t)
                continue
            df.to_parquet(path, index=False)
            s = _read_ticker_parquet(path)
            if s.empty:
                _missing_log_append(cfg, t, "parquet_empty_after_save")
                n_fail += 1
                failed.append(t)
                continue
            out[t] = s
            n_ok += 1
        except Exception as exc:  # provider/network errors
            _missing_log_append(cfg, t, f"exception:{type(exc).__name__}:{exc}")
            n_fail += 1
            failed.append(t)
    logger.info(f"[FASE 0] {n_ok} tickers cargados, {n_fail} fallidos"
                + (f" (modo cache-only)." if skip else "."))
    return out


def fetch_vix(cfg: Dict[str, Any]) -> pd.Series:
    """Descarga ^VIX diario y resamplea a mensual (close del último día).

    Si cfg["_skip_downloads"] = True, sólo lee caché.
    """
    start = cfg["start_date"]
    end = cfg["end_date"]
    skip = bool(cfg.get("_skip_downloads", False))
    path = _ticker_parquet_path(cfg, "^VIX")
    s_daily = pd.Series(dtype=float)
    if path.exists():
        s_daily = _read_ticker_parquet(path)
    if s_daily.empty:
        if skip:
            raise RuntimeError(
                f"VIX caché ausente o vacía en {path} y --skip-downloads activo. "
                "Ejecuta sin --skip-downloads al menos una vez para inicializar."
            )
        try:
            df = _yf_download_one("^VIX", start, end, interval="1d")
            if df.empty or "Close" not in df.columns:
                raise RuntimeError("VIX no disponible (yfinance vacío)")
            df.to_parquet(path, index=False)
            s_daily = _read_ticker_parquet(path)
        except Exception as exc:
            logger.error(f"VIX no disponible; abortando: {exc}")
            raise RuntimeError(
                "VIX no disponible; no se puede calcular BSM sin volatilidad."
            ) from exc
    if s_daily.empty:
        raise RuntimeError(
            "VIX no disponible; no se puede calcular BSM sin volatilidad."
        )
    monthly = s_daily.resample("ME").last().dropna() / 100.0  # σ anualizada
    monthly.name = "vix"
    return monthly


def _fred_fetch_observations(series_id: str, start: str, end: str
                             ) -> Optional[pd.DataFrame]:
    """Llama a la API de FRED y devuelve DataFrame(date, value).

    Devuelve None si no hay API key o si la red falla.
    """
    api_key = (os.environ.get("FRED_API_KEY") or "").strip()
    if not api_key:
        logger.warning(
            "FRED_API_KEY no definido en entorno; se intentará la caché parquet."
        )
        return None
    try:
        import requests
        url = "https://api.stlouisfed.org/fred/series/observations"
        params = {
            "series_id": series_id,
            "api_key": api_key,
            "file_type": "json",
            "observation_start": start,
            "observation_end": end,
        }
        resp = requests.get(url, params=params, timeout=60)
        if resp.status_code >= 400:
            logger.warning(f"FRED HTTP {resp.status_code}: usando caché.")
            return None
        payload = resp.json()
        if "observations" not in payload:
            logger.warning(f"FRED sin observaciones: {payload}")
            return None
        rows = []
        for obs in payload["observations"]:
            v = obs.get("value")
            if v in (".", "", None):
                continue
            try:
                rows.append({
                    "date": pd.to_datetime(obs["date"]),
                    "value": float(v),
                })
            except (TypeError, ValueError):
                continue
        if not rows:
            return None
        return pd.DataFrame(rows).sort_values("date").reset_index(drop=True)
    except Exception as exc:
        logger.warning(f"FRED descarga falló ({type(exc).__name__}: {exc}); "
                       f"se usará caché parquet.")
        return None


def fetch_fred_rate(cfg: Dict[str, Any]) -> pd.DataFrame:
    """Descarga (o lee de caché) FRED DGS1MO y devuelve serie mensual.

    Salida: DataFrame con índice mensual ME y columnas:
      - rf_pct: tasa anual % (último valor del mes, ffill cuando proceda)
      - rf_cont_monthly: ln(1 + rf_pct/100) / 12
      - rf_cont_annual: rf_cont_monthly * 12
      - source: "FRED" o "ffill:{fecha_origen}"
    """
    series_id = cfg["risk_free"]["series"]
    start = cfg["start_date"]
    end = cfg["end_date"]
    skip = bool(cfg.get("_skip_downloads", False))
    cache_path = Path(cfg["data"]["raw_dir"]) / f"{series_id}.parquet"

    fresh = None if skip else _fred_fetch_observations(series_id, start, end)
    if fresh is not None and not fresh.empty:
        fresh.to_parquet(cache_path, index=False)
        logger.info(f"[FASE 0 | FRED] {series_id}: descarga OK "
                    f"({len(fresh)} observaciones, cache actualizada).")
        df = fresh
    else:
        if not cache_path.exists():
            raise RuntimeError(
                f"FRED {series_id} no disponible y no hay caché en {cache_path}. "
                + ("Desactiva --skip-downloads y ejecuta una vez para inicializar."
                   if skip else
                   "Define FRED_API_KEY y vuelve a ejecutar para inicializar la caché.")
            )
        df = pd.read_parquet(cache_path)
        df["date"] = pd.to_datetime(df["date"])
        if skip:
            logger.info(f"[FASE 0 | FRED] modo --skip-downloads: caché parquet "
                        f"({len(df)} obs).")
        else:
            logger.warning(f"[FASE 0 | FRED] usando caché parquet ({len(df)} obs).")

    # Mensualizar: último valor de cada mes
    s = df.set_index("date")["value"].sort_index()
    monthly_pct = s.resample("ME").last()

    # Origen real (sin ffill) por mes
    origen = monthly_pct.copy()
    full_idx = pd.date_range(monthly_pct.index.min(),
                             pd.to_datetime(end), freq="ME")
    monthly_pct = monthly_pct.reindex(full_idx)
    last_real = None
    last_real_date = None
    sources = []
    for d, v in monthly_pct.items():
        if pd.notna(v):
            last_real = v
            last_real_date = d
            sources.append("FRED")
        else:
            if last_real is None:
                sources.append("FRED")
            else:
                logger.warning(
                    f"rf ffill: mes={d.strftime('%Y-%m')}, "
                    f"usando valor de {last_real_date.strftime('%Y-%m-%d')}"
                    f"={last_real:.6f}"
                )
                sources.append(f"ffill:{last_real_date.strftime('%Y-%m-%d')}")
    monthly_pct = monthly_pct.ffill()
    if monthly_pct.isna().any():
        # No tenemos ningún dato real al inicio: forzar bfill como último recurso
        # registrando claramente.
        first_valid = monthly_pct.first_valid_index()
        if first_valid is not None:
            monthly_pct = monthly_pct.bfill()
            logger.warning(
                f"rf bfill aplicado al inicio hasta {first_valid.strftime('%Y-%m-%d')}"
            )

    rf_cont_monthly = np.log1p(monthly_pct.astype(float) / 100.0) / 12.0
    rf_cont_annual = rf_cont_monthly * 12.0
    out = pd.DataFrame({
        "rf_pct": monthly_pct,
        "rf_cont_monthly": rf_cont_monthly,
        "rf_cont_annual": rf_cont_annual,
        "source": sources[: len(monthly_pct)],
    })
    return out


def load_dividend_yield(cfg: Dict[str, Any],
                        monthly_bench_px: pd.Series) -> pd.DataFrame:
    """Calcula trailing-12m yield del SPX si existe el fichero local.

    Salida: DataFrame con índice mensual ME y columnas:
      - q: dividend yield (decimal)
      - q_source: "file" | "zero"
    """
    path = Path(cfg["data"]["spx_dividends_file"])
    idx = monthly_bench_px.index
    if path.exists():
        try:
            df = pd.read_csv(path)
            # Identificar columna de fecha y dividendo
            date_col = None
            div_col = None
            for c in df.columns:
                lc = c.lower()
                if date_col is None and lc in ("date", "fecha", "month"):
                    date_col = c
                if div_col is None and lc in ("dividend", "dividendo",
                                              "value", "amount", "div"):
                    div_col = c
            if date_col is None or div_col is None:
                raise ValueError(
                    f"No se identifican columnas date/dividend en {path}: "
                    f"{list(df.columns)}"
                )
            df[date_col] = pd.to_datetime(df[date_col], errors="coerce")
            df = df.dropna(subset=[date_col, div_col]).copy()
            df = df.sort_values(date_col).set_index(date_col)
            div_monthly = df[div_col].astype(float).resample("ME").sum()
            full_idx = pd.date_range(div_monthly.index.min(),
                                     idx.max(), freq="ME")
            div_monthly = div_monthly.reindex(full_idx).fillna(0.0)
            trailing_12m = div_monthly.rolling(12, min_periods=1).sum()
            q = trailing_12m.reindex(idx) / monthly_bench_px.reindex(idx)
            q = q.fillna(0.0)
            logger.info("[FASE 0 | dividend yield] usando fichero local "
                        f"({path.name}).")
            return pd.DataFrame({
                "q": q,
                "q_source": ["file"] * len(idx),
            }, index=idx)
        except Exception as exc:
            logger.warning(f"Error leyendo {path}: {exc}; q=0.0")
    else:
        logger.info("[FASE 0 | dividend yield] fichero no encontrado. q=0.0")
    return pd.DataFrame({
        "q": np.zeros(len(idx)),
        "q_source": ["zero"] * len(idx),
    }, index=idx)


# ----------------------------------------------------------------------------
# FASE 1 — Mensualización y retornos
# ----------------------------------------------------------------------------


def resample_monthly(prices_dict: Dict[str, pd.Series]) -> pd.DataFrame:
    """Convierte dict de series diarias en DataFrame mensual ME aligned."""
    frames = {}
    for tk, s in prices_dict.items():
        if s.empty:
            continue
        m = s.resample("ME").last()
        frames[tk] = m
    if not frames:
        raise ValueError("resample_monthly: no hay series de precios válidas.")
    df = pd.DataFrame(frames).sort_index()
    return df


def compute_returns(monthly_px: pd.DataFrame) -> pd.DataFrame:
    """pct_change mensual, sin fill_method, eliminando primera fila vacía."""
    return monthly_px.pct_change(fill_method=None)


# ----------------------------------------------------------------------------
# Filtro de outliers (Fase 1, post-compute_returns)
#
# Lee la columna `decision_metodologica` del Excel de diagnóstico generado
# por scripts/diagnostico_outliers.py y aplica las decisiones según el modo.
#
# Reglas:
#   - default interno (clave ausente en config.json): "none" — no filtra.
#   - "none":   no filtra nada; reproduce resultados originales.
#   - "base":   filtra A + B + D (mantiene Cat C: movimientos reales).
#   - "robust": filtra A + B + C + D (sensibilidad).
#
# Cat C usa la decisión `excluir_solo_en_modelo_robusto`.
# ----------------------------------------------------------------------------

DECISIONES_BASE = frozenset({
    "filtrar_como_dato_invalido",
    "filtrar_por_evento_corporativo_mal_ajustado",
    "filtrar_por_prudencia_caso_dudoso",
})
DECISIONES_ROBUST = DECISIONES_BASE | frozenset({
    "excluir_solo_en_modelo_robusto",
})


def apply_outlier_filter(monthly_returns: pd.DataFrame,
                         cfg: Dict[str, Any]
                         ) -> Tuple[pd.DataFrame, pd.DataFrame]:
    """Aplica filtro de outliers según `decision_metodologica` del Excel.

    Devuelve:
      - filtered_returns: copia de monthly_returns con NaN en outliers filtrados.
      - audit_df: tabla de auditoría del run (ticker, fecha, retorno_original,
        categoria, decision_metodologica, modo_filtro, accion_aplicada,
        justificacion).

    NO modifica monthly_returns in-place.
    """
    # Default interno seguro: "none" (no filtra) si la clave no existe.
    mode = str(cfg["data"].get("outlier_filter_mode", "none")).strip().lower()
    if mode not in ("none", "base", "robust"):
        raise ValueError(
            f"outlier_filter_mode inválido: {mode!r}. "
            f"Valores permitidos: 'none', 'base', 'robust'."
        )

    # Copia defensiva — nunca mutar el input.
    filtered_returns = monthly_returns.copy()
    audit_rows: List[Dict[str, Any]] = []

    if mode == "none":
        logger.info(
            "[FASE 1 | filtro] outlier_filter_mode=none → "
            "sin filtro (resultados originales)."
        )
        return filtered_returns, pd.DataFrame(audit_rows)

    diag_path = Path(cfg["data"].get(
        "outlier_diagnostic_file",
        "output/debug/_outliers_diagnostico.xlsx",
    ))
    if not diag_path.exists():
        raise RuntimeError(
            f"outlier_filter_mode={mode!r} requiere {diag_path}, pero no existe. "
            "Ejecuta primero: python scripts/diagnostico_outliers.py"
        )

    df_diag = pd.read_excel(diag_path, sheet_name="Outliers_Completos")
    df_diag["fecha"] = pd.to_datetime(df_diag["fecha"])

    # Sets según modo
    if mode == "base":
        decisiones_a_filtrar = DECISIONES_BASE
    else:  # robust
        decisiones_a_filtrar = DECISIONES_ROBUST

    a_filtrar = df_diag[df_diag["decision_metodologica"].isin(decisiones_a_filtrar)]

    # ---- Alineación por periodo mensual (no por timestamp exacto) ----
    # El Excel puede guardar fecha como inicio o fin de mes; el DataFrame de
    # retornos viene de resample("ME").last() → siempre fin de mes. Para evitar
    # mismatches, comparamos por (ticker, año-mes).
    returns_periods = filtered_returns.index.to_period("M")
    period_to_idx: Dict[pd.Period, pd.Timestamp] = {}
    for ts, per in zip(filtered_returns.index, returns_periods):
        period_to_idx[per] = ts

    n_filtrados = 0
    n_no_match = 0
    n_por_categoria: Dict[str, int] = {}

    for _, r in a_filtrar.iterrows():
        ticker = str(r["ticker"])
        fecha = pd.to_datetime(r["fecha"])
        per = fecha.to_period("M")
        cat = str(r.get("categoria", ""))
        dec = str(r["decision_metodologica"])
        retorno_original = (r.get("retorno_original")
                            if "retorno_original" in r.index
                            else r.get("retorno_mensual"))
        justificacion = str(r.get("justificacion", ""))

        # ¿El ticker existe? ¿El periodo está en el índice?
        target_ts = period_to_idx.get(per)
        if (target_ts is None or
                ticker not in filtered_returns.columns):
            n_no_match += 1
            logger.warning(
                f"[FASE 1 | filtro | warning] Outlier no encontrado en "
                f"monthly_returns: {ticker} {per} decisión={dec}"
            )
            audit_rows.append({
                "ticker": ticker,
                "fecha": fecha,
                "retorno_original": retorno_original,
                "categoria": cat,
                "decision_metodologica": dec,
                "modo_filtro": mode,
                "accion_aplicada": "no_encontrado_en_retornos",
                "justificacion": justificacion,
            })
            continue

        old_value = filtered_returns.loc[target_ts, ticker]
        filtered_returns.loc[target_ts, ticker] = np.nan
        n_filtrados += 1
        n_por_categoria[cat] = n_por_categoria.get(cat, 0) + 1

        # Mensaje contextualizado: si Cat C en robust, aclarar que NO es error
        if cat == "C_movimiento_real" and mode == "robust":
            extra = " [análisis de sensibilidad: NO es error de datos]"
        else:
            extra = ""

        logger.info(
            f"[FASE 1 | filtro] {ticker} {target_ts.strftime('%Y-%m')}: "
            f"r={float(old_value):+.4f} → NaN "
            f"(cat={cat}, dec={dec}){extra}"
        )
        audit_rows.append({
            "ticker": ticker,
            "fecha": target_ts,
            "retorno_original": float(old_value)
                if pd.notna(old_value) else None,
            "categoria": cat,
            "decision_metodologica": dec,
            "modo_filtro": mode,
            "accion_aplicada": "retorno_a_NaN",
            "justificacion": justificacion,
        })

    # ---- Resumen runtime ----
    n_cat_c_total = (df_diag["decision_metodologica"]
                     == "excluir_solo_en_modelo_robusto").sum()
    if mode == "base":
        n_cat_c_preservados = int(n_cat_c_total)
        n_cat_c_excluidos = 0
    else:  # robust
        n_cat_c_preservados = 0
        n_cat_c_excluidos = int(n_por_categoria.get("C_movimiento_real", 0))

    logger.info(f"[FASE 1 | filtro] modo={mode}")
    logger.info(f"[FASE 1 | filtro] total filtrados: {n_filtrados}")
    for cat, n in sorted(n_por_categoria.items()):
        logger.info(f"[FASE 1 | filtro]   {cat}: {n}")
    logger.info(
        f"[FASE 1 | filtro] Cat C preservados (modo base): {n_cat_c_preservados}"
    )
    logger.info(
        f"[FASE 1 | filtro] Cat C excluidos (modo robust): {n_cat_c_excluidos}"
    )
    if n_no_match:
        logger.warning(
            f"[FASE 1 | filtro] {n_no_match} fila(s) del diagnóstico no "
            f"matchearon con monthly_returns (ver warnings arriba)."
        )

    audit_df = pd.DataFrame(audit_rows)
    return filtered_returns, audit_df


def check_completeness(returns: pd.DataFrame, benchmark: str,
                       start: str, end: str) -> None:
    """Verifica que el benchmark cubre [start, end]; loggea meses faltantes."""
    if benchmark not in returns.columns:
        logger.warning(f"Benchmark {benchmark} no presente en retornos.")
        return
    full = pd.date_range(start, end, freq="ME")
    bench = returns[benchmark]
    missing = [d.strftime("%Y-%m") for d in full
               if d not in bench.index or pd.isna(bench.loc[d])]
    if missing:
        logger.warning(f"Benchmark sin datos en: {missing[:24]}"
                       f"{'...' if len(missing) > 24 else ''}")


# ----------------------------------------------------------------------------
# FASE 2 — Markowitz rolling con cascada de solvers
# ----------------------------------------------------------------------------


def get_universe_for_date(univ_map: Dict[int, List[str]],
                          date: pd.Timestamp) -> List[str]:
    """Snapshot de universo para el año natural de date (con fallback al previo)."""
    year = int(pd.Timestamp(date).year)
    if year in univ_map:
        return univ_map[year]
    prev = sorted(y for y in univ_map if y <= year)
    if prev:
        return univ_map[prev[-1]]
    return univ_map[min(univ_map)]


def _merton_closed_form(cov: np.ndarray, mu: np.ndarray,
                        target: float) -> Optional[np.ndarray]:
    """Solución analítica min 0.5 w'Σw s.a. 1'w=1, μ'w=target."""
    n = mu.shape[0]
    ones = np.ones(n)
    try:
        inv_ones = np.linalg.solve(cov, ones)
        inv_mu = np.linalg.solve(cov, mu)
    except np.linalg.LinAlgError:
        return None
    A = float(ones @ inv_ones)
    B = float(ones @ inv_mu)
    C = float(mu @ inv_mu)
    D = A * C - B * B
    scale = max(abs(A * C), abs(B * B), 1.0)
    if not np.isfinite(D) or abs(D) < 1e-10 * scale:
        return None
    lam = (C - B * target) / D
    gam = (A * target - B) / D
    w = lam * inv_ones + gam * inv_mu
    if not np.all(np.isfinite(w)):
        return None
    return w


def _gmv_analytical(cov: np.ndarray) -> Optional[np.ndarray]:
    """w_GMV = Σ⁻¹ 1 / (1' Σ⁻¹ 1)."""
    n = cov.shape[0]
    ones = np.ones(n)
    try:
        inv_ones = np.linalg.solve(cov, ones)
    except np.linalg.LinAlgError:
        try:
            inv_ones = np.linalg.pinv(cov) @ ones
        except Exception:
            return None
    denom = float(ones @ inv_ones)
    if abs(denom) < 1e-14 or not np.isfinite(denom):
        return None
    w = inv_ones / denom
    if not np.all(np.isfinite(w)):
        return None
    return w


def _sanitize_cov(cov: np.ndarray) -> np.ndarray:
    """Estabiliza Σ: simétrica + ridge proporcional al menor autovalor.

    SLSQP de SciPy puede crashear (no devolver fallo, lanzar excepción C) si
    Σ es casi singular. Añadir un ridge pequeño hace la matriz definida
    positiva sin distorsionar la solución de min-var de forma material.
    """
    cov = 0.5 * (cov + cov.T)  # simetría exacta
    diag_mean = float(np.mean(np.diag(cov)))
    if not np.isfinite(diag_mean) or diag_mean <= 0:
        diag_mean = 1.0
    ridge = max(1e-10, 1e-8 * diag_mean)
    return cov + np.eye(cov.shape[0]) * ridge


def _slsqp_lo(cov: np.ndarray, mu: np.ndarray, target: float,
              lb: float, ub: float, w0: np.ndarray) -> Optional[np.ndarray]:
    """SLSQP long-only: bounds [lb, ub], sum=1, μ'w=target.

    Devuelve None ante cualquier fallo (no convergencia o excepción C
    dentro de SLSQP).
    """
    if not (np.all(np.isfinite(cov)) and np.all(np.isfinite(mu))
            and np.all(np.isfinite(w0))):
        return None
    cov = _sanitize_cov(cov)
    n = mu.shape[0]
    ones = np.ones(n)

    def obj(w):
        return float(0.5 * w @ cov @ w)

    def obj_jac(w):
        return cov @ w

    cons = (
        {"type": "eq", "fun": lambda w: float(w.sum() - 1.0),
         "jac": lambda w: ones},
        {"type": "eq", "fun": lambda w: float(w @ mu - target),
         "jac": lambda w: mu},
    )
    bounds = [(lb, ub)] * n
    try:
        res = minimize(obj, w0, jac=obj_jac, method="SLSQP",
                       bounds=bounds, constraints=cons,
                       options={"maxiter": 200, "ftol": 1e-9})
    except Exception as exc:  # SLSQP puede crashear en C
        logger.warning(f"SLSQP_LO excepción ({type(exc).__name__}: {exc}); "
                       "fallback a GMV.")
        return None
    if not res.success:
        return None
    if not np.all(np.isfinite(res.x)):
        return None
    return res.x


def _slsqp_ls(cov: np.ndarray, mu: np.ndarray, target: float,
              lb: float, ub: float, gross_max: float,
              w0: np.ndarray) -> Optional[np.ndarray]:
    """SLSQP long-short: añade restricción gross = sum |w| ≤ gross_max + eps.

    Aproximación suave: |w| ≈ sqrt(w² + ε²) con ε = 1e-4.
    Devuelve None ante cualquier fallo.
    """
    if not (np.all(np.isfinite(cov)) and np.all(np.isfinite(mu))
            and np.all(np.isfinite(w0))):
        return None
    cov = _sanitize_cov(cov)
    n = mu.shape[0]
    ones = np.ones(n)
    eps = 1e-4
    eps_tol = 1e-6

    def obj(w):
        return float(0.5 * w @ cov @ w)

    def obj_jac(w):
        return cov @ w

    def gross_fun(w):
        return float(gross_max + eps_tol - np.sqrt(w * w + eps * eps).sum())

    def gross_jac(w):
        denom = np.sqrt(w * w + eps * eps)
        return -w / denom

    cons = (
        {"type": "eq", "fun": lambda w: float(w.sum() - 1.0),
         "jac": lambda w: ones},
        {"type": "eq", "fun": lambda w: float(w @ mu - target),
         "jac": lambda w: mu},
        {"type": "ineq", "fun": gross_fun, "jac": gross_jac},
    )
    bounds = [(lb, ub)] * n
    try:
        res = minimize(obj, w0, jac=obj_jac, method="SLSQP",
                       bounds=bounds, constraints=cons,
                       options={"maxiter": 300, "ftol": 1e-9})
    except Exception as exc:
        logger.warning(f"SLSQP_LS excepción ({type(exc).__name__}: {exc}); "
                       "fallback a GMV.")
        return None
    if not res.success:
        return None
    if not np.all(np.isfinite(res.x)):
        return None
    return res.x


def _solve_markowitz(cov: np.ndarray, mu: np.ndarray, target: float,
                     mode: str, lb: float, ub: float,
                     gross_max: float = 1.0
                     ) -> Tuple[np.ndarray, str, str]:
    """Cascada: analítica → SLSQP → GMV → equipesos. Devuelve (w, fallback, motivo)."""
    n = mu.shape[0]
    bound_tol = 1e-9

    # 1) Analítica Merton
    w_an = _merton_closed_form(cov, mu, target)
    if w_an is not None:
        within = np.all((w_an >= lb - bound_tol) & (w_an <= ub + bound_tol))
        gross_ok = True
        if mode == "long_short":
            gross_ok = float(np.abs(w_an).sum()) <= gross_max + 1e-3
        if within and gross_ok:
            w = np.clip(w_an, lb, ub)
            s = float(w.sum())
            if abs(s) > 1e-12:
                # corrección aditiva uniforme para forzar sum=1
                corr = (1.0 - s) / n
                cand = w + corr
                if (cand.min() >= lb - bound_tol
                        and cand.max() <= ub + bound_tol):
                    if mode == "long_short":
                        if float(np.abs(cand).sum()) <= gross_max + 1e-3:
                            return cand, "analytical", "ok"
                    else:
                        return cand, "analytical", "ok"

    # 2) SLSQP warm-start
    if w_an is not None:
        x0 = np.clip(w_an, lb, ub)
        s = float(x0.sum())
        if abs(s) > 1e-12:
            x0 = x0 + (1.0 - s) / n
            x0 = np.clip(x0, lb, ub)
        else:
            x0 = np.full(n, 1.0 / n)
    else:
        x0 = np.full(n, 1.0 / n)

    # Comprobar viabilidad del target en el rango factible
    if mode == "long_only":
        feasible = float(mu.min()) <= target <= float(mu.max())
    else:
        # Para LS con gross<=1 y net=1, target factible está en [μ_min, μ_max]
        # también (la restricción gross fuerza no negatividad efectiva).
        feasible = float(mu.min()) <= target <= float(mu.max())

    w_sol = None
    if feasible:
        if mode == "long_only":
            w_sol = _slsqp_lo(cov, mu, target, lb, ub, x0)
        else:
            w_sol = _slsqp_ls(cov, mu, target, lb, ub, gross_max, x0)

    if w_sol is not None:
        w_sol = np.clip(w_sol, lb, ub)
        s = float(w_sol.sum())
        if abs(s) > 1e-12:
            w_sol = w_sol + (1.0 - s) / n
            w_sol = np.clip(w_sol, lb, ub)
        return w_sol, "slsqp", ("infeasible_target" if not feasible
                                else "bounds_violated")

    # 3) GMV analítico
    w_gmv = _gmv_analytical(cov)
    if w_gmv is not None:
        w_gmv = np.clip(w_gmv, lb, ub)
        s = float(w_gmv.sum())
        if abs(s) > 1e-14:
            w_gmv = w_gmv / s if mode == "long_only" else (
                w_gmv + (1.0 - s) / n
            )
            w_gmv = np.clip(w_gmv, lb, ub)
            gross_ok_gmv = (mode == "long_only"
                            or float(np.abs(w_gmv).sum())
                            <= gross_max + 1e-3)
            if gross_ok_gmv:
                return w_gmv, "gmv", "target_infeasible"

    # 4) Equipesos (siempre cumple net=1 y gross=1 en LO/LS)
    return np.full(n, 1.0 / n), "equiweights", "all_failed"


def run_rolling_markowitz(returns_monthly: pd.DataFrame,
                          benchmark_returns: pd.Series,
                          univ_map: Dict[int, List[str]],
                          cfg: Dict[str, Any],
                          mode: str
                          ) -> Tuple[pd.DataFrame, pd.DataFrame, pd.Series]:
    """Optimización rolling mensual.

    mode ∈ {"long_only", "long_short"}.

    Devuelve:
      - weights_df: filas=fechas, columnas=tickers (unión de snapshots),
                     pesos al final de cada mes t (aplicables a r(t+1)).
      - meta_df: metadata por mes (fallback, motivo, exposiciones, target...).
      - r_port: serie de retornos realizados de la cartera (idx t+1 = mes en que
                se cobra el retorno generado por los pesos de t).
    """
    pcfg = cfg["portfolio"]
    lookback = int(pcfg["lookback_months"])
    rebal_freq = str(pcfg["rebalance_freq"])
    if mode == "long_only":
        bounds = pcfg["long_only"]
        lb, ub = float(bounds["weight_min"]), float(bounds["weight_max"])
        gross_max = ub  # irrelevante en LO
    elif mode == "long_short":
        bounds = pcfg["long_short"]
        lb, ub = float(bounds["weight_min"]), float(bounds["weight_max"])
        gross_max = float(bounds["gross_exposure_max"])
    else:
        raise ValueError(f"mode desconocido: {mode}")

    returns_monthly = returns_monthly.sort_index()
    bench = benchmark_returns.sort_index()
    dates = returns_monthly.index
    rebal_dates = pd.date_range(dates.min(), dates.max(), freq=rebal_freq)

    all_symbols = sorted({s for syms in univ_map.values() for s in syms}
                          & set(returns_monthly.columns))
    sym_to_idx = {s: i for i, s in enumerate(all_symbols)}
    sub_returns = returns_monthly[all_symbols]
    arr = sub_returns.values
    nan_mask = np.isnan(arr)
    date_index = sub_returns.index
    col_syms = list(sub_returns.columns)
    col_to_arr_idx = {s: i for i, s in enumerate(col_syms)}

    bench_map = {pd.Timestamp(d): float(v) for d, v in bench.dropna().items()}

    weight_rows: List[np.ndarray] = []
    meta_rows: List[Dict[str, Any]] = []
    weight_dates: List[pd.Timestamp] = []

    n_total = len(rebal_dates)
    last_year_logged: Optional[int] = None
    prev_year_syms: set = set()

    for i, t in enumerate(rebal_dates, 1):
        if i % 12 == 0 or i == n_total:
            logger.info(f"[FASE 2 | {mode}] {t.strftime('%Y-%m-%d')} ({i}/{n_total})")

        ts = pd.Timestamp(t)
        # Universo del año natural — # [NO-FL: snapshot de año(t)]
        year_syms = get_universe_for_date(univ_map, ts)
        year_set = set(year_syms)
        if last_year_logged != ts.year:
            entran = sorted(year_set - prev_year_syms) if prev_year_syms else []
            salen = sorted(prev_year_syms - year_set) if prev_year_syms else []
            logger.info(f"[FASE 2] Cambio de universo {ts.year}: "
                        f"+{len(entran)} tickers, -{len(salen)} tickers, "
                        f"total={len(year_set)}")
            prev_year_syms = year_set
            last_year_logged = ts.year

        # Ventana [t - lookback, t]  # [NO-FL: datos hasta t]
        window_start = ts - pd.DateOffset(months=lookback)
        end_idx = date_index.searchsorted(ts, side="right")
        start_idx = date_index.searchsorted(window_start, side="left")
        if end_idx - start_idx < lookback:
            continue

        year_col_idx = np.fromiter(
            (col_to_arr_idx[s] for s in year_syms if s in col_to_arr_idx),
            dtype=np.int64,
        )
        if year_col_idx.size < 2:
            continue
        elig_within = ~nan_mask[start_idx:end_idx, year_col_idx].any(axis=0)
        elig_global = year_col_idx[elig_within]
        if elig_global.size < 2:
            continue

        window = arr[start_idx:end_idx][:, elig_global]
        n_assets = window.shape[1]

        mu = window.mean(axis=0) * 12.0  # anualizado
        cov_m = np.cov(window, rowvar=False, ddof=1) * 12.0  # anualizado

        target_monthly = bench_map.get(ts)
        if target_monthly is None or not np.isfinite(target_monthly):
            continue
        target = target_monthly * 12.0

        try:
            w, fallback, motivo = _solve_markowitz(
                cov_m, mu, target, mode, lb, ub, gross_max=gross_max
            )
        except Exception as exc:
            logger.warning(f"[FASE 2 | loop] {ts.strftime('%Y-%m-%d')} {mode}: "
                           f"excepción {exc}; equipesos.")
            w = np.full(n_assets, 1.0 / n_assets)
            fallback, motivo = "equiweights", f"exception:{exc}"

        if fallback != "analytical":
            logger.info(f"[FASE 2 | loop] {ts.strftime('%Y-%m-%d')} {mode}: "
                        f"fallback={fallback}, motivo={motivo}")

        # Volcar a fila completa indexada por all_symbols
        row = np.zeros(len(all_symbols), dtype=float)
        for k, gi in enumerate(elig_global):
            sym = col_syms[gi]
            j = sym_to_idx[sym]
            row[j] = w[k]
        weight_rows.append(row)
        weight_dates.append(ts)

        meta_rows.append({
            "date": ts,
            "mode": mode,
            "fallback": fallback,
            "motivo": motivo,
            "n_assets": int(n_assets),
            "target_monthly": float(target_monthly),
            "expected_return_annual": float(w @ mu),
            "volatility_annual": float(np.sqrt(max(w @ cov_m @ w, 0.0))),
            "sum_pesos": float(row.sum()),
            "gross_exposure": float(np.abs(row).sum()),
            "long_sum": float(row[row > 0].sum()),
            "short_sum": float(row[row < 0].sum()),
        })

    if not weight_rows:
        raise RuntimeError(f"run_rolling_markowitz {mode}: 0 rebalanceos exitosos.")

    weights_df = pd.DataFrame(np.vstack(weight_rows),
                              index=pd.DatetimeIndex(weight_dates),
                              columns=all_symbols)
    meta_df = pd.DataFrame(meta_rows).set_index("date")

    # Retorno realizado: pesos de t aplicados a retornos de t+1
    # # [NO-FL: w(t) × r(t+1)]
    aligned_returns = returns_monthly.reindex(columns=all_symbols).fillna(0.0)
    w_shift = weights_df.shift(1)  # w en t-1 → fila idx t
    common_idx = w_shift.index.intersection(aligned_returns.index)
    r_port = (w_shift.loc[common_idx] * aligned_returns.loc[common_idx]).sum(axis=1)
    # Eliminar la primera fila NaN (sin pesos previos)
    r_port = r_port.dropna()
    r_port.name = f"r_{mode}"
    return weights_df, meta_df, r_port


def build_equiweights_portfolio(returns_monthly: pd.DataFrame,
                                 univ_map: Dict[int, List[str]],
                                 cfg: Dict[str, Any]
                                 ) -> Tuple[pd.DataFrame, pd.Series]:
    """Construye una cartera equiweighted (1/n) paralela como benchmark
    de comparación contra Markowitz.

    Cada mes t:
      - universo elegible = snapshot del año natural de t (point-in-time)
        ∩ tickers con serie completa en [t-lookback, t] (sin NaN).
      - peso w_i = 1/n_eligible para cada activo elegible.
      - r_port(t+1) = sum_i w_i(t) × r_i(t+1)  [NO-FL: shift(1)]

    Devuelve:
      - weights_df: pesos por mes (filas=fechas, columnas=tickers).
      - r_ew: retorno realizado mensual.
    """
    pcfg = cfg["portfolio"]
    lookback = int(pcfg["lookback_months"])
    rebal_freq = str(pcfg["rebalance_freq"])

    returns_monthly = returns_monthly.sort_index()
    dates = returns_monthly.index
    rebal_dates = pd.date_range(dates.min(), dates.max(), freq=rebal_freq)

    all_symbols = sorted({s for syms in univ_map.values() for s in syms}
                          & set(returns_monthly.columns))
    sub_returns = returns_monthly[all_symbols]
    arr = sub_returns.values
    nan_mask = np.isnan(arr)
    date_index = sub_returns.index
    col_syms = list(sub_returns.columns)
    col_to_idx = {s: i for i, s in enumerate(col_syms)}

    weight_rows: List[np.ndarray] = []
    weight_dates: List[pd.Timestamp] = []
    for t in rebal_dates:
        ts = pd.Timestamp(t)
        year_syms = get_universe_for_date(univ_map, ts)
        end_idx = date_index.searchsorted(ts, side="right")
        start_idx = date_index.searchsorted(
            ts - pd.DateOffset(months=lookback), side="left")
        if end_idx - start_idx < lookback:
            continue
        year_col_idx = np.fromiter(
            (col_to_idx[s] for s in year_syms if s in col_to_idx),
            dtype=np.int64,
        )
        if year_col_idx.size < 2:
            continue
        elig_within = ~nan_mask[start_idx:end_idx, year_col_idx].any(axis=0)
        elig_global = year_col_idx[elig_within]
        if elig_global.size < 2:
            continue
        n_assets = elig_global.size
        row = np.zeros(len(all_symbols), dtype=float)
        row[elig_global] = 1.0 / n_assets
        weight_rows.append(row)
        weight_dates.append(ts)

    if not weight_rows:
        raise RuntimeError(
            "build_equiweights_portfolio: 0 rebalanceos exitosos.")
    weights_df = pd.DataFrame(np.vstack(weight_rows),
                              index=pd.DatetimeIndex(weight_dates),
                              columns=all_symbols)
    aligned_returns = returns_monthly.reindex(columns=all_symbols).fillna(0.0)
    w_shift = weights_df.shift(1)
    common_idx = w_shift.index.intersection(aligned_returns.index)
    r_ew = (w_shift.loc[common_idx] * aligned_returns.loc[common_idx]).sum(axis=1)
    r_ew = r_ew.dropna()
    r_ew.name = "r_EW"
    logger.info(f"[FASE 2 | EW] cartera equiweights: {len(weights_df)} meses, "
                f"n_assets medio = {(weights_df > 0).sum(axis=1).mean():.0f}")
    return weights_df, r_ew


def load_markowitz_from_cache(cfg: Dict[str, Any]
                              ) -> Tuple[pd.DataFrame, pd.DataFrame, pd.Series,
                                         pd.DataFrame, pd.DataFrame, pd.Series]:
    """Carga (weights_lo, meta_lo, r_lo, weights_ls, meta_ls, r_ls) desde
    el Excel intermedio `output/debug/fase2_markowitz.xlsx`.

    Devuelve los DataFrames con índice de fechas ya parseado y los retornos
    como Series. Aborta con RuntimeError si el fichero no existe.
    """
    path = _debug_dir(cfg) / "fase2_markowitz.xlsx"
    if not path.exists():
        raise RuntimeError(
            f"--skip-markowitz: no existe {path}. Ejecuta una vez sin la "
            "flag para generar el Excel intermedio de Fase 2."
        )

    def _read_with_date_index(sheet: str) -> pd.DataFrame:
        df = pd.read_excel(path, sheet_name=sheet, index_col=0)
        df.index = pd.to_datetime(df.index)
        df = df.sort_index()
        return df

    def _read_returns(sheet: str, mode: str) -> pd.Series:
        df = _read_with_date_index(sheet)
        # La hoja r_port_<MODE> tiene una sola columna r_<MODE>.
        col = f"r_{mode}"
        if col not in df.columns:
            col = df.columns[0]
        s = df[col].dropna()
        s.name = f"r_{mode.lower()}"
        return s

    weights_lo = _read_with_date_index("Pesos_LO")
    meta_lo = _read_with_date_index("Meta_LO")
    r_lo = _read_returns("r_port_LO", "LO")

    weights_ls = _read_with_date_index("Pesos_LS")
    meta_ls = _read_with_date_index("Meta_LS")
    r_ls = _read_returns("r_port_LS", "LS")

    logger.info(f"[FASE 2] caché cargada de {path.name}: "
                f"LO={len(weights_lo)} meses, LS={len(weights_ls)} meses.")
    return weights_lo, meta_lo, r_lo, weights_ls, meta_ls, r_ls


# ----------------------------------------------------------------------------
# FASE 3 — Rolling hedge ratio (sin shrink ni clipping)
# ----------------------------------------------------------------------------


def compute_rolling_hedge_ratio(r_port: pd.Series, r_bench: pd.Series,
                                window: int = 36,
                                min_window: int = 12) -> pd.DataFrame:
    """β_t = Cov(r_p[t-w:t], r_b[t-w:t]) / Var(r_b[t-w:t]).

    Ventana w. Si hay menos de w meses, usa los disponibles (mín. min_window)
    y marca flag_short_window=True. SIN shrink, SIN clipping.
    """
    df = pd.concat([r_port, r_bench], axis=1, join="inner").dropna()
    df.columns = ["port", "bench"]
    out_idx = []
    out_beta = []
    out_flag = []
    out_n = []
    for i, t in enumerate(df.index):
        sub = df.iloc[max(0, i - window + 1): i + 1]
        n = len(sub)
        if n < min_window:
            continue
        flag = n < window
        var_b = float(sub["bench"].var(ddof=1))
        if var_b <= 0 or not np.isfinite(var_b):
            beta = np.nan
        else:
            cov_pb = float(np.cov(sub["port"], sub["bench"], ddof=1)[0, 1])
            beta = cov_pb / var_b
        out_idx.append(t)
        out_beta.append(beta)
        out_flag.append(flag)
        out_n.append(n)
    return pd.DataFrame(
        {"beta": out_beta, "flag_short_window": out_flag, "n_obs": out_n},
        index=pd.DatetimeIndex(out_idx),
    )


# ----------------------------------------------------------------------------
# FASE 4 — Black-Scholes-Merton mensual
# ----------------------------------------------------------------------------


def _bsm_d1d2(S, K, T, r, q, sigma):
    sqrtT = math.sqrt(T)
    d1 = (math.log(S / K) + (r - q + 0.5 * sigma * sigma) * T) / (sigma * sqrtT)
    d2 = d1 - sigma * sqrtT
    return d1, d2


def bsm_price_delta(S: float, K: float, T: float, r: float, q: float,
                    sigma: float, opt_type: str) -> Tuple[float, float]:
    """Devuelve (precio, delta) BSM para 'call' o 'put'.

    Si los inputs no son válidos, usa fallback intrínseco descontado y delta=0.
    """
    if not (np.isfinite(S) and np.isfinite(K) and np.isfinite(T)
            and np.isfinite(r) and np.isfinite(q) and np.isfinite(sigma)
            and S > 0 and K > 0 and T > 0 and sigma > 0):
        # fallback intrínseco
        if opt_type == "call":
            return max(S * math.exp(-q * max(T, 0.0))
                       - K * math.exp(-r * max(T, 0.0)), 0.0), 0.0
        else:
            return max(K * math.exp(-r * max(T, 0.0))
                       - S * math.exp(-q * max(T, 0.0)), 0.0), 0.0
    d1, d2 = _bsm_d1d2(S, K, T, r, q, sigma)
    if opt_type == "call":
        price = (S * math.exp(-q * T) * norm.cdf(d1)
                 - K * math.exp(-r * T) * norm.cdf(d2))
        delta = math.exp(-q * T) * norm.cdf(d1)
    elif opt_type == "put":
        price = (K * math.exp(-r * T) * norm.cdf(-d2)
                 - S * math.exp(-q * T) * norm.cdf(-d1))
        delta = -math.exp(-q * T) * norm.cdf(-d1)
    else:
        raise ValueError(f"opt_type desconocido: {opt_type}")
    return float(price), float(delta)


def run_bsm_monthly(monthly_px_bench: pd.Series,
                    vix_monthly: pd.Series,
                    rf_df: pd.DataFrame,
                    q_df: pd.DataFrame,
                    cfg: Dict[str, Any]) -> pd.DataFrame:
    """Tabla BSM mensual: para cada mes t usa S, σ, r, q de t-1.

    Salida: DataFrame indexado por mes t con todas las columnas requeridas.
    """
    ocfg = cfg["options"]
    T = float(ocfg["maturity_months"]) / 12.0
    put_pct = float(ocfg["put_strike_pct"])
    call_pct = float(ocfg["call_strike_pct"])

    # Indices mensuales unificados
    idx = monthly_px_bench.dropna().index
    s_lag = monthly_px_bench.shift(1).reindex(idx)

    # σ (VIX) lag con ffill cuando proceda
    vix_lag = vix_monthly.shift(1).reindex(idx)
    sigma_source = []
    last_vix = None
    last_vix_date = None
    sigma_vals = []
    for d, v in vix_lag.items():
        if pd.notna(v):
            last_vix = float(v)
            last_vix_date = d
            sigma_source.append("VIX")
            sigma_vals.append(last_vix)
        elif last_vix is not None:
            logger.warning(f"VIX ffill en {d.strftime('%Y-%m-%d')}: "
                           f"σ={last_vix:.4f} desde "
                           f"{last_vix_date.strftime('%Y-%m-%d')}")
            sigma_source.append(f"ffill:{last_vix_date.strftime('%Y-%m-%d')}")
            sigma_vals.append(last_vix)
        else:
            sigma_source.append("missing")
            sigma_vals.append(np.nan)

    # rf lag
    rf_cont_annual_lag = rf_df["rf_cont_annual"].shift(1).reindex(idx)
    rf_source_lag = rf_df["source"].shift(1).reindex(idx)

    # q lag
    q_lag = q_df["q"].shift(1).reindex(idx).fillna(0.0)
    q_source_lag = q_df["q_source"].shift(1).reindex(idx).fillna("zero")

    rows = []
    for d, S in s_lag.items():
        if pd.isna(S) or S <= 0:
            continue
        sigma = sigma_vals[idx.get_loc(d)]
        s_src = sigma_source[idx.get_loc(d)]
        r = float(rf_cont_annual_lag.loc[d]) if pd.notna(rf_cont_annual_lag.loc[d]) else np.nan
        rf_src = str(rf_source_lag.loc[d]) if pd.notna(rf_source_lag.loc[d]) else "FRED"
        q = float(q_lag.loc[d])
        q_src = str(q_source_lag.loc[d])
        if not np.isfinite(sigma) or not np.isfinite(r):
            continue
        K_put = put_pct * S
        K_call = call_pct * S
        put_p, delta_put = bsm_price_delta(S, K_put, T, r, q, sigma, "put")
        call_p, delta_call = bsm_price_delta(S, K_call, T, r, q, sigma, "call")
        rows.append({
            "fecha": d,
            "S": float(S),
            "K_put": float(K_put),
            "K_call": float(K_call),
            "T": T,
            "sigma_vix": float(sigma),
            "r_cont_anual": float(r),
            "q": float(q),
            "put_price": float(put_p),
            "call_price": float(call_p),
            "delta_put": float(delta_put),
            "delta_call": float(delta_call),
            "q_source": q_src,
            "sigma_source": s_src,
            "rf_source": ("FRED" if rf_src == "FRED" else rf_src),
        })
    return pd.DataFrame(rows).set_index("fecha")


# ----------------------------------------------------------------------------
# FASE 5 — Estrategias de opciones con sizing por hedge ratio
# ----------------------------------------------------------------------------


def _resolve_direction(beta: float) -> str:
    if not np.isfinite(beta):
        return "sin_cobertura"
    if beta > 0:
        return "estandar"
    if beta < 0:
        return "invertida"
    return "sin_cobertura"


def _apply_strategy(strategy: str,
                    r_port: pd.Series,
                    df_bsm: pd.DataFrame,
                    df_beta: pd.DataFrame,
                    monthly_px_bench: pd.Series,
                    cfg: Dict[str, Any],
                    initial_wealth: float) -> pd.DataFrame:
    """Aplica una estrategia (PP, CC, Collar) con sizing por |β| y signo.

    Comportamiento durante el warm-up de β rolling (flag_short_window=True),
    controlado por cfg["options"]["coverage_in_short_window"]:
      - "skip"   : no se cubre durante el warm-up (motivo='short_window').
      - "scaled" : sizing escalado linealmente con n_obs disponibles —
                   factor = (n_obs - min_window) / (window - min_window) ∈ [0,1].
                   Suaviza la transición y permite estudiar todas las
                   estrategias desde el primer mes con β disponible.
      - "full"   : sizing pleno desde el primer mes con β.
    Compatibilidad: si la clave anterior `skip_when_short_window=true` está
    presente y `coverage_in_short_window` no, se mapea a "skip".
    """
    ocfg = cfg["options"]
    mult = float(ocfg["contract_multiplier"])
    tc = float(ocfg["transaction_cost_bps"]) / 10_000.0
    legacy_skip = bool(ocfg.get("skip_when_short_window", False))
    cov_mode = str(ocfg.get(
        "coverage_in_short_window",
        "skip" if legacy_skip else "full"
    )).strip().lower()
    if cov_mode not in ("skip", "scaled", "full"):
        raise ValueError(
            f"coverage_in_short_window inválido: {cov_mode!r}. "
            "Valores: skip|scaled|full."
        )
    win_full = int(ocfg.get("beta_window_full", 36))
    win_min = int(ocfg.get("beta_window_min", 12))
    win_span = max(1, win_full - win_min)  # evita div/0

    common_idx = (r_port.index
                  .intersection(df_bsm.index)
                  .intersection(df_beta.index))
    r_port = r_port.reindex(common_idx)
    df_bsm = df_bsm.reindex(common_idx)
    df_beta = df_beta.reindex(common_idx)

    # Beta usada para sizing en mes t = β computada con datos hasta t-1.
    # # [NO-FL: shift(1)]
    beta_shifted = df_beta["beta"].shift(1)
    # Flag short_window: TRUE si la β del mes t-1 se estimó con <36 obs.
    if "flag_short_window" in df_beta.columns:
        flag_shifted = df_beta["flag_short_window"].shift(1)
    else:
        flag_shifted = pd.Series(False, index=common_idx)
    # n_obs usadas en el cálculo de β (si está disponible en df_beta).
    if "n_obs" in df_beta.columns:
        nobs_shifted = df_beta["n_obs"].shift(1)
    else:
        nobs_shifted = pd.Series(np.nan, index=common_idx)

    rows = []
    wealth = float(initial_wealth)
    for t in common_idx:
        r_p = float(r_port.loc[t])
        if not np.isfinite(r_p):
            continue
        S0 = float(df_bsm.loc[t, "S"])
        # S_fin = precio cierre ^GSPC último día del mes t (realizado)
        if t in monthly_px_bench.index:
            S_fin = float(monthly_px_bench.loc[t])
        else:
            S_fin = np.nan
        K_put = float(df_bsm.loc[t, "K_put"])
        K_call = float(df_bsm.loc[t, "K_call"])
        sigma = float(df_bsm.loc[t, "sigma_vix"])
        put_p = float(df_bsm.loc[t, "put_price"])
        call_p = float(df_bsm.loc[t, "call_price"])
        beta = float(beta_shifted.loc[t]) if pd.notna(beta_shifted.loc[t]) else np.nan
        is_short_window = bool(flag_shifted.loc[t]) if pd.notna(
            flag_shifted.loc[t]) else False
        n_obs_beta = (int(nobs_shifted.loc[t])
                      if pd.notna(nobs_shifted.loc[t]) else None)

        direccion = _resolve_direction(beta)
        # Modo cov_mode == "skip": el warm-up se trata como sin_cobertura.
        if cov_mode == "skip" and is_short_window and direccion != "sin_cobertura":
            direccion = "sin_cobertura"

        # Factor de escalado del sizing en short_window.
        # full: factor=1 siempre. scaled: factor proporcional a n_obs. skip:
        # ya forzamos sin_cobertura arriba.
        if cov_mode == "scaled" and is_short_window and n_obs_beta is not None:
            sw_factor = max(0.0, min(1.0, (n_obs_beta - win_min) / win_span))
        else:
            sw_factor = 1.0

        prima_pagada = 0.0
        prima_cobrada = 0.0
        payoff = 0.0
        coste_neto_premium = 0.0  # primas - payoffs (positivo = drag)
        cobertura_aplicada = False
        motivo = ""
        K_put_eff = K_put
        K_call_eff = K_call
        n = 0

        if not np.isfinite(beta) or direccion == "sin_cobertura":
            if cov_mode == "skip" and is_short_window:
                motivo = "short_window"
            elif np.isfinite(beta) and beta == 0:
                motivo = "beta_cero"
                logger.info(f"[FASE 5 | {strategy}] {t.strftime('%Y-%m')}: "
                            f"β=0, sin cobertura.")
            else:
                motivo = "beta_no_disponible"
            r_strat = r_p
        else:
            # Sizing común con factor de escalado (1.0 si no aplica).
            if S0 > 0 and np.isfinite(beta):
                n = int(math.floor(sw_factor * abs(beta) * wealth / (S0 * mult)))
            else:
                n = 0

            # Direcciones efectivas según signo
            if beta > 0:
                # Estándar
                price_put_eff = put_p
                price_call_eff = call_p
                K_put_eff = K_put  # 0.95*S
                K_call_eff = K_call  # 1.05*S
            else:
                # Invertida: roles intercambiados
                price_put_eff = call_p   # "put" rol → call (1.05*S)
                price_call_eff = put_p   # "call" rol → put (0.95*S)
                K_put_eff = K_call       # 1.05*S
                K_call_eff = K_put       # 0.95*S

            if n <= 0:
                cobertura_aplicada = False
                motivo = "n_contratos_cero"
                logger.warning(f"[FASE 5 | {strategy}] {t.strftime('%Y-%m')} "
                               f"β={beta:.4f}: n=0, sin cobertura.")
                r_strat = r_p
            else:
                cobertura_aplicada = True
                if beta < 0:
                    logger.info(f"[FASE 5 | {strategy}] {t.strftime('%Y-%m')}: "
                                f"β={beta:.4f} → dirección INVERTIDA, "
                                f"n={n} contratos.")

                if strategy == "PP":
                    prima_pagada = n * price_put_eff * mult * (1.0 + tc)
                    if beta > 0:
                        payoff = n * max(K_put_eff - S_fin, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                    else:
                        payoff = n * max(S_fin - K_call_eff, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                    delta_w = (payoff - prima_pagada) / wealth
                    coste_neto_premium = prima_pagada - payoff
                    r_strat = r_p + delta_w
                elif strategy == "CC":
                    prima_cobrada = n * price_call_eff * mult * (1.0 - tc)
                    if beta > 0:
                        payoff_cedido = n * max(S_fin - K_call_eff, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                    else:
                        payoff_cedido = n * max(K_put_eff - S_fin, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                    payoff = -payoff_cedido  # vista cartera (negativo)
                    delta_w = (prima_cobrada - payoff_cedido) / wealth
                    coste_neto_premium = -prima_cobrada + payoff_cedido
                    r_strat = r_p + delta_w
                elif strategy == "Collar":
                    coste_neto = (
                        n * (price_put_eff - price_call_eff) * mult * (1.0 + tc)
                    )
                    if beta > 0:
                        payoff_long = n * max(K_put_eff - S_fin, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                        payoff_short = n * max(S_fin - K_call_eff, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                    else:
                        payoff_long = n * max(S_fin - K_call_eff, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                        payoff_short = n * max(K_put_eff - S_fin, 0.0) * mult \
                            if np.isfinite(S_fin) else 0.0
                    prima_pagada = n * price_put_eff * mult * (1.0 + tc)
                    prima_cobrada = n * price_call_eff * mult * (1.0 - tc)
                    payoff = payoff_long - payoff_short
                    delta_w = (payoff_long - payoff_short - coste_neto) / wealth
                    coste_neto_premium = coste_neto - payoff
                    r_strat = r_p + delta_w
                else:
                    raise ValueError(f"Estrategia desconocida: {strategy}")

        opcion_itm = bool((payoff > 0) if strategy != "CC"
                          else (-payoff > 0))
        rows.append({
            "fecha": t,
            "r_cartera_base": r_p,
            "r_estrategia": r_strat,
            "wealth_acumulado": wealth,
            "beta_mes": beta,
            "abs_beta_mes": abs(beta) if np.isfinite(beta) else np.nan,
            "direccion": direccion,
            "cobertura_aplicada": cobertura_aplicada,
            "motivo": motivo,
            "n_contratos": int(n),
            "prima_pagada_USD": float(prima_pagada),
            "prima_cobrada_USD": float(prima_cobrada),
            "payoff_opcion_USD": float(payoff),
            "prima_neta_USD": float(coste_neto_premium),
            "coste_pct_cartera": (
                float(prima_pagada) / wealth * 100.0 if wealth > 0 else 0.0
            ),
            "s_inicio_mes": float(S0),
            "s_fin_mes": float(S_fin) if np.isfinite(S_fin) else np.nan,
            "K_put_efectiva": float(K_put_eff),
            "K_call_efectiva": float(K_call_eff),
            "sigma_vix": float(sigma),
            "opcion_ITM": bool(opcion_itm),
            "meses_beta_negativa": bool(np.isfinite(beta) and beta < 0),
        })
        wealth = wealth * (1.0 + r_strat)

    df = pd.DataFrame(rows).set_index("fecha")
    df["wealth_acumulado"] = (1.0 + df["r_estrategia"]).cumprod() * initial_wealth
    return df


def compute_hedge_costs_annual(strategy_dfs: Dict[str, pd.DataFrame],
                               r_base_dict: Dict[str, pd.Series]
                               ) -> pd.DataFrame:
    """Resumen anual por estrategia/análisis."""
    rows = []
    for key, df in strategy_dfs.items():
        # key = "<strategy>_<mode>" (e.g. "PP_long_only")
        parts = key.split("_", 1)
        strategy = parts[0]
        mode = parts[1] if len(parts) > 1 else ""
        if df.empty:
            continue
        df = df.copy()
        df["year"] = df.index.year
        base_key = "long_only" if mode == "long_only" else "long_short"
        r_base = r_base_dict.get(base_key, pd.Series(dtype=float))
        for year, g in df.groupby("year"):
            primas = float(g["prima_pagada_USD"].sum())
            cobradas = float(g["prima_cobrada_USD"].sum())
            payoffs = float(g["payoff_opcion_USD"].sum())
            wealth_inicio = float(g["wealth_acumulado"].iloc[0])
            coste_neto = float(g["prima_neta_USD"].sum())
            drag = (coste_neto / wealth_inicio * 100.0) if wealth_inicio > 0 else 0.0
            meses_itm = int(g["opcion_ITM"].sum())
            meses_otm = int((~g["opcion_ITM"]).sum())
            meses_std = int((g["direccion"] == "estandar").sum())
            meses_inv = int((g["direccion"] == "invertida").sum())
            meses_sin = int((g["direccion"] == "sin_cobertura").sum())
            ratio = (payoffs / primas) if primas > 0 else np.nan
            r_cart_year = float((1.0 + g["r_cartera_base"]).prod() - 1.0)
            r_strat_year = float((1.0 + g["r_estrategia"]).prod() - 1.0)
            rows.append({
                "año": int(year),
                "estrategia": strategy,
                "análisis": "LO" if mode == "long_only" else "LS",
                "primas_pagadas_USD": primas,
                "payoffs_recibidos_USD": payoffs,
                "coste_neto_USD": coste_neto,
                "wealth_inicio_año": wealth_inicio,
                "drag_anual_pct": drag,
                "meses_ITM": meses_itm,
                "meses_OTM": meses_otm,
                "meses_direccion_estandar": meses_std,
                "meses_direccion_invertida": meses_inv,
                "meses_sin_cobertura": meses_sin,
                "ratio_payoff_prima": ratio,
                "r_cartera_anual": r_cart_year,
                "r_estrategia_anual": r_strat_year,
                "diferencia_estrategia_vs_base_pct": (
                    (r_strat_year - r_cart_year) * 100.0
                ),
            })
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------
# FASE 6 — Métricas
# ----------------------------------------------------------------------------


def compute_metrics(returns_dict: Dict[str, pd.Series],
                    rf_monthly: pd.Series,
                    hedge_ratio_dict: Dict[str, pd.DataFrame],
                    strategy_dfs: Dict[str, pd.DataFrame],
                    cutoff_date: Optional[pd.Timestamp] = None,
                    ) -> pd.DataFrame:
    """Calcula la matriz métrica × serie para 9 series.

    Si `cutoff_date` se proporciona, filtra todas las series a
    fechas >= cutoff_date antes de calcular (periodo de evaluación
    estable, sin warm-up).
    """
    # Orden canónico; se filtra a las series realmente presentes en
    # returns_dict (permite desactivar LS o EW vía config).
    series_order_full = [
        "Benchmark", "LO", "LS", "EW",
        "LO_PP", "LS_PP", "EW_PP",
        "LO_CC", "LS_CC", "EW_CC",
        "LO_Col", "LS_Col", "EW_Col",
    ]
    series_order = [s for s in series_order_full if s in returns_dict]
    metrics_order = [
        "Retorno_Total", "CAGR", "Vol_Anual", "Sharpe_FRED",
        "MaxDD", "Calmar", "TE_mean", "TE_std",
        "Hedge_Ratio_medio", "Meses_dir_invertida", "Meses_sin_cobertura",
        "Coste_Total_Primas_USD", "Drag_Total_Pct",
    ]
    bench = returns_dict["Benchmark"]
    if (cutoff_date is not None and not bench.empty
            and isinstance(bench.index, pd.DatetimeIndex)):
        bench = bench[bench.index >= cutoff_date]
    out = {m: {} for m in metrics_order}

    rf_aligned = rf_monthly.reindex(bench.index).fillna(0.0)

    for s in series_order:
        r = returns_dict.get(s, pd.Series(dtype=float)).dropna()
        if (cutoff_date is not None and not r.empty
                and isinstance(r.index, pd.DatetimeIndex)):
            r = r[r.index >= cutoff_date]
        if r.empty:
            for m in metrics_order:
                out[m][s] = np.nan
            continue
        n = len(r)
        total = float((1.0 + r).prod() - 1.0)
        # CAGR sólo definida si la wealth final es positiva (1+total>0).
        # Si la cartera quiebra (total ≤ -1), CAGR no es real → NaN.
        if n > 0 and (1.0 + total) > 0:
            cagr = float((1.0 + total) ** (12.0 / n) - 1.0)
        else:
            cagr = np.nan
        vol_a = float(r.std(ddof=1) * math.sqrt(12)) if n > 1 else np.nan
        rf_sub = rf_aligned.reindex(r.index).fillna(0.0)
        excess = r - rf_sub
        sharpe = (
            float(excess.mean() / excess.std(ddof=1) * math.sqrt(12))
            if (excess.std(ddof=1) > 0) else np.nan
        )
        wealth = (1.0 + r).cumprod()
        peak = wealth.cummax()
        dd = (wealth - peak) / peak
        mdd = float(abs(dd.min())) if len(dd) else np.nan
        calmar = (
            (cagr / mdd) if (np.isfinite(cagr) and np.isfinite(mdd) and mdd > 0)
            else np.nan
        )
        bench_sub = bench.reindex(r.index).dropna()
        common = r.index.intersection(bench_sub.index)
        if len(common) > 1:
            te = (r.loc[common] - bench_sub.loc[common])
            te_mean = float(te.mean())
            te_std = float(te.std(ddof=1))
        else:
            te_mean, te_std = np.nan, np.nan

        out["Retorno_Total"][s] = total
        out["CAGR"][s] = cagr
        out["Vol_Anual"][s] = vol_a
        out["Sharpe_FRED"][s] = sharpe
        out["MaxDD"][s] = mdd
        out["Calmar"][s] = calmar
        out["TE_mean"][s] = te_mean
        out["TE_std"][s] = te_std

        # Hedge ratio medio (de la serie rolling)
        def _beta_filtered(beta_df: Optional[pd.DataFrame]) -> float:
            if beta_df is None or beta_df.empty:
                return np.nan
            sub = beta_df
            if cutoff_date is not None:
                sub = sub[sub.index >= cutoff_date]
            if sub.empty:
                return np.nan
            return float(sub["beta"].mean())

        if s == "Benchmark":
            out["Hedge_Ratio_medio"][s] = 1.0
        elif s in ("LO", "LS", "EW"):
            out["Hedge_Ratio_medio"][s] = _beta_filtered(hedge_ratio_dict.get(s))
        else:
            # Series con opciones: detectar prefijo (LO_/LS_/EW_)
            if s.startswith("LO"):
                base = "LO"
            elif s.startswith("LS"):
                base = "LS"
            elif s.startswith("EW"):
                base = "EW"
            else:
                base = None
            out["Hedge_Ratio_medio"][s] = (_beta_filtered(hedge_ratio_dict.get(base))
                                            if base else np.nan)

        # Métricas específicas de opciones
        strat_key_map = {
            "LO_PP": "PP_long_only", "LS_PP": "PP_long_short", "EW_PP": "PP_equiweights",
            "LO_CC": "CC_long_only", "LS_CC": "CC_long_short", "EW_CC": "CC_equiweights",
            "LO_Col": "Collar_long_only", "LS_Col": "Collar_long_short", "EW_Col": "Collar_equiweights",
        }
        if s in strat_key_map:
            df = strategy_dfs.get(strat_key_map[s])
            if df is not None and not df.empty:
                if cutoff_date is not None:
                    df = df[df.index >= cutoff_date]
            if df is not None and not df.empty:
                out["Meses_dir_invertida"][s] = int((df["direccion"] == "invertida").sum())
                out["Meses_sin_cobertura"][s] = int((df["direccion"] == "sin_cobertura").sum())
                primas_total = float(df["prima_pagada_USD"].sum())
                out["Coste_Total_Primas_USD"][s] = primas_total
                drag = (
                    float(df["prima_neta_USD"].sum())
                    / INITIAL_CAPITAL * 100.0
                )
                out["Drag_Total_Pct"][s] = drag
            else:
                out["Meses_dir_invertida"][s] = np.nan
                out["Meses_sin_cobertura"][s] = np.nan
                out["Coste_Total_Primas_USD"][s] = np.nan
                out["Drag_Total_Pct"][s] = np.nan
        else:
            out["Meses_dir_invertida"][s] = np.nan
            out["Meses_sin_cobertura"][s] = np.nan
            out["Coste_Total_Primas_USD"][s] = np.nan
            out["Drag_Total_Pct"][s] = np.nan

    df = pd.DataFrame(out).T  # metrics × series
    df = df[series_order]
    df = df.loc[metrics_order]
    return df


# ----------------------------------------------------------------------------
# Salida — Excel multi-hoja
# ----------------------------------------------------------------------------


def _readme_rows(cfg: Dict[str, Any]) -> pd.DataFrame:
    """Volcado de config.json en filas (parámetro, valor, fuente, notas)."""
    rows: List[Dict[str, Any]] = []

    def _flatten(prefix: str, obj: Any) -> None:
        if isinstance(obj, dict):
            for k, v in obj.items():
                _flatten(f"{prefix}.{k}" if prefix else k, v)
        else:
            rows.append({
                "parámetro": prefix,
                "valor": obj,
                "fuente": "config.json",
                "notas": "",
            })

    _flatten("", cfg)
    rows.append({"parámetro": "VERSION", "valor": VERSION,
                 "fuente": "quant_pipeline.py", "notas": ""})
    rows.append({"parámetro": "ejecutado_en",
                 "valor": datetime.now().isoformat(timespec="seconds"),
                 "fuente": "datetime.now()", "notas": ""})
    return pd.DataFrame(rows, columns=["parámetro", "valor", "fuente", "notas"])


def _readme_text() -> pd.DataFrame:
    secciones = [
        ("Supuestos BSM",
         "Volatilidad: VIX cierre mensual t-1 / 100 (implícita).\n"
         "Rf: FRED DGS1MO tasa continua mensual, valor de t-1; "
         "si ffill → indicado en columna rf_source de BSM_Pricing.\n"
         "Dividend yield: fichero local si existe, 0.0 si no.\n"
         "Strike put 95%, call 105% del spot inicio de mes.\n"
         "Vencimiento: T=1/12 (opción europea).\n"
         "Sizing: floor(|β| × Wealth / (S × 100))."),
        ("Hedge Ratio y dirección de cobertura",
         "Definición: β rolling 36m de la cartera vs S&P 500.\n"
         "β > 0 → cobertura estándar (dirección normal).\n"
         "β < 0 → cobertura invertida (posiciones opuestas en opciones).\n"
         "β = 0 → sin cobertura ese mes.\n"
         "Sin shrinkage, sin clipping — valor bruto de la regresión."),
        ("Costes de cobertura",
         "La hoja Costes_Cobertura agrega anualmente las primas pagadas, "
         "payoffs recibidos, drag sobre wealth de inicio de año, "
         "meses ITM/OTM, meses con dirección estándar/invertida/sin cobertura, "
         "ratio payoff/prima y diferencial r_estrategia vs r_base."),
        ("Limitaciones metodológicas",
         "Modelo BSM europeo con T=1/12 y supuesto VIX=σ implícita.\n"
         "Sin slippage de ejecución más allá de transaction_cost_bps.\n"
         "No se modelan dividendos individuales por acción, solo SPX para BSM.\n"
         "Universo S&P 500 con rebalanceo anual de constituyentes (point-in-time)."),
    ]
    rows = []
    for titulo, cuerpo in secciones:
        rows.append({"sección": titulo, "contenido": cuerpo})
    return pd.DataFrame(rows)


def write_excel(all_data: Dict[str, Any], cfg: Dict[str, Any]) -> None:
    """Escribe todas las hojas del Excel."""
    out_path = Path(cfg["output"]["excel_file"])
    out_path.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        # README
        _readme_rows(cfg).to_excel(writer, sheet_name="README", index=False)
        startrow = len(_readme_rows(cfg)) + 3
        _readme_text().to_excel(
            writer, sheet_name="README", index=False, startrow=startrow
        )

        # Precios históricos
        all_data["precios_mensuales"].to_excel(writer,
                                               sheet_name="Precios_Historicos")

        # Retornos mensuales
        all_data["retornos_mensuales"].to_excel(writer,
                                                sheet_name="Retornos_Mensuales")

        # Pesos LO
        w_lo = all_data["weights_long_only"].copy()
        w_lo["sum_pesos"] = w_lo.sum(axis=1)
        w_lo["fallback"] = all_data["meta_long_only"]["fallback"].reindex(w_lo.index)
        w_lo.to_excel(writer, sheet_name="Pesos_LongOnly")

        # Pesos LS (solo si hay datos)
        w_ls_raw = all_data.get("weights_long_short")
        if w_ls_raw is not None and not w_ls_raw.empty:
            w_ls = w_ls_raw.copy()
            w_ls["sum_pesos"] = w_ls.sum(axis=1)
            w_ls["gross_exposure"] = w_ls_raw.abs().sum(axis=1)
            w_ls["fallback"] = all_data["meta_long_short"]["fallback"].reindex(
                w_ls.index)
            w_ls.to_excel(writer, sheet_name="Pesos_LongShort")

        # Pesos EW (solo si hay datos)
        w_ew_raw = all_data.get("weights_ew")
        if w_ew_raw is not None and not w_ew_raw.empty:
            w_ew = w_ew_raw.copy()
            w_ew["sum_pesos"] = w_ew.sum(axis=1)
            w_ew.to_excel(writer, sheet_name="Pesos_Equiweights")

        # Retornos cartera
        all_data["portfolio_returns"].to_excel(writer,
                                               sheet_name="Retornos_Cartera")

        # Hedge ratio
        all_data["hedge_ratio"].to_excel(writer, sheet_name="Hedge_Ratio")

        # BSM pricing
        all_data["bsm_pricing"].to_excel(writer, sheet_name="BSM_Pricing")

        # Estrategias
        sheet_map = {
            "PP_long_only": "PP_LongOnly",
            "PP_long_short": "PP_LongShort",
            "PP_equiweights": "PP_Equiweights",
            "CC_long_only": "CC_LongOnly",
            "CC_long_short": "CC_LongShort",
            "CC_equiweights": "CC_Equiweights",
            "Collar_long_only": "Collar_LongOnly",
            "Collar_long_short": "Collar_LongShort",
            "Collar_equiweights": "Collar_Equiweights",
        }
        for key, sheet in sheet_map.items():
            df = all_data["strategy_dfs"].get(key)
            if df is not None and not df.empty:
                df.to_excel(writer, sheet_name=sheet)

        # Costes cobertura
        if "hedge_costs" in all_data:
            all_data["hedge_costs"].to_excel(writer,
                                             sheet_name="Costes_Cobertura",
                                             index=False)

        # Resumen métricas — periodo completo (siempre)
        all_data["metrics"].to_excel(writer, sheet_name="Resumen_Metricas")

        # Resumen métricas — periodo estable (si está disponible)
        ms = all_data.get("metrics_stable")
        if ms is not None and not ms.empty:
            ms.to_excel(writer, sheet_name="Resumen_Metricas_Estable")
            cutoff = all_data.get("cutoff_stable")
            cutoff_str = (cutoff.date().isoformat()
                          if cutoff is not None else "n/a")
            pd.DataFrame([{
                "cutoff_date": cutoff_str,
                "definicion": ("Primera fecha con flag_short_window=False "
                               "en LO y LS — periodo de evaluación estable "
                               "(ventana β rolling completa de 36 meses)."),
                "justificacion": ("Convención estándar en literatura de "
                                  "backtesting (Bailey & López de Prado 2014, "
                                  "Carhart 1997, Harvey & Liu 2014) para evitar "
                                  "que la fase de calentamiento del estimador "
                                  "rolling contamine las métricas reportadas."),
            }]).to_excel(writer, sheet_name="Cutoff_Estable", index=False)

    logger.info(f"[OUTPUT] Excel generado: {out_path}")


# ----------------------------------------------------------------------------
# main
# ----------------------------------------------------------------------------


def _parse_cli_args(argv: List[str]) -> Dict[str, Any]:
    """Parser CLI minimalista. Flags soportados:
       --skip-downloads      : usa solo caché (parquet) en Fase 0, sin red.
       --skip-markowitz      : reusa pesos+retornos de fase2_markowitz.xlsx.
       --skip-all            : combina los dos anteriores.
       --filter-mode=<m>     : sobreescribe outlier_filter_mode (none|base|robust).
    """
    flags: Dict[str, Any] = {
        "skip_downloads": False,
        "skip_markowitz": False,
        "filter_mode_override": None,
    }
    for a in argv[1:]:
        if a in ("--skip-downloads", "--skipF0"):
            flags["skip_downloads"] = True
        elif a in ("--skip-markowitz", "--skipF2", "--skip-recalc"):
            flags["skip_markowitz"] = True
        elif a == "--skip-all":
            flags["skip_downloads"] = True
            flags["skip_markowitz"] = True
        elif a.startswith("--filter-mode="):
            val = a.split("=", 1)[1].strip().lower()
            if val not in ("none", "base", "robust"):
                print(f"[ERROR] --filter-mode inválido: {val!r}. "
                      "Valores: none|base|robust.", file=sys.stderr)
                sys.exit(1)
            flags["filter_mode_override"] = val
        elif a in ("-h", "--help"):
            print(
                "Uso: python quant_pipeline.py [opciones]\n"
                "  --skip-downloads        Usa solo caché en Fase 0 (sin yfinance/FRED).\n"
                "  --skip-markowitz        Reusa pesos+retornos cacheados en\n"
                "                          output/debug/fase2_markowitz.xlsx\n"
                "                          (omite la optimización rolling de Fase 2).\n"
                "  --skip-all              Combina --skip-downloads y --skip-markowitz.\n"
                "  --filter-mode=<m>       Sobreescribe data.outlier_filter_mode.\n"
                "                          m ∈ {none, base, robust}.\n"
                "                          'none'   = no filtra outliers.\n"
                "                          'base'   = filtra A+B+D, mantiene Cat C.\n"
                "                          'robust' = filtra A+B+C+D (sensibilidad).\n"
            )
            sys.exit(0)
        else:
            print(f"[WARN] argumento desconocido ignorado: {a}", file=sys.stderr)
    return flags


def main() -> None:
    t_global = time.perf_counter()
    flags = _parse_cli_args(sys.argv)
    cfg = load_config()
    cfg["_skip_downloads"] = flags["skip_downloads"]
    setup_logging(cfg)
    ensure_dirs(cfg)
    logger.info(f"=== quant_pipeline.py v{VERSION} | "
                f"{datetime.now().isoformat(timespec='seconds')} ===")
    logger.info(f"Rango: {cfg['start_date']} → {cfg['end_date']}")
    if flags["skip_downloads"]:
        logger.info("[CLI] --skip-downloads activo: Fase 0 solo lee caché.")
    if flags["skip_markowitz"]:
        logger.info("[CLI] --skip-markowitz activo: Fase 2 leerá pesos y "
                    "retornos de output/debug/fase2_markowitz.xlsx.")
    # Aplicar override de filter-mode si está en CLI (afecta a Fase 1)
    if flags.get("filter_mode_override") is not None:
        cfg["data"]["outlier_filter_mode"] = flags["filter_mode_override"]
        logger.info(f"[CLI] --filter-mode={flags['filter_mode_override']} "
                    "activo: sobrescribe data.outlier_filter_mode de config.")

    # ---------------- FASE 0 ----------------
    t0 = log_phase_start("0", "carga datos")
    univ_map = load_universe(cfg)
    bench_sym = cfg["benchmark"]
    all_universe_symbols = sorted({s for syms in univ_map.values() for s in syms})
    fetch_list = all_universe_symbols + [bench_sym]
    prices_dict = fetch_prices(cfg, fetch_list)
    if bench_sym not in prices_dict:
        raise RuntimeError(f"Benchmark {bench_sym} no se pudo descargar.")
    vix_monthly = fetch_vix(cfg)
    rf_df = fetch_fred_rate(cfg)
    log_phase_end("0", "carga datos", t0)

    dump_phase_excel(cfg, "fase0_carga_datos.xlsx", {
        "VIX_mensual": vix_monthly.to_frame(name="sigma_anual"),
        "RF_FRED": rf_df,
        "Universo_por_anio": pd.DataFrame(
            {y: pd.Series(syms) for y, syms in sorted(univ_map.items())}
        ),
        "Benchmark_diario": prices_dict.get(
            bench_sym, pd.Series(dtype=float)
        ).to_frame(name=bench_sym),
    })

    # ---------------- FASE 1 ----------------
    t1 = log_phase_start("1", "mensualización")
    monthly_px = resample_monthly(prices_dict)
    monthly_px = monthly_px.sort_index()
    monthly_returns_raw = compute_returns(monthly_px)

    # Filtro de outliers (post compute_returns, antes de cualquier consumidor).
    # Devuelve copia con NaN aplicados + tabla de auditoría runtime.
    monthly_returns, outliers_audit = apply_outlier_filter(
        monthly_returns_raw, cfg)

    bench_px_monthly = monthly_px[bench_sym]
    bench_returns_monthly = monthly_returns[bench_sym].dropna()
    rf_monthly_aligned = rf_df["rf_cont_monthly"].reindex(monthly_returns.index)
    monthly_returns_with_meta = monthly_returns.copy()
    monthly_returns_with_meta["rf_mensual"] = rf_monthly_aligned
    check_completeness(monthly_returns, bench_sym,
                       cfg["start_date"], cfg["end_date"])
    # Dividend yield necesita el benchmark mensual
    q_df = load_dividend_yield(cfg, bench_px_monthly)
    log_phase_end("1", "mensualización", t1)

    fase1_sheets = {
        "Precios_Mensuales": monthly_px,
        "Retornos_Mensuales": monthly_returns_with_meta,
        "Retornos_Mensuales_Originales": monthly_returns_raw,
        "Dividend_Yield": q_df.to_frame(name="q") if isinstance(q_df, pd.Series)
                          else q_df,
    }
    if outliers_audit is not None and not outliers_audit.empty:
        fase1_sheets["Outliers_Filtrados"] = outliers_audit
    dump_phase_excel(cfg, "fase1_retornos_mensuales.xlsx", fase1_sheets)

    # ---------------- FASE 2 ----------------
    asset_returns = monthly_returns.drop(columns=[bench_sym], errors="ignore")
    enable_ls = bool(cfg["portfolio"].get("enable_long_short", True))
    enable_ew = bool(cfg["portfolio"].get("enable_equiweights", True))
    weights_ew = pd.DataFrame()
    r_ew = pd.Series(dtype=float)
    weights_ls = pd.DataFrame()
    meta_ls = pd.DataFrame()
    r_ls = pd.Series(dtype=float)
    if not enable_ls:
        logger.info("[FASE 2] portfolio.enable_long_short=false → "
                    "Long-Short DESACTIVADO en este run.")
    if flags["skip_markowitz"]:
        t2 = log_phase_start("2", "Markowitz (caché Excel)")
        if enable_ls:
            (weights_lo, meta_lo, r_lo,
             weights_ls, meta_ls, r_ls) = load_markowitz_from_cache(cfg)
        else:
            # Cargar solo LO desde el cache
            xl_cache = _debug_dir(cfg) / "fase2_markowitz.xlsx"
            if not xl_cache.exists():
                raise RuntimeError(
                    f"--skip-markowitz: no existe {xl_cache}. "
                    "Ejecuta una vez sin la flag para generar el caché."
                )
            weights_lo = pd.read_excel(xl_cache, sheet_name="Pesos_LO",
                                        index_col=0)
            weights_lo.index = pd.to_datetime(weights_lo.index)
            meta_lo = pd.read_excel(xl_cache, sheet_name="Meta_LO",
                                     index_col=0)
            meta_lo.index = pd.to_datetime(meta_lo.index)
            rlo_df = pd.read_excel(xl_cache, sheet_name="r_port_LO",
                                    index_col=0)
            rlo_df.index = pd.to_datetime(rlo_df.index)
            r_lo = rlo_df.iloc[:, 0]
            r_lo.name = "r_LO"
            logger.info(f"[FASE 2] caché LO cargada: {len(weights_lo)} meses.")
        # EW: cargar del cache si existe; si no, computar al vuelo
        # (es rápido, ~segundos, evita regenerar Markowitz completo).
        xl_cache = _debug_dir(cfg) / "fase2_markowitz.xlsx"
        ew_loaded = False
        try:
            weights_ew = pd.read_excel(xl_cache, sheet_name="Pesos_EW",
                                        index_col=0)
            weights_ew.index = pd.to_datetime(weights_ew.index)
            r_ew_df = pd.read_excel(xl_cache, sheet_name="r_port_EW",
                                     index_col=0)
            r_ew_df.index = pd.to_datetime(r_ew_df.index)
            r_ew = r_ew_df.iloc[:, 0]
            r_ew.name = "r_EW"
            logger.info(f"[FASE 2] EW cargada de cache: {len(weights_ew)} meses.")
            ew_loaded = True
        except Exception:
            logger.info(
                "[FASE 2] EW no en cache → computando al vuelo "
                "(no requiere re-Markowitz)."
            )
        if not ew_loaded:
            weights_ew, r_ew = build_equiweights_portfolio(
                asset_returns, univ_map, cfg)
            # Anexar al cache existente para futuros runs (no reescribe LO/LS)
            try:
                from openpyxl import load_workbook
                book = load_workbook(xl_cache)
                # Si ya existían (parciales), eliminarlas
                for sname in ("Pesos_EW", "r_port_EW"):
                    if sname in book.sheetnames:
                        del book[sname]
                book.save(xl_cache)
                with pd.ExcelWriter(xl_cache, engine="openpyxl",
                                    mode="a", if_sheet_exists="replace") as w:
                    weights_ew.to_excel(w, sheet_name="Pesos_EW")
                    r_ew.to_frame(name="r_EW").to_excel(w, sheet_name="r_port_EW")
                logger.info(
                    f"[FASE 2] EW anexada a {xl_cache.name} "
                    "(disponible en futuros --skip-markowitz)."
                )
            except Exception as exc:
                logger.warning(f"[FASE 2] no se pudo anexar EW al cache: {exc}")
        log_phase_end("2", "Markowitz (caché Excel)", t2)
    else:
        t2 = log_phase_start("2", "Markowitz rolling")
        weights_lo, meta_lo, r_lo = run_rolling_markowitz(
            asset_returns, bench_returns_monthly, univ_map, cfg,
            mode="long_only"
        )
        if enable_ls:
            weights_ls, meta_ls, r_ls = run_rolling_markowitz(
                asset_returns, bench_returns_monthly, univ_map, cfg,
                mode="long_short"
            )
        if enable_ew:
            weights_ew, r_ew = build_equiweights_portfolio(
                asset_returns, univ_map, cfg)
        log_phase_end("2", "Markowitz rolling", t2)

        sheets_f2: Dict[str, pd.DataFrame] = {
            "Pesos_LO": weights_lo,
            "Meta_LO": meta_lo,
            "r_port_LO": r_lo.to_frame(name="r_LO"),
        }
        if enable_ls and not weights_ls.empty:
            sheets_f2["Pesos_LS"] = weights_ls
            sheets_f2["Meta_LS"] = meta_ls
            sheets_f2["r_port_LS"] = r_ls.to_frame(name="r_LS")
        if enable_ew and not weights_ew.empty:
            sheets_f2["Pesos_EW"] = weights_ew
            sheets_f2["r_port_EW"] = r_ew.to_frame(name="r_EW")
        dump_phase_excel(cfg, "fase2_markowitz.xlsx", sheets_f2)

    # ---------------- FASE 3 ----------------
    t3 = log_phase_start("3", "rolling hedge ratio")
    hedge_lo = compute_rolling_hedge_ratio(r_lo, bench_returns_monthly, window=36)
    hedge_ls = pd.DataFrame()
    hedge_ew = pd.DataFrame()
    if enable_ls and not r_ls.empty:
        hedge_ls = compute_rolling_hedge_ratio(r_ls, bench_returns_monthly,
                                                window=36)
    if enable_ew and not r_ew.empty:
        hedge_ew = compute_rolling_hedge_ratio(r_ew, bench_returns_monthly,
                                                window=36)
    hedge_combined_cols = {
        "beta_LO": hedge_lo["beta"],
        "flag_short_window_LO": hedge_lo["flag_short_window"],
    }
    if enable_ls and not hedge_ls.empty:
        hedge_combined_cols["beta_LS"] = hedge_ls["beta"]
        hedge_combined_cols["flag_short_window_LS"] = hedge_ls["flag_short_window"]
    if enable_ew and not hedge_ew.empty:
        hedge_combined_cols["beta_EW"] = hedge_ew["beta"]
        hedge_combined_cols["flag_short_window_EW"] = hedge_ew["flag_short_window"]
    hedge_combined = pd.DataFrame(hedge_combined_cols)
    log_phase_end("3", "rolling hedge ratio", t3)

    sheets_f3 = {"Hedge_Combined": hedge_combined, "Hedge_LO": hedge_lo}
    if enable_ls and not hedge_ls.empty:
        sheets_f3["Hedge_LS"] = hedge_ls
    if enable_ew and not hedge_ew.empty:
        sheets_f3["Hedge_EW"] = hedge_ew
    dump_phase_excel(cfg, "fase3_hedge_ratio.xlsx", sheets_f3)

    # ---------------- FASE 4 ----------------
    t4 = log_phase_start("4", "BSM pricing")
    df_bsm = run_bsm_monthly(bench_px_monthly, vix_monthly, rf_df, q_df, cfg)
    log_phase_end("4", "BSM pricing", t4)

    dump_phase_excel(cfg, "fase4_bsm.xlsx", {"BSM_Pricing": df_bsm})

    # ---------------- FASE 5 ----------------
    t5 = log_phase_start("5", "estrategias de opciones")
    strategy_dfs: Dict[str, pd.DataFrame] = {}
    fase5_modos: List[Tuple[str, pd.Series, pd.DataFrame]] = [
        ("long_only", r_lo, hedge_lo),
    ]
    if enable_ls and not r_ls.empty and not hedge_ls.empty:
        fase5_modos.append(("long_short", r_ls, hedge_ls))
    if enable_ew and not r_ew.empty and not hedge_ew.empty:
        fase5_modos.append(("equiweights", r_ew, hedge_ew))
    for strat in ("PP", "CC", "Collar"):
        for mode_name, r_port, beta_df in fase5_modos:
            key = f"{strat}_{mode_name}"
            logger.info(f"[FASE 5 | {key}] Iniciando...")
            df = _apply_strategy(strat, r_port, df_bsm, beta_df,
                                 bench_px_monthly, cfg, INITIAL_CAPITAL)
            strategy_dfs[key] = df
    r_base_dict = {"long_only": r_lo}
    if enable_ls and not r_ls.empty:
        r_base_dict["long_short"] = r_ls
    if enable_ew and not r_ew.empty:
        r_base_dict["equiweights"] = r_ew
    hedge_costs = compute_hedge_costs_annual(strategy_dfs, r_base_dict)
    log_phase_end("5", "estrategias de opciones", t5)

    dump_phase_excel(cfg, "fase5_estrategias.xlsx", {
        **{k: v for k, v in strategy_dfs.items()},
        "Costes_Anuales": hedge_costs,
    })

    # ---------------- FASE 6 ----------------
    t6 = log_phase_start("6", "métricas")
    returns_dict: Dict[str, pd.Series] = {
        "Benchmark": bench_returns_monthly,
        "LO": r_lo,
    }
    if enable_ls and not r_ls.empty:
        returns_dict["LS"] = r_ls
    if enable_ew and not r_ew.empty:
        returns_dict["EW"] = r_ew
    returns_dict["LO_PP"] = strategy_dfs["PP_long_only"]["r_estrategia"]
    returns_dict["LO_CC"] = strategy_dfs["CC_long_only"]["r_estrategia"]
    returns_dict["LO_Col"] = strategy_dfs["Collar_long_only"]["r_estrategia"]
    if enable_ls and "PP_long_short" in strategy_dfs:
        returns_dict["LS_PP"] = strategy_dfs["PP_long_short"]["r_estrategia"]
        returns_dict["LS_CC"] = strategy_dfs["CC_long_short"]["r_estrategia"]
        returns_dict["LS_Col"] = strategy_dfs["Collar_long_short"]["r_estrategia"]
    if enable_ew and "PP_equiweights" in strategy_dfs:
        returns_dict["EW_PP"] = strategy_dfs["PP_equiweights"]["r_estrategia"]
        returns_dict["EW_CC"] = strategy_dfs["CC_equiweights"]["r_estrategia"]
        returns_dict["EW_Col"] = strategy_dfs["Collar_equiweights"]["r_estrategia"]
    hedge_ratio_dict = {"LO": hedge_lo}
    if enable_ls and not hedge_ls.empty:
        hedge_ratio_dict["LS"] = hedge_ls
    if enable_ew and not hedge_ew.empty:
        hedge_ratio_dict["EW"] = hedge_ew

    # ---- Alineación común de fecha de inicio ----
    # reporting.alignment ∈ {null, "first_beta", "first_full_window", "<YYYY-MM-DD>"}
    # null            → cada serie empieza cuando puede (comportamiento original)
    # first_beta      → primera fecha con β disponible (incluye short_window=True)
    # first_full_window → primera fecha con ventana de β completa
    # YYYY-MM-DD     → fecha custom
    rcfg = cfg.get("reporting", {})
    alignment = rcfg.get("alignment")
    cutoff_alignment: Optional[pd.Timestamp] = None
    if alignment:
        if alignment == "first_beta":
            cands_min = [df.index.min() for df in hedge_ratio_dict.values()
                         if df is not None and not df.empty]
            cutoff_alignment = min(cands_min) if cands_min else None
        elif alignment == "first_full_window":
            def _first_full(beta_df: pd.DataFrame):
                if (beta_df is None or beta_df.empty
                        or "flag_short_window" not in beta_df.columns):
                    return None
                stable = beta_df.index[~beta_df["flag_short_window"].astype(bool)]
                return stable[0] if len(stable) else None
            cands = [_first_full(df) for df in hedge_ratio_dict.values()]
            cands = [c for c in cands if c is not None]
            cutoff_alignment = max(cands) if cands else None
        else:
            try:
                cutoff_alignment = pd.Timestamp(alignment)
            except Exception:
                logger.warning(
                    f"[FASE 6] reporting.alignment={alignment!r} no parseable; "
                    "se ignora.")

        if cutoff_alignment is not None:
            logger.info(
                f"[FASE 6 | alineación] reporting.alignment={alignment!r} "
                f"→ cutoff={cutoff_alignment.date()} aplicado a TODAS las series."
            )
            def _apply_cutoff(v: pd.Series) -> pd.Series:
                if v.empty or not isinstance(v.index, pd.DatetimeIndex):
                    return v
                return v[v.index >= cutoff_alignment]
            returns_dict = {k: _apply_cutoff(v) for k, v in returns_dict.items()}

    # Métricas en periodo COMPLETO (incluye warm-up).
    metrics_full = compute_metrics(returns_dict,
                                   rf_df["rf_cont_monthly"],
                                   hedge_ratio_dict,
                                   strategy_dfs)

    # Métricas en periodo ESTABLE (post warm-up): empieza en la primera
    # fecha donde flag_short_window=False para el análisis "más tardío"
    # (max entre LO y LS), garantizando que ambas series tengan ventana
    # completa de 36m.
    rcfg = cfg.get("reporting", {})
    do_stable = bool(rcfg.get("exclude_short_window_metrics", False))
    cutoff_stable: Optional[pd.Timestamp] = None
    metrics_stable: Optional[pd.DataFrame] = None
    if do_stable:
        def _first_stable(beta_df: pd.DataFrame) -> Optional[pd.Timestamp]:
            if beta_df is None or beta_df.empty \
                    or "flag_short_window" not in beta_df.columns:
                return None
            stable_idx = beta_df.index[~beta_df["flag_short_window"].astype(bool)]
            return stable_idx[0] if len(stable_idx) else None

        c_lo = _first_stable(hedge_lo)
        c_ls = _first_stable(hedge_ls) if (
            enable_ls and not hedge_ls.empty) else None
        if c_lo is not None and c_ls is not None:
            cutoff_stable = max(c_lo, c_ls)
        elif c_lo is not None:
            cutoff_stable = c_lo
        elif c_ls is not None:
            cutoff_stable = c_ls
        if cutoff_stable is not None:
            logger.info(f"[FASE 6] periodo estable: cutoff={cutoff_stable.date()} "
                        "(primera fecha con ventana β completa de 36m).")
            metrics_stable = compute_metrics(returns_dict,
                                             rf_df["rf_cont_monthly"],
                                             hedge_ratio_dict,
                                             strategy_dfs,
                                             cutoff_date=cutoff_stable)
        else:
            logger.warning("[FASE 6] no se pudo determinar cutoff estable; "
                           "se omiten métricas del periodo estable.")

    metrics = metrics_full  # alias para compatibilidad con write_excel
    log_phase_end("6", "métricas", t6)

    fase6_sheets: Dict[str, pd.DataFrame] = {
        "Resumen_Metricas_full": metrics_full,
        "Retornos_Series": pd.DataFrame(
            {k: v for k, v in returns_dict.items()}
        ),
    }
    if metrics_stable is not None:
        fase6_sheets["Resumen_Metricas_estable"] = metrics_stable
        fase6_sheets["Cutoff_Estable"] = pd.DataFrame(
            [{"cutoff_date": cutoff_stable.date().isoformat(),
              "definicion": "primera fecha con flag_short_window=False"
                            " en LO y LS"}]
        )
    dump_phase_excel(cfg, "fase6_metricas.xlsx", fase6_sheets)

    # ---------------- OUTPUT ----------------
    t7 = log_phase_start("OUT", "Excel")

    # Helper: aplica el cutoff de alineación a un DataFrame/Series con
    # DatetimeIndex (no toca tablas por ticker como Precios_Historicos).
    def _aligned(obj):
        if cutoff_alignment is None or obj is None:
            return obj
        if isinstance(obj, (pd.DataFrame, pd.Series)) \
                and isinstance(obj.index, pd.DatetimeIndex):
            return obj[obj.index >= cutoff_alignment]
        return obj

    # Tabla retornos cartera — TODAS las series alineadas al cutoff común
    bench_aligned = _aligned(bench_returns_monthly)
    r_lo_aligned = _aligned(r_lo)
    rf_aligned = rf_df["rf_cont_monthly"].reindex(r_lo_aligned.index)
    portfolio_returns_cols = {
        "r_LO": r_lo_aligned,
        "r_benchmark": bench_aligned,
        "rf_mensual": rf_aligned,
    }
    if enable_ls and not r_ls.empty:
        portfolio_returns_cols["r_LS"] = _aligned(r_ls)
    if enable_ew and not r_ew.empty:
        portfolio_returns_cols["r_EW"] = _aligned(r_ew)
    portfolio_returns = pd.DataFrame(portfolio_returns_cols)

    # ---- Inyección de fila t₀ (1 mes antes del cutoff) ----
    # Sirve como punto de partida visual para wealth y gráficos.
    # NO afecta a métricas (que usan returns_dict sin t₀).
    if cutoff_alignment is not None and not portfolio_returns.empty:
        t0_date = cutoff_alignment - pd.offsets.MonthEnd(1)
        t0_row = pd.DataFrame(
            {col: [0.0] for col in portfolio_returns.columns},
            index=pd.DatetimeIndex([t0_date], name=portfolio_returns.index.name),
        )
        portfolio_returns = pd.concat([t0_row, portfolio_returns]).sort_index()
        logger.info(
            f"[OUT] Fila t₀={t0_date.date()} añadida con r=0 (wealth base)."
        )

    portfolio_returns["wealth_LO"] = (
        (1.0 + portfolio_returns["r_LO"]).cumprod() * INITIAL_CAPITAL
    )
    if "r_LS" in portfolio_returns:
        portfolio_returns["wealth_LS"] = (
            (1.0 + portfolio_returns["r_LS"]).cumprod() * INITIAL_CAPITAL
        )
    if "r_EW" in portfolio_returns:
        portfolio_returns["wealth_EW"] = (
            (1.0 + portfolio_returns["r_EW"]).cumprod() * INITIAL_CAPITAL
        )
    portfolio_returns["wealth_benchmark"] = (
        (1.0 + portfolio_returns["r_benchmark"]).cumprod() * INITIAL_CAPITAL
    )
    portfolio_returns["excess_LO"] = (
        portfolio_returns["r_LO"] - portfolio_returns["rf_mensual"]
    )
    if "r_LS" in portfolio_returns:
        portfolio_returns["excess_LS"] = (
            portfolio_returns["r_LS"] - portfolio_returns["rf_mensual"]
        )
    if "r_EW" in portfolio_returns:
        portfolio_returns["excess_EW"] = (
            portfolio_returns["r_EW"] - portfolio_returns["rf_mensual"]
        )

    # Recortar las hojas de estrategia y hedge_ratio al cutoff común;
    # luego inyectar fila t₀ en cada estrategia (wealth_acumulado base).
    def _prepend_t0_strategy(df: pd.DataFrame) -> pd.DataFrame:
        if df is None or df.empty or cutoff_alignment is None:
            return df
        t0_date = cutoff_alignment - pd.offsets.MonthEnd(1)
        # Fila t₀ con todos los retornos en 0, wealth = capital inicial,
        # cobertura no aplicada, y NaN/0 en strikes/precios.
        zero_cols = ["r_cartera_base", "r_estrategia",
                      "beta_mes", "abs_beta_mes",
                      "n_contratos", "prima_pagada_USD", "prima_cobrada_USD",
                      "payoff_opcion_USD", "prima_neta_USD",
                      "coste_pct_cartera"]
        nan_cols = ["s_inicio_mes", "s_fin_mes", "K_put_efectiva",
                     "K_call_efectiva", "sigma_vix"]
        row_data = {}
        for col in df.columns:
            if col == "wealth_acumulado":
                row_data[col] = INITIAL_CAPITAL
            elif col == "direccion":
                row_data[col] = "t0_base"
            elif col == "cobertura_aplicada":
                row_data[col] = False
            elif col == "motivo":
                row_data[col] = "fila_t0"
            elif col == "opcion_ITM" or col == "meses_beta_negativa":
                row_data[col] = False
            elif col in zero_cols:
                row_data[col] = 0
            elif col in nan_cols:
                row_data[col] = np.nan
            else:
                row_data[col] = np.nan
        t0_row = pd.DataFrame([row_data], index=pd.DatetimeIndex(
            [t0_date], name=df.index.name))
        return pd.concat([t0_row, df]).sort_index()

    strategy_dfs_aligned = {
        k: _prepend_t0_strategy(_aligned(v))
        for k, v in strategy_dfs.items()
    }

    all_data = {
        "precios_mensuales": monthly_px,
        "retornos_mensuales": monthly_returns_with_meta,
        "weights_long_only": weights_lo,
        "meta_long_only": meta_lo,
        "weights_long_short": weights_ls,
        "meta_long_short": meta_ls,
        "weights_ew": weights_ew,
        "portfolio_returns": portfolio_returns,
        "hedge_ratio": _aligned(hedge_combined),
        "bsm_pricing": df_bsm,
        "strategy_dfs": strategy_dfs_aligned,
        "hedge_costs": hedge_costs,
        "metrics": metrics,
        "metrics_full": metrics_full,
        "metrics_stable": metrics_stable,
        "cutoff_stable": cutoff_stable,
        "cutoff_alignment": cutoff_alignment,
    }
    write_excel(all_data, cfg)
    log_phase_end("OUT", "Excel", t7)

    elapsed = time.perf_counter() - t_global
    logger.info(f"=== Pipeline completo en {elapsed:.1f}s ===")


if __name__ == "__main__":
    main()
