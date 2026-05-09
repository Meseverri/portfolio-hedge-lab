# TFG_V2 — Backtest Markowitz + Equiweights con cobertura por opciones

Pipeline cuantitativo en Python que evalúa, sobre el universo S&P 500 point-in-time, una cartera Markowitz Long-Only y una cartera Equiweights (1/n) con tres estrategias de cobertura mensuales (Protective Put, Covered Call, Collar) dimensionadas por el hedge ratio rolling de cada cartera frente al benchmark.

**Versión del pipeline:** 1.0.0
**Output principal:** `output/quant_results.xlsx` (consolidado) + `output/debug/*.xlsx` (intermedios por fase)
**Documentación metodológica:** [`docs/METODOLOGIA.md`](docs/METODOLOGIA.md)
**Casos límite y fallbacks:** [`docs/CASOS_LIMITE.md`](docs/CASOS_LIMITE.md)
**Reglas vinculantes del proyecto:** [`docs/rules.md`](docs/rules.md)

---

## Series finales (9 totales)

```
Benchmark | LO | EW | LO_PP | LO_CC | LO_Col | EW_PP | EW_CC | EW_Col
```

- **Benchmark:** retorno mensual del S&P 500 (`^GSPC`).
- **LO:** Markowitz Long-Only con μ_target = 12·r_bench(t).
- **EW:** Equiweights (1/n del universo elegible cada mes).
- **{LO, EW}_{PP, CC, Col}:** cada cartera base con cobertura por opciones SPX.

Todas las series se reportan **alineadas al primer mes con β rolling disponible** (≈ 2012-01-31 con `start_date=2010-01-01`).

---

## Requisitos

- Python 3.11
- Dependencias en `requirements.txt`:
  - `pandas`, `numpy`, `scipy`
  - `yfinance`, `requests` (Fase 0, descargas)
  - `openpyxl`, `pyarrow` (Excel y parquet)

### Instalación

```bash
# Desde la raíz del proyecto:
python -m venv .venv
.venv\Scripts\activate          # PowerShell / cmd
# o:  source .venv/Scripts/activate   # Git Bash

pip install -r requirements.txt
```

### Variables de entorno opcionales

```bash
# Para descargar tipo libre de riesgo desde FRED (DGS1MO):
FRED_API_KEY=tu_clave_aqui
```

Si no se define, el pipeline usa la caché parquet existente o aborta con mensaje claro si no la hay.

---

## Estructura del proyecto

```
TFG_V2/
├── config.json                 ← configuración única del pipeline
├── quant_pipeline.py           ← script principal (un solo fichero)
├── requirements.txt
├── README.md
├── docs/
│   ├── METODOLOGIA.md          ← teoría, fórmulas, decisiones metodológicas
│   ├── CASOS_LIMITE.md         ← inventario de fallbacks y errores
│   ├── rules.md                ← reglas vinculantes del proyecto
│   ├── prompt.txt              ← spec original (referencia)
│   └── prompt_webapp.txt       ← spec para visualización web (futuro)
├── data/
│   ├── metadata/
│   │   └── sp500_jan1_2010_2026_combined.csv   ← universo point-in-time
│   └── raw/
│       ├── {TICKER}.parquet                    ← cache precios diarios
│       ├── ^GSPC.parquet                       ← benchmark
│       ├── ^VIX.parquet                        ← volatilidad
│       ├── DGS1MO.parquet                      ← tipo libre de riesgo
│       └── spx_historical_dividend.csv         ← opcional
├── logs/
│   ├── pipeline.log                            ← log de ejecución
│   └── missing_tickers.txt                     ← tickers no descargables
├── output/
│   ├── quant_results.xlsx                      ← consolidado final
│   └── debug/
│       ├── fase0_carga_datos.xlsx
│       ├── fase1_retornos_mensuales.xlsx       ← incluye Outliers_Filtrados
│       ├── fase2_markowitz.xlsx                ← Pesos_LO + Pesos_EW + r_port_*
│       ├── fase3_hedge_ratio.xlsx              ← β para LO y EW
│       ├── fase4_bsm.xlsx                      ← precios y deltas BSM
│       ├── fase5_estrategias.xlsx              ← 6 hojas de estrategia
│       ├── fase6_metricas.xlsx                 ← Resumen_Metricas (full + estable)
│       └── _outliers_diagnostico.xlsx          ← clasificación de outliers
└── scripts/
    └── diagnostico_outliers.py                 ← genera el Excel de outliers
```

---

## Cómo ejecutar

### Primera ejecución (descarga + Markowitz completo)

```bash
python quant_pipeline.py
```

Tarda **~30 minutos** la primera vez (descarga ~700 tickers desde yfinance + optimización Markowitz mes a mes desde 2010).

### Iteraciones rápidas (con caché)

```bash
python quant_pipeline.py --skip-all
```

Tarda **~15 segundos**. Lee:
- Precios de `data/raw/*.parquet`.
- Pesos de `output/debug/fase2_markowitz.xlsx`.
- Recomputa Fases 3-6 (rápidas).

### Flags disponibles

| Flag | Efecto |
|---|---|
| `--skip-downloads` | Fase 0 lee solo cache (no contacta yfinance/FRED). Aborta si falta cache. |
| `--skip-markowitz` | Lee pesos LO/EW de `fase2_markowitz.xlsx` (omite optimización Markowitz). Si EW no está en cache, se computa al vuelo. |
| `--skip-all` | Combina los dos anteriores. **Uso típico para iterar sobre toggles de cobertura/filtros.** |
| `--filter-mode=<m>` | Sobrescribe `data.outlier_filter_mode`. `m ∈ {none, base, robust}`. |
| `--help` | Muestra ayuda. |

### Ejemplos de uso

```bash
# Iterar sobre toggle de cobertura (rápido, no requiere re-Markowitz):
python quant_pipeline.py --skip-all

# Análisis de sensibilidad sin filtro de outliers (vista cruda):
python quant_pipeline.py --skip-all --filter-mode=none

# Variante robusta (filtra también movimientos reales extremos):
python quant_pipeline.py --skip-all --filter-mode=robust

# Pipeline completo desde cero (re-descarga, re-Markowitz):
python quant_pipeline.py
```

---

## Configuración (`config.json`)

### Toggles principales

```json
{
  "start_date": "2010-01-01",
  "end_date": "today",

  "portfolio": {
    "lookback_months": 12,
    "rebalance_freq": "ME",
    "enable_long_short": false,         ← LS desactivado por construcción
    "enable_equiweights": true,         ← EW activo (paralela a LO)
    "long_only": { "weight_min": 0.0, "weight_max": 1.0 }
  },

  "options": {
    "put_strike_pct": 0.95,
    "call_strike_pct": 1.05,
    "contract_multiplier": 100,
    "transaction_cost_bps": 0,
    "coverage_in_short_window": "scaled",  ← cobertura escalada en warm-up β
    "beta_window_full": 36,
    "beta_window_min": 12
  },

  "data": {
    "outlier_filter_mode": "base",       ← filtra A+B+D, mantiene Cat C
    "outlier_diagnostic_file": "output/debug/_outliers_diagnostico.xlsx"
  },

  "reporting": {
    "alignment": "first_beta",           ← todas las series desde 2012-01-31
    "exclude_short_window_metrics": true ← genera tabla Estable adicional
  }
}
```

### Toggles clave explicados

| Clave | Efecto |
|---|---|
| `coverage_in_short_window` | `scaled` (default) = sizing crece de 0% a 100% durante warm-up β. `skip` = no cobertura. `full` = sizing pleno desde día 1. |
| `outlier_filter_mode` | `base` (default) = filtra A+B+D. `none` = sin filtro. `robust` = también filtra C. |
| `reporting.alignment` | `first_beta` (default) = corte 2012-01-31. `first_full_window` = corte 2014-01-31. `null` = sin corte. |

---

## Flujo de trabajo recomendado

### Iteración rápida sobre cobertura

```bash
# 1. Ejecutar una vez completo para generar caché:
python quant_pipeline.py

# 2. Iterar:
# Editar config.json (ej. cambiar coverage_in_short_window: "scaled" → "full")
python quant_pipeline.py --skip-all
# Inspeccionar output/quant_results.xlsx
# Cerrar Excel y volver a iterar
```

### Análisis de sensibilidad

```bash
# Ejecutar 3 escenarios y comparar:
python quant_pipeline.py --skip-all --filter-mode=none      # crudo
python quant_pipeline.py --skip-all --filter-mode=base      # principal
python quant_pipeline.py --skip-all --filter-mode=robust    # robusto
# Cada run sobrescribe output/quant_results.xlsx — guarda copias
# manualmente si necesitas comparar.
```

### Diagnóstico de outliers (antes de cambiar el filtro)

```bash
python scripts/diagnostico_outliers.py
# Inspeccionar output/debug/_outliers_diagnostico.xlsx
# Solo después de revisar la clasificación, ejecutar el pipeline con
# --filter-mode=base o robust.
```

---

## Salida — qué hay en cada Excel

### `output/quant_results.xlsx` (consolidado)

| Hoja | Contenido |
|---|---|
| `README` | Volcado de `config.json` con explicación de cada parámetro |
| `Precios_Historicos` | Precios mensuales de todos los tickers + benchmark |
| `Retornos_Mensuales` | Retornos mensuales por ticker |
| `Pesos_LongOnly` | Pesos LO mes a mes + columna `fallback` (analytical/slsqp/gmv/equiweights) |
| `Pesos_Equiweights` | Pesos EW (1/n_eligible cada mes) |
| `Retornos_Cartera` | r y wealth de Benchmark, LO, EW, rf — **alineados al cutoff** |
| `Hedge_Ratio` | β rolling 36m de LO y EW vs benchmark |
| `BSM_Pricing` | Precios y griegas de put/call mensuales (ATM ±5%) |
| `LO_PP`, `LO_CC`, `LO_Col` | Estrategias sobre Markowitz |
| `EW_PP`, `EW_CC`, `EW_Col` | Estrategias sobre Equiweights |
| `Costes_Cobertura` | Resumen anual de primas y payoffs |
| `Resumen_Metricas` | Tabla métrica × serie (CAGR, Sharpe, MaxDD, Drag, etc.) |
| `Resumen_Metricas_Estable` | Misma tabla recortada al periodo post warm-up (cutoff=2014-01-31) |
| `Cutoff_Estable` | Documentación del cutoff y su justificación |

### Excels intermedios `output/debug/`

Uno por fase, escritos al terminar cada fase. Útiles para:
- Auditoría granular si el pipeline crashea.
- Inspección de outliers filtrados (`fase1_retornos_mensuales.xlsx → Outliers_Filtrados`).
- Validación de pesos Markowitz mes a mes (`fase2_markowitz.xlsx → Meta_LO`).

---

## Documentación adicional

| Documento | Para qué |
|---|---|
| [`docs/METODOLOGIA.md`](docs/METODOLOGIA.md) | Fórmulas, decisiones metodológicas, justificación bibliográfica. **Lectura obligatoria antes del TFG.** |
| [`docs/CASOS_LIMITE.md`](docs/CASOS_LIMITE.md) | Inventario de >35 puntos del pipeline donde puede degradar/abortar, con severidad y trazabilidad. |
| [`docs/rules.md`](docs/rules.md) | 12 reglas vinculantes del proyecto (cuándo se filtran datos, cómo se documenta, etc.). |
| [`docs/prompt.txt`](docs/prompt.txt) | Spec original del pipeline (referencia). |

---

## Limitaciones conocidas (para el TFG)

1. **Survivorship bias residual** (~21% de tickers en `missing_tickers.txt`) — yfinance no devuelve datos consistentes para algunos tickers deslistados.
2. **Concentración Markowitz en ventanas cortas** — durante 2011-2013 el optimizador concentra en 5-7 nombres con peso máximo > 30%. Documentado como limitación inherente, NO se corrige con weight cap (regla R12).
3. **Long-Short estructuralmente trivial** — bajo `net=1, gross≤1` la cartera LS degenera a equiweights. Por eso `enable_long_short=false` por defecto.
4. **Cobertura escalada en warm-up β** — los primeros ~24 meses post-cutoff tienen sizing parcial (0-100%) hasta que la β tiene ventana completa. Reportar tanto vista "full" como "Estable".

---

## Solución de problemas

| Síntoma | Causa | Solución |
|---|---|---|
| `PermissionError: output\quant_results.xlsx` | Excel está abierto | Cerrar Excel y reejecutar |
| `RuntimeError: --skip-markowitz: no existe ...` | Cache no generada | Ejecutar una vez sin `--skip-markowitz` |
| `RuntimeError: VIX caché ausente` con `--skip-downloads` | Falta `data/raw/^VIX.parquet` | Ejecutar una vez sin `--skip-downloads` |
| `outlier_filter_mode=base requiere ...` | Falta Excel diagnóstico | Ejecutar `python scripts/diagnostico_outliers.py` |
| β extremas en 2012-2013 | Warm-up de β rolling con n<36 | Esperado; ver `coverage_in_short_window` en METODOLOGIA |

---

## Contacto y atribución

Pipeline desarrollado para TFG en finanzas cuantitativas.
Spec original: `docs/prompt.txt` (versión 1.0.0).
