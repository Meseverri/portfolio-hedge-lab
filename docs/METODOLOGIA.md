# Documentación metodológica — `quant_pipeline.py`

Versión del script: **1.0.0**
Última actualización del documento: 2026-05-06

---

## 1. Objetivo del pipeline

Reescritura desde cero de un backtest de carteras Markowitz (long-only y long-short) sobre el universo S&P 500 point-in-time, con superposición de tres estrategias de opciones (Protective Put, Covered Call, Collar) dimensionadas por hedge ratio rolling de la cartera frente al benchmark.

Salida: `output/quant_results.xlsx` consolidado + Excels intermedios por fase en `output/debug/` para validación.

## 2. Principio rector — **NO Forward-Looking**

> En cualquier fecha `t`, sólo se usan datos disponibles hasta `t` (inclusive).

Cada función con corte temporal lleva un comentario `# [NO-FL: datos hasta t]`. Concretamente:

| Decisión en `t` | Datos usados | Aplicación |
|---|---|---|
| Pesos Markowitz `w(t)` | retornos `[t-12m, t]` | aplicados a `r(t+1)` |
| Hedge ratio `β(t)` | `r_port`, `r_bench` `[t-36m, t]` | shift(1) → sizing del mes `t+1` |
| BSM `(σ, r, q)` | valores de `t-1` | precio de opción comprada/vendida en `t` |

## 3. Universo point-in-time

- Fuente: `data/metadata/sp500_jan1_2010_2026_combined.csv`.
- Snapshot por **año natural**: `{año: [tickers]}`.
- En cada rebalanceo `t`, el universo elegible es el snapshot del año de `t`.
- Tickers que entran o salen del índice se reflejan en el siguiente cambio de año.
- Evita survivorship bias.

## 4. Datos de mercado

| Serie | Fuente | Frecuencia | Detalle |
|---|---|---|---|
| Precios acciones | yfinance, `Adj Close` | diario → mensual `last()` | cache parquet |
| Benchmark `^GSPC` | yfinance | diario → mensual `last()` | cache parquet |
| Volatilidad σ | yfinance `^VIX` | mensual `Close/100` | implícita anualizada |
| Tipo libre de riesgo | FRED `DGS1MO` | mensual | `r_c = ln(1+r%/100)/12`; ffill si FRED no responde |
| Dividend yield `q` | `data/raw/spx_historical_dividend.csv` opcional | mensual | trailing-12m / spot; 0.0 si no hay fichero |

**No fallback estático** en ningún parámetro — todo se loguea en `pipeline.log`.

## 5. Fase 1 — Mensualización y retornos

```python
monthly_px = prices.resample("ME").last()
monthly_returns = monthly_px.pct_change()
```

Verificación de completitud del benchmark; meses faltantes loguados como `[WARNING] Benchmark sin datos en: ...`.

## 5.1 Tratamiento de retornos extremos y control de calidad de datos

Esta sección documenta el tratamiento de retornos mensuales atípicos detectados en la fuente de datos (yfinance). El principio rector es: **ninguna observación se filtra sin trazabilidad documentada**.

### Principio metodológico

> El filtro de outliers **no se aplica de forma mecánica** sobre todo `|r|>1.0`. Cada outlier se clasifica según su origen real (dato inválido / evento mal ajustado / movimiento real verificable / dudoso) y se aplica una decisión metodológica que depende de la categoría. Los movimientos reales de mercado **no se consideran errores** y se mantienen en el modelo base.

### Procedimiento de auditoría

Antes de cualquier filtro definitivo se ejecuta `scripts/diagnostico_outliers.py`, que produce `output/debug/_outliers_diagnostico.xlsx` con 9 hojas:

| Hoja | Contenido |
|---|---|
| `Outliers_Completos` | Cada outlier con metadatos completos (precios anterior/actual/posterior, volumen, sector, listado en fecha, evento corporativo, ratio P_max/P_min, saltos diarios) |
| `Resumen_por_Ticker` | Agregado por ticker con categoría dominante y decisión |
| `Resumen_por_Mes` | Concentración temporal con desglose por categoría |
| `Cat_A_Datos_Invalidos` | Outliers clasificados como datos corruptos |
| `Cat_B_Eventos_Mal_Ajust` | Eventos corporativos no ajustados |
| `Cat_C_Movimientos_Reales` | Movimientos extremos reales verificables |
| `Cat_D_Dudosos` | Casos sin evidencia concluyente |
| `Sept_2012_Diagnostico` | Análisis específico del periodo 2011-Q3 a 2013-Q1 |
| `Decisiones_Metodologicas` | Tabla de reglas con criterio, decisión y justificación |

### Categorías y decisiones

**A — Dato inválido / corrupto**
Patrón inequívoco de reuso de ticker tras delisting (M&A, LBO, quiebra). yfinance devuelve datos años después del fin de cotización con precios oscilando entre el último cierre real y un valor residual fantasma. Verificación:
- `ratio P_max/P_min > 100x` AND `saltos diarios bidireccionales > 5`, **o**
- Activo NO listado en fecha (verificación cruzada CSV anual + serie diaria) + evento corporativo M&A/LBO/merger/quiebra documentado, **o**
- `ratio > 1000x` (físicamente incompatible con un componente del SPX).

→ Decisión: `filtrar_como_dato_invalido`. **Modelo base y modelo robusto.**

**B — Evento corporativo mal ajustado**
Splits, spin-offs, reverse-splits, dividendos especiales o cambios de ticker sin ajuste retroactivo en la serie.
- `evento_tipo ∈ {spin-off, reverse_split, reorg}`, **o**
- `10 < ratio ≤ 1000` con saltos globales `< 3` (consistente con split sin ajustar).

→ Decisión: `filtrar_por_evento_corporativo_mal_ajustado`. **Modelo base y modelo robusto.**

**C — Movimiento real extremo**
Activo listado en fecha (verificable por CSV de universo o continuidad de serie diaria), ventana local ±30 días sin saltos extremos, evento documentable (squeeze, IPO, anuncio corporativo, sector rally).

→ Decisión: `mantener_en_modelo_base`. **Solo se filtra en modelo robusto explícitamente etiquetado.**

Ejemplos en el periodo 2010-2026: GME 2021-01 (short squeeze), MRNA 2020-11 (vacuna COVID), PLTR 2020-11 (post-IPO), SMCI 2023-05 (boom IA), CVNA 2023-01, NKTR 2025-06.

**D — Caso dudoso**
Evidencia incompleta o contradictoria. Por prudencia se filtra en modelo base; en variante robusta exhaustiva podría re-evaluarse.

→ Decisión: `filtrar_por_prudencia_caso_dudoso`. **Modelo base.**

### Tabla resumen del periodo 2010-01 a 2026-04

| Categoría | Outliers | Tickers afectados | Acción modelo base |
|---|---:|---:|---|
| A — Dato inválido | 56 | 9 | filtrar |
| B — Evento mal ajustado | 20 | 13 | filtrar |
| C — Movimiento real | 15 | 11 | **mantener** |
| D — Dudoso | 3 | 3 | filtrar (prudencial) |
| **Total** | **94** | **34** | — |

### Configuración

El modelo base se controla desde `config.json`:
```json
"data": {
  ...,
  "outlier_threshold": 1.0,
  "outlier_diagnostic_file": "output/debug/_outliers_diagnostico.xlsx"
}
```
Cuando se implemente el filtro, leerá del Excel de diagnóstico la columna `decision_metodologica` y aplicará exactamente las decisiones auditadas. Si el Excel no existe, el pipeline aborta y emite mensaje claro pidiendo ejecutar primero `scripts/diagnostico_outliers.py`.

### Modelo robusto vs modelo base

- **Modelo base** (default): filtra A + B + D. Mantiene C (movimientos reales).
- **Modelo robusto** (opt-in vía toggle `"reporting": {"variant_robust": true}`): filtra A + B + C + D. Útil para sensibilidad metodológica en el TFG.

Ambos modelos producen su propia tabla de métricas para comparación.

### Justificación bibliográfica

- **Bali, Engle & Murray (2016)** *"Empirical Asset Pricing"* — capítulo 3 dedicado a detección y tratamiento de outliers.
- **López de Prado (2018)** *"Advances in Financial Machine Learning"* — §8: trimming/winsorization obligatorio antes de cualquier estimador rolling.
- **Fama & French (1993, 2015)** — exclusión de retornos extremos vinculados a eventos corporativos especiales.

## 6. Fase 2 — Optimización Markowitz rolling

### Parámetros (config.json)

| Parámetro | LO | LS |
|---|---|---|
| `weight_min` | 0.0 | -1.0 |
| `weight_max` | 1.0 | 1.0 |
| `net_exposure` | 1.0 | 1.0 |
| `gross_exposure_max` | — | 1.0 |
| `lookback_months` | 12 | 12 |
| `rebalance_freq` | "ME" (mensual) | "ME" |

⚠️ **Nota crítica sobre la LS**: las restricciones `sum(w)=1` AND `sum(|w|)≤1` implican matemáticamente `w_i ≥ 0` ∀ i. La cartera LS es **estructuralmente equivalente a una long-only**. El optimizador permite slack numérico (~1e-4) pero los pesos quedan esencialmente no-negativos.

### Cascada de solver — `_solve_markowitz`

1. **Solución analítica de Merton** (cerrada): si los pesos resultantes respetan `[lb, ub]` y `sum(|w|) ≤ gross_max`, se acepta tras corrección aditiva para forzar `sum(w)=1`.
2. **SLSQP warm-start** desde la analítica recortada: minimiza `½·wᵀΣw` con restricciones de igualdad (`sum=1`, `wᵀμ=target`) y desigualdad (`gross≤1` aproximado vía `√(w²+ε²)` con ε=1e-4).
3. **GMV analítica**: `w = (Σ⁻¹·1) / (1ᵀ·Σ⁻¹·1)`. Se aplica si μ_target ∉ [μ_min, μ_max].
4. **Equipesos** (`1/n`): último recurso si todo lo anterior falla.

Cada fallback distinto de "analytical" se loguea: `[FASE 2 | loop] {fecha} {modo}: fallback={tipo}, motivo={texto}`.

### μ y Σ

- `μ = mean(retornos[t-12m, t]) × 12` (anualizado)
- `Σ = cov(retornos[t-12m, t]) × 12` (anualizado, ddof=1)
- **Sin EWMA, sin shrinkage** — covarianza muestral pura por spec.
- Si Σ es singular, `_sanitize_cov` la regulariza con un pequeño jitter en la diagonal.

### Target

- `target_anual = 12 × r_benchmark(t)` — el target cambia cada mes.
- Si el `target` excede `[min(μ), max(μ)]`, la cascada cae a GMV (target infeasible).

### Realización del retorno

```python
r_port(t+1) = sum_i w_i(t) × r_i(t+1)   # NO-FL
```

## 7. Fase 3 — Hedge ratio rolling

```python
β_t = Cov(r_port[t-36:t], r_bench[t-36:t]) / Var(r_bench[t-36:t])
```

- **Ventana**: 36 meses; `min_window=12` para arrancar antes con flag `short_window=True`.
- **β se calcula sobre la cartera SIN cobertura** (`r_lo`, `r_ls`), nunca sobre la cartera ya cubierta. Razón: si midieras β sobre la cartera ya cubierta tendrías circularidad (cobertura → β → cobertura).
- **Sin shrinkage, sin clipping** — valor crudo, incluso negativo o cercano a cero. Por spec.

### Calentamiento (warm-up) acumulado

```
Mes 1  (start_date)        ← primer precio mensual
Mes 13                     ← primer rebalance Markowitz (lookback=12)
Mes 14                     ← primer r_port realizado (shift NO-FL)
Mes 25                     ← primera β disponible (min_window=12) — flag short_window=True
Mes 49                     ← primera β con ventana completa (36m) — flag short_window=False
```

Los meses 1–24 NO tienen β y por tanto las estrategias de opciones quedan en `direccion="sin_cobertura"`, `motivo="beta_no_disponible"`. **No es información perdida**: matemáticamente no se puede calcular sin mirar al futuro.

### Interpretación del valor

| β | Significado | Acción de la cobertura |
|---|---|---|
| β > 1 | cartera más volátil que el SPX | cobertura estándar amplificada |
| β ≈ 1 | cartera réplica del índice | cobertura estándar |
| 0 < β < 1 | cartera menos volátil | cobertura estándar reducida |
| β = 0 | sin correlación | sin cobertura ese mes |
| β < 0 | cartera anti-correlacionada | cobertura **invertida** |

## 8. Fase 4 — Valoración Black-Scholes-Merton

Para cada mes `t`:

| Variable | Valor | Fuente |
|---|---|---|
| S | `^GSPC.close(t-1)` | mensual benchmark |
| K_put | `0.95 × S` | spec |
| K_call | `1.05 × S` | spec |
| T | `1/12` | vencimiento mensual |
| σ | `VIX(t-1) / 100` | implícita |
| r | `r_c(t-1) × 12` | FRED continuous |
| q | `dividend_yield(t-1)` | fichero local o 0 |

```
d1 = (ln(S/K) + (r - q + σ²/2)·T) / (σ·√T)
d2 = d1 - σ·√T
call = S·e^(-q·T)·N(d1) - K·e^(-r·T)·N(d2)
put  = K·e^(-r·T)·N(-d2) - S·e^(-q·T)·N(-d1)
delta_call =  e^(-q·T)·N(d1)
delta_put  = -e^(-q·T)·N(-d1)
```

Si σ no disponible para `t-1`, ffill desde último VIX válido (loguado).

## 9. Fase 5 — Estrategias de opciones con sizing por β

Seis series: `{LO, LS} × {PP, CC, Collar}`.

### Sizing

```
n = floor( |β_t| × Wealth_t / (S_t × 100) )
```

⚠️ **Importante**: la exposición nocional resultante es `n × S × 100 ≈ |β| × Wealth`. Con |β| > 1 la cobertura está apalancada; con |β| ≈ 3 la exposición es 3× el patrimonio, lo que para estrategias con short put/call puede generar `r_estrategia < -1` y wealth negativa.

### Dirección según signo de β

| β | Strategy | Dirección efectiva |
|---|---|---|
| β > 0 | PP | **comprar put** K=0.95×S |
| β > 0 | CC | **vender call** K=1.05×S |
| β > 0 | Collar | comprar put (0.95) + vender call (1.05) |
| β < 0 | PP | **comprar call** K=1.05×S (invertida) |
| β < 0 | CC | **vender put** K=0.95×S (invertida) |
| β < 0 | Collar | comprar call (1.05) + **vender put** (0.95) (invertida) |
| β = 0 o NaN | cualquiera | sin cobertura |

### Fórmulas de retorno

Con `S_fin = ^GSPC.close(último día hábil de t)` y `tc = transaction_cost_bps/10000`:

**Protective Put** (estándar β>0):
```
prima = n · put_price · 100 · (1 + tc)
payoff = n · max(K_put - S_fin, 0) · 100
r_PP(t) = r_cartera(t) + (payoff - prima) / Wealth_t
```

**Covered Call** (estándar β>0):
```
prima = n · call_price · 100 · (1 - tc)
payoff_cedido = n · max(S_fin - K_call, 0) · 100
r_CC(t) = r_cartera(t) + (prima - payoff_cedido) / Wealth_t
```

**Collar** (estándar β>0):
```
coste_neto = n · (put_price - call_price) · 100 · (1 + tc)
payoff_long = n · max(K_put - S_fin, 0) · 100
payoff_short = n · max(S_fin - K_call, 0) · 100
r_Col(t) = r_cartera(t) + (payoff_long - payoff_short - coste_neto) / Wealth_t
```

Para β<0 los strikes y precios efectivos se intercambian (ver tabla anterior). La dinámica de wealth:
```
Wealth_{t+1} = Wealth_t × (1 + r_estrategia(t))
```

## 10. Fase 6 — Métricas

Para 9 series: `Benchmark, LO, LS, LO_PP, LS_PP, LO_CC, LS_CC, LO_Col, LS_Col`.

| Métrica | Fórmula | Notas |
|---|---|---|
| Retorno_Total | `(1+r).prod() - 1` | acumulado |
| CAGR | `(1+R_total)^(12/n) - 1` | **NaN si wealth final ≤ 0** |
| Vol_Anual | `std(r) · √12` | ddof=1 |
| Sharpe_FRED | `mean(r-rf) / std(r-rf) · √12` | rf SIEMPRE de FRED, nunca 0 |
| MaxDD | `max(peak - wealth) / peak` | sobre wealth acumulado |
| Calmar | `CAGR / |MaxDD|` | NaN si CAGR no calculable |
| TE_mean / TE_std | `r_p - r_bench` | tracking error |
| Hedge_Ratio_medio | media de β rolling | de Fase 3 |
| Meses_dir_invertida | count `direccion=="invertida"` | sólo opciones |
| Meses_sin_cobertura | count `direccion=="sin_cobertura"` | sólo opciones |
| Coste_Total_Primas_USD | sum prima_pagada | sólo opciones |
| Drag_Total_Pct | `prima_neta / Wealth_inicial · 100` | sólo opciones |

## 11. Salida Excel

### Fichero consolidado: `output/quant_results.xlsx`

15 hojas según el spec original (README, Precios_Historicos, Retornos_Mensuales, Pesos_LongOnly, Pesos_LongShort, Retornos_Cartera, Hedge_Ratio, BSM_Pricing, 6 hojas de estrategia, Costes_Cobertura, Resumen_Metricas).

### Excels intermedios: `output/debug/`

| Fichero | Hojas | Útil para |
|---|---|---|
| `fase0_carga_datos.xlsx` | VIX, RF_FRED, Universo_por_anio, Benchmark_diario | validar fuentes externas |
| `fase1_retornos_mensuales.xlsx` | Precios_Mensuales, Retornos_Mensuales, Dividend_Yield | inspeccionar retornos por activo |
| `fase2_markowitz.xlsx` | Pesos_LO/LS, Meta_LO/LS, r_port_LO/LS | diagnosticar fallbacks, exposiciones |
| `fase3_hedge_ratio.xlsx` | Hedge_Combined, Hedge_LO, Hedge_LS | seguir β y flag short_window |
| `fase4_bsm.xlsx` | BSM_Pricing | verificar precios y deltas |
| `fase5_estrategias.xlsx` | 6 hojas estrategia + Costes_Anuales | costes, payoffs, dirección |
| `fase6_metricas.xlsx` | Resumen_Metricas, Retornos_Series | comparar series |

Los Excels intermedios se escriben **al finalizar cada fase** — si el pipeline crashea, las fases anteriores quedan inspeccionables.

## 12. Limitaciones metodológicas conocidas

1. **LS = long-only equivalente** por las restricciones `net=1, gross≤1`. Si quieres LS real necesitarías relajar `gross_exposure_max` (ej. 2.0 → permite 50% long + 50% short).
2. **β rolling con 12 obs es muy ruidosa**. Los flags `short_window=True` lo señalan. En sample pequeño la β puede tomar valores extremos no necesariamente representativos.
3. **Sizing `|β|·W/(S·100)` sin tope**. Con |β|>>1 puedes obtener carteras apalancadas que pueden quebrar (wealth ≤ 0). El spec lo permite explícitamente ("NUNCA shrinkear ni clipear la beta").
4. **Liquidación mensual de opciones europeas** sin rolling intra-mes. T=1/12 fijo.
5. **Sin transaction cost en stocks**, sólo en opciones (`transaction_cost_bps=0` por defecto en config).
6. **Dividend yield** sólo si fichero local; en su ausencia, q=0.
