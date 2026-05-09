# Documentación metodológica — `quant_pipeline.py`

Versión del script: **1.0.0**
Última actualización del documento: 2026-05-10

---

## 1. Objetivo del pipeline

Backtest de carteras sobre el universo S&P 500 point-in-time, con superposición de tres estrategias de opciones (Protective Put, Covered Call, Collar) dimensionadas por hedge ratio rolling de la cartera frente al benchmark.

### Carteras estudiadas (configuración actual)

| Cartera | Descripción | Estado |
|---|---|---|
| **LO** (Long-Only Markowitz) | Optimización media-varianza con `μ_target = 12·r_bench(t)` | ✅ Activa |
| **EW** (Equiweights) | 1/n del universo elegible cada mes (benchmark naive de comparación) | ✅ Activa |
| **LS** (Long-Short Markowitz) | Equivalente a long-only bajo `net=1, gross≤1`; descartado | ❌ Desactivada (`portfolio.enable_long_short: false`) |

### Coberturas por opciones (3 × 2 = 6 series)

Cada cartera base (LO y EW) recibe las **tres mismas estrategias** con la **misma heurística de sizing**:

```
LO ─┬── LO_PP   (Protective Put)
    ├── LO_CC   (Covered Call)
    └── LO_Col  (Collar)

EW ─┬── EW_PP
    ├── EW_CC
    └── EW_Col
```

Esto permite responder en el TFG la pregunta clave: *¿la cobertura por opciones aporta más valor sobre Markowitz que sobre 1/n?*

### Series finales (9 totales)

`Benchmark | LO | EW | LO_PP | LO_CC | LO_Col | EW_PP | EW_CC | EW_Col`

Salida: `output/quant_results.xlsx` consolidado + Excels intermedios por fase en `output/debug/` para validación.

## 2. Principio rector — **NO Forward-Looking**

> En cualquier fecha `t`, sólo se usan datos disponibles hasta `t` (inclusive).

Cada función con corte temporal lleva un comentario `# [NO-FL: datos hasta t]`. Concretamente:


| Decisión en `t`        | Datos usados                     | Aplicación                               |
| ---------------------- | -------------------------------- | ---------------------------------------- |
| Pesos Markowitz `w(t)` | retornos `[t-12m, t]`            | aplicados a `r(t+1)`                     |
| Hedge ratio `β(t)`     | `r_port`, `r_bench` `[t-36m, t]` | shift(1) → sizing del mes `t+1`          |
| BSM `(σ, r, q)`        | valores de `t-1`                 | precio de opción comprada/vendida en `t` |


## 3. Universo point-in-time

- Fuente: `data/metadata/sp500_jan1_2010_2026_combined.csv`.
- Snapshot por **año natural**: `{año: [tickers]}`.
- En cada rebalanceo `t`, el universo elegible es el snapshot del año de `t`.
- Tickers que entran o salen del índice se reflejan en el siguiente cambio de año.
- Evita survivorship bias.

## 4. Datos de mercado


| Serie                | Fuente                                          | Frecuencia                | Detalle                                            |
| -------------------- | ----------------------------------------------- | ------------------------- | -------------------------------------------------- |
| Precios acciones     | yfinance, `Adj Close`                           | diario → mensual `last()` | cache parquet                                      |
| Benchmark `^GSPC`    | yfinance                                        | diario → mensual `last()` | cache parquet                                      |
| Volatilidad σ        | yfinance `^VIX`                                 | mensual `Close/100`       | implícita anualizada                               |
| Tipo libre de riesgo | FRED `DGS1MO`                                   | mensual                   | `r_c = ln(1+r%/100)/12`; ffill si FRED no responde |
| Dividend yield `q`   | `data/raw/spx_historical_dividend.csv` opcional | mensual                   | trailing-12m / spot; 0.0 si no hay fichero         |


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

> No todo retorno extremo se considera erróneo. Los movimientos reales se conservan en el modelo base. Los datos inválidos se filtran cuando el precio no representa una cotización válida e invertible o cuando la serie presenta inconsistencias técnicas documentadas. En los casos dudosos se aplica un criterio prudencial, dejando constancia explícita de la incertidumbre.

### Distinción metodológica entre causa directa y contaminación general

Cada outlier se evalúa con **dos preguntas independientes**:

1. **¿Qué pasó EN esa fecha concreta?** (`causa_directa_outlier`) — solo se aceptan eventos coetáneos al outlier (±60 días) o causas de mercado documentables ese mes específico. Eventos posteriores **NO** son válidos como justificación directa.
2. **¿Qué patrón global tiene la serie?** (`causa_general_sospecha_serie`) — patrón estadístico/técnico de toda la serie del ticker (ratio P_max/P_min, saltos diarios bidireccionales, datos post-delisting). Esto justifica filtrar por **inconsistencia técnica**, sin atribuir el outlier puntual al evento corporativo posterior.

Ejemplo de aplicación correcta:

- **CPWR 2011-08** (r=+300%): el LBO de CPWR fue en dic-2014, **posterior** al outlier. La causa directa NO es "post-LBO". La justificación correcta es: *"Patrón estadístico no fiable en la serie completa: ratio P_max/P_min=122,500x con 15 saltos diarios bidireccionales. La serie está contaminada (probablemente por reuso del ticker tras el LBO posterior); aunque el outlier puntual es anterior, la serie no es input estadístico válido."*

### Procedimiento de auditoría

Antes de cualquier filtro definitivo se ejecuta `scripts/diagnostico_outliers.py`, que produce `output/debug/_outliers_diagnostico.xlsx` con 10 hojas:


| Hoja                          | Contenido                                                                                                                                                                                                                                                               |
| ----------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `Outliers_Completos`          | Cada outlier con metadatos completos: precios anterior/actual/posterior, volumen, sector, listado en fecha, evento corporativo, ratio P_max/P_min, saltos diarios globales y locales (±30d), causa directa, causa general, nivel de confianza, requiere revisión manual |
| `Resumen_por_Ticker`          | Agregado por ticker con categoría, decisión y confianza dominante                                                                                                                                                                                                       |
| `Resumen_por_Mes`             | Concentración temporal con desglose por categoría                                                                                                                                                                                                                       |
| `Cat_A_Datos_Invalidos`       | Patrón técnico inequívoco de serie no fiable                                                                                                                                                                                                                            |
| `Cat_B_Eventos_Mal_Ajust`     | Eventos corporativos no ajustados (split, spin-off, etc.)                                                                                                                                                                                                               |
| `Cat_C_Movimientos_Reales`    | Movimientos extremos con causa directa coetánea verificada                                                                                                                                                                                                              |
| `Cat_D_Dudosos`               | Sin causa directa coetánea verificable; requieren revisión                                                                                                                                                                                                              |
| `Periodo_2011_2013`           | Análisis temporal del periodo 2011-Q3 a 2013-Q1                                                                                                                                                                                                                         |
| `Markowitz_2011_2013_mensual` | **Descomposición mensual: outliers vs concentración Markowitz**                                                                                                                                                                                                         |
| `Decisiones_Metodologicas`    | Tabla de reglas con criterio, decisión y justificación                                                                                                                                                                                                                  |


### Columnas de auditoría obligatorias por outlier


| Columna                               | Significado                                                                     |
| ------------------------------------- | ------------------------------------------------------------------------------- |
| `evento_es_anterior_o_contemporaneo`  | True si el evento corporativo del ticker ocurre antes o en ±30 días del outlier |
| `evento_explica_directamente_outlier` | True si el evento está dentro de ±60 días del outlier                           |
| `causa_directa_outlier`               | Causa específica de ESE mes concreto (None si no hay causa coetánea)            |
| `causa_general_sospecha_serie`        | Patrón global de la serie completa que la invalida como input                   |
| `nivel_confianza_clasificacion`       | alto / medio / bajo                                                             |
| `requiere_revision_manual`            | True para casos D (dudosos) o sin evidencia concluyente                         |


### Categorías y decisiones (formulación canónica)

**A — Datos inválidos / corruptos**

Se filtran porque no representan una cotización fiable, comparable o invertible. Ejemplos: precios fantasma, series post-delisting, saltos incompatibles tipo `50 → 0.08 → 52`, ticker reutilizado o contaminación clara de fuente.

Verificación técnica:

- `ratio P_max/P_min > 100x` AND `saltos diarios bidireccionales > 5`, **o**
- Activo NO listado en fecha (verificación cruzada CSV anual + serie diaria) + evento corporativo M&A/LBO/merger/quiebra documentado, **o**
- `ratio > 1000x` (físicamente incompatible con un componente del SPX).

Importante: cuando el outlier puntual es **anterior** al evento de delisting, la justificación se basa en el **patrón global de la serie**, no en el evento posterior como causa directa.

→ Decisión: `filtrar_como_dato_invalido`. **Filtra en modelo base y robusto.**

**B — Eventos corporativos mal ajustados**

Se filtran cuando el precio histórico no es comparable por split, reverse split, spin-off, merger, dividendo especial o ajuste incompleto, y no se puede reconstruir un precio ajustado fiable.

Verificación técnica:

- `evento_tipo ∈ {spin-off, reverse_split, reorg}` documentado, **o**
- `10 < ratio ≤ 1000` con `saltos globales < 3` (heurístico consistente con split sin ajustar).

→ Decisión: `filtrar_por_evento_corporativo_mal_ajustado`. **Filtra en modelo base y robusto.**

**C — Movimientos reales extremos**

Se mantienen en el modelo base si cumplen evidencia de realidad económica:

- empresa listada en la fecha,
- continuidad diaria razonable (sin saltos en ±30 días alrededor del outlier),
- volumen coherente,
- causa contemporánea verificable (squeeze, IPO reciente, anuncio corporativo, sector rally en la fecha exacta).

**No se consideran errores.** Representan rentabilidad observable e invertible. Pero **NO se interpretan como señal predictiva persistente** — el riesgo es que mean-variance los confunda con μ esperada estable. Solo se excluyen en una variante robusta o análisis de sensibilidad.

→ Decisión: `mantener_en_modelo_base`. **NO filtra en modelo base. Filtra solo en modelo robusto explícitamente etiquetado.**

Ejemplos en el periodo 2010-2026: GME 2021-01 (short squeeze), MRNA 2020-11 (vacuna COVID), PLTR 2020-11 (post-IPO), SMCI 2023-05 (boom IA), CVNA 2023-01/06.

**D — Casos dudosos**

Se filtran en el modelo base por prudencia si no se puede verificar una causa económica contemporánea ni descartar error técnico, dejando constancia explícita de la incertidumbre.

Formulación: *"Al no poder verificar una causa económica contemporánea ni descartar inconsistencia técnica, se aplica un criterio prudencial de exclusión, documentando explícitamente la incertidumbre."*

Eventos posteriores al outlier **NO se aceptan** como causa directa.

→ Decisión: `filtrar_por_prudencia_caso_dudoso`. **Filtra en modelo base.** Casos: CVNA 2017-06, ENPH 2015-12, NKTR 2017-11, NKTR 2025-06.

### Tabla resumen del periodo 2010-01 a 2026-04 (clasificación v2)


| Categoría                                                | Outliers | Tickers afectados | Acción modelo base         |
| -------------------------------------------------------- | -------- | ----------------- | -------------------------- |
| A — Dato inválido (patrón técnico)                       | 56       | 9                 | filtrar                    |
| B — Evento mal ajustado                                  | 20       | 13                | filtrar                    |
| C — Movimiento real (causa coetánea verificada)          | 11       | 9                 | **mantener**               |
| D — Dudoso (sin causa coetánea o evidencia insuficiente) | 7        | 6                 | filtrar (prudencial)       |
| **Total**                                                | **94**   | **34**            | —                          |
| *De los cuales: requieren revisión manual*               | *7*      | *6*               | *revisar antes de filtrar* |


Casos reclasificados de C → D respecto a v1 (porque su causa "real" no era coetánea al outlier):

- CVNA 2017-06 (la crisis de Carvana fue 2022-2023)
- ENPH 2015-12 (el boom solar fue 2020)
- NKTR 2017-11 y 2025-06 (no se identifica noticia coetánea concreta)

### Formulación canónica para el TFG sobre el periodo 2011-2013

> Durante el tramo inicial de la muestra, especialmente entre 2011 y 2013, se detectaron dos fuentes de inestabilidad: **observaciones extremas asociadas a datos inválidos en algunos tickers** (TIE 2012-05, CPWR 2012-07, TIE 2013-01) **y alta concentración del optimizador media-varianza en ventanas cortas** (peso máximo individual entre 0.30 y 0.64 en varios meses con n_activos entre 5 y 14). **Ambas fuentes se analizan por separado**: la primera se mitiga con el filtro de outliers categorizado en §5.1; la segunda se documenta como limitación inherente del modelo media-varianza con ventanas rolling de 12 meses, sin aplicar restricciones de concentración (weight cap) que alterarían la hipótesis del portafolio eficiente.

### Sobre la concentración Markowitz (sin corrección)

La concentración observada (peso_máximo > 0.30 en varios meses 2011-2013) es una **consecuencia conocida** de mean-variance con μ y Σ estimados sobre ventanas cortas. La literatura (Michaud 1989 *"The Markowitz Optimization Enigma"*; López de Prado 2016 *"Sharpe Ratio Efficient Frontier"*) documenta este fenómeno como **error de estimación**, no error del modelo.

**Decisión metodológica**: NO se aplica weight cap. Razones:

1. Cambiaría la hipótesis del portafolio eficiente "puro" del estudio.
2. La inestabilidad inicial se controla parcialmente con `flag_short_window` (ya implementado: la cobertura no se aplica con β estimada en muestra incompleta).
3. Las métricas se reportan en doble vista (`Resumen_Metricas` periodo completo y `Resumen_Metricas_Estable` tras warm-up), permitiendo aislar el efecto.
4. La concentración queda **documentada como limitación** del modelo en §10 (Limitaciones metodológicas conocidas).

### Análisis específico del periodo 2011-Q3 a 2013-Q1

La hoja `Markowitz_2011_2013_mensual` separa rigurosamente dos fuentes de anomalía en este periodo:

**A. Impacto de outliers de retorno** (3 meses afectados):

- 2012-05 (r_LO = +666%): TIE aporta +6.70 de un total +6.66 → **DOMINA OUTLIER**.
- 2012-07 (r_LO = +3.1%): CPWR aporta +0.04 → DOMINA OUTLIER pero magnitud pequeña.
- 2013-01 (r_LO = +13.1%): TIE aporta +5.1% + concentración → AMBOS.

**B. Concentración de Markowitz por pesos extremos** (4 meses afectados):

- 2011-11: r_LO=-13.6% vs r_b=-0.5%. peso_max=0.34, n=5 activos → **DOMINA CONCENTRACIÓN**.
- 2011-12: peso_max=0.38, n=14 → DOMINA CONCENTRACIÓN.
- 2012-02 a 2012-03: peso_max 0.44-0.46, n=7-12 → DOMINA CONCENTRACIÓN.
- 2012-11: **peso_max=0.64, n=8** (un solo activo es 64% de la cartera) → DOMINA CONCENTRACIÓN.

### Respuestas a las preguntas del TFG


| Pregunta                                         | Respuesta                                                                                                                                                                                                                                                                                                                      |
| ------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| ¿La anomalía 2011-2013 viene de datos corruptos? | **Sí, parcialmente** — TIE 2012-05 explica el pico de +666%. CPWR 2012-07 y TIE 2013-01 contribuyen secundariamente.                                                                                                                                                                                                           |
| ¿Viene de concentración de Markowitz?            | **Sí, principalmente** — 4-5 meses muestran peso máximo > 0.30 y divergencia material LO vs benchmark sin outlier en cartera.                                                                                                                                                                                                  |
| ¿Viene de ambas cosas?                           | **Sí** — son problemas independientes que se acumulan.                                                                                                                                                                                                                                                                         |
| ¿Qué decisión metodológica se toma?              | (1) Filtro de outliers Cat A/B/D en `compute_returns`. (2) Concentración Markowitz se documenta como **limitación metodológica** del modelo (no se aplica weight cap por respeto al spec "portafolio eficiente"). (3) Las β rolling con `flag_short_window=True` se excluyen del sizing de cobertura (toggle ya implementado). |


### Tres escenarios comparables

El pipeline produce **tres escenarios paralelos** para comparación auditable:


| Escenario              | `outlier_filter_mode` | Categorías filtradas | Para qué sirve                                                                                                                        |
| ---------------------- | --------------------- | -------------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| **0 — Sin filtro**     | `"none"`              | ninguna              | Resultados originales, auditoría y comparación. Equivalente a la versión actual del pipeline.                                         |
| **1 — Filtro base**    | `"base"` (default)    | A + B + D            | Modelo principal del TFG. Filtra datos inválidos, eventos mal ajustados y dudosos. **Mantiene C (movimientos reales).**               |
| **2 — Filtro robusto** | `"robust"`            | A + B + C + D        | Análisis de sensibilidad: evalúa cómo se comporta mean-variance al excluir también las observaciones extremas reales idiosincráticas. |


### Implementación del filtro

**No se aplica un filtro mecánico** sobre `|r| > 1.0`. El filtro lee la columna `decision_metodologica` del Excel de diagnóstico y aplica:

```python
# en compute_returns(), tras pct_change():
if mode == "base":
    decisiones_a_filtrar = {
        "filtrar_como_dato_invalido",
        "filtrar_por_evento_corporativo_mal_ajustado",
        "filtrar_por_prudencia_caso_dudoso",
    }
elif mode == "robust":
    decisiones_a_filtrar = {
        "filtrar_como_dato_invalido",
        "filtrar_por_evento_corporativo_mal_ajustado",
        "filtrar_por_prudencia_caso_dudoso",
        "mantener_en_modelo_base",  # añadido en robust
    }
elif mode == "none":
    decisiones_a_filtrar = set()  # no filtra nada

# Para cada (ticker, fecha) en el Excel cuya decision_metodologica esté
# en decisiones_a_filtrar, monthly_returns.loc[fecha, ticker] = NaN
```

Garantías:

- `mantener_en_modelo_base` **nunca** se filtra en modelo base — los movimientos reales (GME, MRNA, etc.) se preservan.
- Si el Excel de diagnóstico no existe, el pipeline aborta con mensaje claro pidiendo ejecutar `scripts/diagnostico_outliers.py`.
- Cada filtro aplicado se loguea: `[FASE 1 | filtro] {ticker} {fecha}: r={r:.4f} → NaN (cat={X}, decisión={Y})`.

### Configuración

```json
"data": {
  ...,
  "outlier_filter_mode": "base",
  "outlier_diagnostic_file": "output/debug/_outliers_diagnostico.xlsx"
}
```

Sobreescribible por CLI: `--filter-mode none|base|robust`.

### Justificación bibliográfica

- **Bali, Engle & Murray (2016)** *"Empirical Asset Pricing"* — capítulo 3 dedicado a detección y tratamiento de outliers.
- **López de Prado (2018)** *"Advances in Financial Machine Learning"* — §8: trimming/winsorization obligatorio antes de cualquier estimador rolling.
- **Fama & French (1993, 2015)** — exclusión de retornos extremos vinculados a eventos corporativos especiales.

## 6. Fase 2 — Optimización Markowitz rolling

### Parámetros (config.json)


| Parámetro            | LO             | LS   |
| -------------------- | -------------- | ---- |
| `weight_min`         | 0.0            | -1.0 |
| `weight_max`         | 1.0            | 1.0  |
| `net_exposure`       | 1.0            | 1.0  |
| `gross_exposure_max` | —              | 1.0  |
| `lookback_months`    | 12             | 12   |
| `rebalance_freq`     | "ME" (mensual) | "ME" |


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

### 6.1 Cartera Equiweights (EW) — paralela a Markowitz

Junto a la cartera optimizada se construye una **cartera 1/n** (`build_equiweights_portfolio`) con la misma lógica point-in-time:

- Cada mes `t`: `w_i = 1/n_eligible` para todo activo del snapshot anual con serie completa en `[t-12m, t]`.
- `r_EW(t+1) = sum_i w_i(t) × r_i(t+1)` (mismo NO-FL shift).
- Sirve como **benchmark naive** de comparación contra Markowitz (DeMiguel et al. 2009 "Optimal versus Naive Diversification").

Toggle: `portfolio.enable_equiweights: true` (default). Cuando se usa `--skip-markowitz` y EW no está en cache, se computa al vuelo (~10 segundos) y se anexa al Excel cacheado.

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


| β         | Significado                    | Acción de la cobertura         |
| --------- | ------------------------------ | ------------------------------ |
| β > 1     | cartera más volátil que el SPX | cobertura estándar amplificada |
| β ≈ 1     | cartera réplica del índice     | cobertura estándar             |
| 0 < β < 1 | cartera menos volátil          | cobertura estándar reducida    |
| β = 0     | sin correlación                | sin cobertura ese mes          |
| β < 0     | cartera anti-correlacionada    | cobertura **invertida**        |


## 8. Fase 4 — Valoración Black-Scholes-Merton

Para cada mes `t`:


| Variable | Valor                 | Fuente              |
| -------- | --------------------- | ------------------- |
| S        | `^GSPC.close(t-1)`    | mensual benchmark   |
| K_put    | `0.95 × S`            | spec                |
| K_call   | `1.05 × S`            | spec                |
| T        | `1/12`                | vencimiento mensual |
| σ        | `VIX(t-1) / 100`      | implícita           |
| r        | `r_c(t-1) × 12`       | FRED continuous     |
| q        | `dividend_yield(t-1)` | fichero local o 0   |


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

Seis series en configuración por defecto: `{LO, EW} × {PP, CC, Collar}`. Si `enable_long_short=true`, se añaden las tres `LS_*` correspondientes.

Cada cartera base usa **su propia β rolling** (`hedge_lo`, `hedge_ew`, `hedge_ls` si aplica) y la misma fórmula de sizing.

### Sizing

```
n = floor( |β_t| × Wealth_t / (S_t × 100) )
```

⚠️ **Importante**: la exposición nocional resultante es `n × S × 100 ≈ |β| × Wealth`. Con |β| > 1 la cobertura está apalancada; con |β| ≈ 3 la exposición es 3× el patrimonio, lo que para estrategias con short put/call puede generar `r_estrategia < -1` y wealth negativa.

### Dirección según signo de β


| β           | Strategy   | Dirección efectiva                                      |
| ----------- | ---------- | ------------------------------------------------------- |
| β > 0       | PP         | **comprar put** K=0.95×S                                |
| β > 0       | CC         | **vender call** K=1.05×S                                |
| β > 0       | Collar     | comprar put (0.95) + vender call (1.05)                 |
| β < 0       | PP         | **comprar call** K=1.05×S (invertida)                   |
| β < 0       | CC         | **vender put** K=0.95×S (invertida)                     |
| β < 0       | Collar     | comprar call (1.05) + **vender put** (0.95) (invertida) |
| β = 0 o NaN | cualquiera | sin cobertura                                           |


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


| Métrica                | Fórmula                             | Notas                       |
| ---------------------- | ----------------------------------- | --------------------------- |
| Retorno_Total          | `(1+r).prod() - 1`                  | acumulado                   |
| CAGR                   | `(1+R_total)^(12/n) - 1`            | **NaN si wealth final ≤ 0** |
| Vol_Anual              | `std(r) · √12`                      | ddof=1                      |
| Sharpe_FRED            | `mean(r-rf) / std(r-rf) · √12`      | rf SIEMPRE de FRED, nunca 0 |
| MaxDD                  | `max(peak - wealth) / peak`         | sobre wealth acumulado      |
| Calmar                 | `CAGR /                             | MaxDD                       |
| TE_mean / TE_std       | `r_p - r_bench`                     | tracking error              |
| Hedge_Ratio_medio      | media de β rolling                  | de Fase 3                   |
| Meses_dir_invertida    | count `direccion=="invertida"`      | sólo opciones               |
| Meses_sin_cobertura    | count `direccion=="sin_cobertura"`  | sólo opciones               |
| Coste_Total_Primas_USD | sum prima_pagada                    | sólo opciones               |
| Drag_Total_Pct         | `prima_neta / Wealth_inicial · 100` | sólo opciones               |


## 10.1 Interpretación de los indicadores de coste y rendimiento

Esta sección clarifica el significado de las métricas que cuantifican el coste de la cobertura y por qué pueden parecer contraintuitivas a primera vista.

### Definiciones canónicas


| Métrica                  | Fórmula                                        | Unidad | Signo                           |
| ------------------------ | ---------------------------------------------- | ------ | ------------------------------- |
| `prima_pagada_USD(t)`    | `n × precio_efectivo × 100 × (1 + tc)`         | USD    | siempre ≥ 0                     |
| `prima_cobrada_USD(t)`   | `n × precio_efectivo × 100 × (1 − tc)`         | USD    | siempre ≥ 0                     |
| `payoff_opcion_USD(t)`   | valor intrínseco al vencimiento × n × 100      | USD    | ± según estrategia              |
| `prima_neta_USD(t)`      | `prima_pagada(t) − payoff_recibido(t)`         | USD    | + = drag, − = beneficio         |
| `Coste_Total_Primas_USD` | `Σ_t prima_pagada_USD(t)`                      | USD    | bruto pagado en todo el periodo |
| `Drag_Total_Pct`         | `Σ_t prima_neta_USD(t) / Wealth_inicial × 100` | %      | + = peor que base, − = mejor    |


### Por qué payoffs positivos pueden coexistir con peor rendimiento

Caso práctico Protective Put en mes bajista:

- Cartera base pierde ~−10% (correlacionada con SPX que cae 10%).
- La put ITM paga `+payoff > 0` proporcional a `(K_put − S_fin) × n × 100`.
- Pero la prima se paga **cada mes**; el payoff solo se cobra en los meses donde la opción acaba ITM.
- El neto del periodo: `Σ (payoff − prima)` casi siempre **negativo** porque las primas son recurrentes y los payoffs escasos.
- En mercado alcista (SPX 2010–2026), las puts expiran OTM la mayoría de meses → drag estructural elevado.

Por tanto:

- **Una estrategia con `Σ payoff_opcion_USD > 0` no garantiza mejor rendimiento total.** Lo que importa es `Σ prima_neta_USD = Σ prima_pagada − Σ payoff` y el efecto compuesto sobre la wealth.
- Para Covered Call: `prima_neta = −prima_cobrada + payoff_cedido`. Aquí el drag llega cuando SPX sube y se cede el upside.
- Para Collar: combina ambos. En mercado alcista bull moderado, la prima cobrada por la call short compensa parcialmente el coste de la put long.

### Cómo justificar el coste de primas en el TFG

> El coste de las primas representa la **prima de seguro pagada por la cobertura**, análoga al coste recurrente de un seguro tradicional: solo se "recupera" cuando ocurre el evento adverso. Para horizontes largos en mercado alcista, las opciones OTM expiran sin valor la mayoría de meses, y el flujo neto de primas es negativo (drag estructural). Esto no invalida la estrategia: su valor metodológico está en la **reducción de cola izquierda** (max drawdown), no en la maximización del retorno medio. La métrica relevante de éxito es la combinación de Sharpe ajustado, MaxDD y Calmar, no el CAGR aislado.

Bibliografía: **Israelov & Nielsen (2014)** *"Covered Calls Uncovered"*, FAJ — documenta empíricamente que covered call genera drag positivo en periodos alcistas pero reduce volatilidad cola.

## 10.2 Cobertura durante el warm-up de β (`coverage_in_short_window`)

Toggle en `config.json["options"]["coverage_in_short_window"]`:


| Modo                 | Comportamiento durante `flag_short_window=True` (n_obs ∈ [12, 35])                                                                                     |
| -------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `"skip"`             | No se cubre. `r_estrategia = r_cartera_base`, `motivo="short_window"`.                                                                                 |
| `"scaled"` (default) | Sizing escalado: `factor = (n_obs − 12) / 24 ∈ [0,1]`. Empieza en 0% al mes 25 (n=12) y crece linealmente hasta 100% en el mes 49 (n=36).              |
| `"full"`             | Sizing pleno desde el primer mes con β disponible. **Riesgo**: β estimada con muestra pequeña tiene error estándar grande; sizing puede ser inestable. |


Razón del default `"scaled"`: permite que **todas las estrategias empiecen en la misma fecha** (primer mes con β) sin la inestabilidad del sizing pleno con β ruidosa. La transición es suave y, una vez `flag_short_window=False`, el factor ya es 1.0 y se mantiene fijo.

## 10.3 Alineación común del periodo de reporte (`reporting.alignment`)

Toggle en `config.json["reporting"]["alignment"]`:


| Valor                    | Comportamiento                                                |
| ------------------------ | ------------------------------------------------------------- |
| `null`                   | Cada serie empieza cuando puede (comportamiento original).    |
| `"first_beta"` (default) | Primera fecha con β disponible (incluye `short_window=True`). |
| `"first_full_window"`    | Primera fecha con ventana β completa de 36 meses.             |
| `"YYYY-MM-DD"`           | Fecha custom (formato ISO).                                   |


El cutoff se aplica a TODAS las series antes de calcular métricas y antes de escribir las hojas finales. Permite comparar Benchmark, LO, LS, EW y las 6 estrategias **desde la misma fecha base**, sin re-ejecutar Markowitz (solo afecta a Fase 6 y al output).

## 11. Salida Excel

### Fichero consolidado: `output/quant_results.xlsx`

15 hojas según el spec original (README, Precios_Historicos, Retornos_Mensuales, Pesos_LongOnly, Pesos_LongShort, Retornos_Cartera, Hedge_Ratio, BSM_Pricing, 6 hojas de estrategia, Costes_Cobertura, Resumen_Metricas).

### Excels intermedios: `output/debug/`


| Fichero                         | Hojas                                                 | Útil para                            |
| ------------------------------- | ----------------------------------------------------- | ------------------------------------ |
| `fase0_carga_datos.xlsx`        | VIX, RF_FRED, Universo_por_anio, Benchmark_diario     | validar fuentes externas             |
| `fase1_retornos_mensuales.xlsx` | Precios_Mensuales, Retornos_Mensuales, Dividend_Yield | inspeccionar retornos por activo     |
| `fase2_markowitz.xlsx`          | Pesos_LO/LS, Meta_LO/LS, r_port_LO/LS                 | diagnosticar fallbacks, exposiciones |
| `fase3_hedge_ratio.xlsx`        | Hedge_Combined, Hedge_LO, Hedge_LS                    | seguir β y flag short_window         |
| `fase4_bsm.xlsx`                | BSM_Pricing                                           | verificar precios y deltas           |
| `fase5_estrategias.xlsx`        | 6 hojas estrategia + Costes_Anuales                   | costes, payoffs, dirección           |
| `fase6_metricas.xlsx`           | Resumen_Metricas, Retornos_Series                     | comparar series                      |


Los Excels intermedios se escriben **al finalizar cada fase** — si el pipeline crashea, las fases anteriores quedan inspeccionables.

## 12. Limitaciones metodológicas conocidas

1. **LS = long-only equivalente** por las restricciones `net=1, gross≤1`. Si quieres LS real necesitarías relajar `gross_exposure_max` (ej. 2.0 → permite 50% long + 50% short).
2. **β rolling con 12 obs es muy ruidosa**. Los flags `short_window=True` lo señalan. En sample pequeño la β puede tomar valores extremos no necesariamente representativos.
3. **Sizing `|β|·W/(S·100)` sin tope**. Con |β|>>1 puedes obtener carteras apalancadas que pueden quebrar (wealth ≤ 0). El spec lo permite explícitamente ("NUNCA shrinkear ni clipear la beta").
4. **Liquidación mensual de opciones europeas** sin rolling intra-mes. T=1/12 fijo.
5. **Sin transaction cost en stocks**, sólo en opciones (`transaction_cost_bps=0` por defecto en config).
6. **Dividend yield** sólo si fichero local; en su ausencia, q=0.

