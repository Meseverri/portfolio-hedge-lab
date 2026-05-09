# Mapa de fallbacks y casos límite — `quant_pipeline.py`

Inventario completo de los puntos donde el pipeline puede degradar la calidad del dato, omitir un mes o abortar. Para cada caso: causa, comportamiento, log, ubicación en el código, severidad e impacto en métricas finales.

Severidades:
- 🟢 **info**: degradación esperada por spec, sin impacto material
- 🟡 **warning**: degradación que conviene revisar, métrica todavía válida
- 🔴 **error**: aborta la fase o todo el pipeline

---

## FASE 0 — Carga de datos

### 0.1 Universo CSV ausente o malformado
- **Causa**: `data/metadata/sp500_jan1_2010_2026_combined.csv` no existe o le faltan columnas (`date, symbol, name, region, assetClass, currency`).
- **Comportamiento**: 🔴 aborta con `FileNotFoundError` o `ValueError`.
- **Ubicación**: [quant_pipeline.py:179](../quant_pipeline.py:179), [quant_pipeline.py:184](../quant_pipeline.py:184).
- **Cómo se detecta**: traceback inmediato.

### 0.2 Snapshot de año sin datos
- **Causa**: el año natural de `t` no aparece en el CSV.
- **Comportamiento**: 🟢 usa el snapshot del año previo más cercano.
- **Ubicación**: [quant_pipeline.py:581](../quant_pipeline.py:581) (`get_universe_for_date` con fallback).
- **Impacto**: ninguno, pequeño desfase en composición.

### 0.3 Ticker no descargable
- **Causa**: yfinance devuelve vacío o lanza excepción.
- **Comportamiento**: 🟡 ticker excluido para toda la ejecución.
- **Log**:
  - `pipeline.log` → `[WARNING] Ticker {ticker} no disponible: {motivo}`
  - `data/raw/missing_tickers.txt` → `{timestamp_ISO} | {ticker} | {motivo}`
- **Ubicación**: [quant_pipeline.py:298-315](../quant_pipeline.py:298).
- **Impacto**: el universo elegible se reduce. Si el ticker no existe en el periodo pertinente no afecta. Si existía y se cae por error transitorio, **sí** afecta — convendría reintentar.

### 0.4 VIX no disponible
- **Causa**: yfinance falla descargando `^VIX`.
- **Comportamiento**: 🔴 aborta con `RuntimeError("VIX no disponible; no se puede calcular BSM sin volatilidad.")`.
- **Ubicación**: [quant_pipeline.py:334-343](../quant_pipeline.py:334).
- **Impacto**: pipeline no puede continuar — sin σ no hay precio de opción.

### 0.5 FRED no responde, hay caché
- **Causa**: API FRED 5xx, timeout o sin observaciones.
- **Comportamiento**: 🟡 lee parquet cacheado, ffill por cada mes faltante.
- **Log**:
  - `[WARNING] FRED HTTP {code}: usando caché.`
  - Por cada mes ffilleado: `[WARNING] rf ffill: mes={YYYY-MM}, usando valor de {fecha_origen}={valor:.6f}`
- **Ubicación**: [quant_pipeline.py:375-397](../quant_pipeline.py:375), [quant_pipeline.py:453-466](../quant_pipeline.py:453).
- **Columna delatora**: `BSM_Pricing.rf_source = "ffill:{fecha}"` para los meses afectados.
- **Impacto en métricas**: Sharpe usa `r - rf_mensual`; con rf ffilleada el Sharpe sigue calculándose pero pierde precisión.

### 0.6 FRED no responde y no hay caché
- **Causa**: primera ejecución sin conectividad.
- **Comportamiento**: 🔴 aborta con `RuntimeError`.
- **Ubicación**: [quant_pipeline.py:424](../quant_pipeline.py:424).

### 0.7 Fichero de dividendos ausente
- **Causa**: `data/raw/spx_historical_dividend.csv` no existe.
- **Comportamiento**: 🟢 `q = 0.0` para todos los meses.
- **Log**: `[INFO] Dividend yield: fichero no encontrado. q=0.0`
- **Ubicación**: [quant_pipeline.py:525-526](../quant_pipeline.py:525).
- **Columna delatora**: `BSM_Pricing.q_source = "zero"`.
- **Impacto**: BSM ligeramente sesgado (q=0 ⟹ call y put price más altos en ~0.02·S/12 vs valor real).

---

## FASE 1 — Mensualización y retornos

### 1.1 Sin series de precios
- **Causa**: todos los tickers fallaron descarga.
- **Comportamiento**: 🔴 aborta con `ValueError("resample_monthly: no hay series de precios válidas.")`.
- **Ubicación**: [quant_pipeline.py:549](../quant_pipeline.py:549).

### 1.3 Outliers de retornos mensuales (|r| > 100%)

- **Causa**: la fuente yfinance devuelve precios contaminados para tickers post-delisting (M&A, LBO, quiebra) — sigue emitiendo "datos" años después del fin de cotización, oscilando entre último precio real y valor residual fantasma. También algunos splits/spin-offs no se ajustan retroactivamente. Adicionalmente, hay **movimientos reales extremos** legítimos del mercado (GME 2021-01, MRNA 2020-11, etc.) que **NO** son errores.
- **Detección**: cualquier `|r_mensual| > 1.0` (=100%) en el universo de Equities del SPX se considera outlier candidato. En el periodo 2010-2026 se detectaron **94 outliers en 34 tickers**.
- **Clasificación obligatoria** (4 categorías, ver `docs/METODOLOGIA.md` §5.1):
  - **A — Dato inválido**: 56 outliers, 9 tickers → filtrar siempre.
  - **B — Evento mal ajustado**: 20 outliers, 13 tickers → filtrar siempre.
  - **C — Movimiento real**: 11 outliers, 9 tickers → **mantener** en modelo base.
  - **D — Dudoso**: 7 outliers, 6 tickers → filtrar prudencialmente.
- **Tres escenarios reproducibles**:
  - 🟢 `outlier_filter_mode = "none"` → sin filtro (Escenario 0, comparación).
  - 🟢 `outlier_filter_mode = "base"` (default) → filtra A + B + D, mantiene C (Escenario 1, modelo principal).
  - 🟢 `outlier_filter_mode = "robust"` → filtra A + B + C + D (Escenario 2, sensibilidad).
- **Auditoría obligatoria** (regla R2 de `docs/rules.md`): ejecutar `python scripts/diagnostico_outliers.py` antes de aplicar cualquier filtro. Genera `output/debug/_outliers_diagnostico.xlsx`. **El filtro NO se aplica sin ese Excel previo y revisión humana.**
- **Documentación completa**: ver `docs/METODOLOGIA.md` §5.1.
- **Ubicación del filtro**: `compute_returns()` tras `pct_change()`, lectura del Excel de diagnóstico para aplicar `decision_metodologica` por outlier.
- **Impacto si NO se filtra**: en el run actual, el outlier `TIE 2012-05 = +831%` (peso 0.81% en la cartera LO) generó por sí solo un retorno mensual de cartera de +666%, distorsionando todas las métricas downstream. Cat A elimina ese caso preservando GME 2021-01 (squeeze real).
- **NO se interpreta C como señal predictiva**: los movimientos reales se mantienen como rentabilidad observable e invertible, pero no como input persistente del estimador. La variante robusta evalúa la sensibilidad excluyéndolos.

### 1.2 Benchmark con meses faltantes
- **Causa**: huecos en `^GSPC`.
- **Comportamiento**: 🟡 los meses faltantes se omiten en cualquier cálculo posterior que dependa del benchmark (Markowitz target, β, BSM).
- **Log**: `[WARNING] Benchmark sin datos en: [{lista_meses}]` (truncada a 24).
- **Ubicación**: [quant_pipeline.py:563-570](../quant_pipeline.py:563).

---

## FASE 2 — Markowitz rolling

### 2.1 Ventana sin lookback completo
- **Causa**: faltan meses de retornos previos a `t` (al inicio del histórico).
- **Comportamiento**: 🟢 mes salta sin generar peso.
- **Ubicación**: [quant_pipeline.py:910](../quant_pipeline.py:910) (`if end_idx - start_idx < lookback: continue`).
- **Impacto**: primeros ~13 meses de `start_date` sin pesos. Esperado por NO-FL.

### 2.2 Universo del año < 2 tickers tras filtrar NaN
- **Causa**: ningún ticker eligible tiene serie completa en `[t-12m, t]`.
- **Comportamiento**: 🟢 mes salta.
- **Ubicación**: [quant_pipeline.py:917](../quant_pipeline.py:917), [quant_pipeline.py:921](../quant_pipeline.py:921).

### 2.3 Benchmark sin retorno en `t`
- **Causa**: `^GSPC` con NaN en mes `t` ⟹ no hay `target_monthly`.
- **Comportamiento**: 🟢 mes salta sin generar peso.
- **Ubicación**: [quant_pipeline.py:931](../quant_pipeline.py:931).

### 2.4 Cascada del solver
Ver [METODOLOGIA.md §6](METODOLOGIA.md). Estados posibles en `meta_*.fallback`:

| Valor | Significado | Severidad | Calidad de pesos |
|---|---|---|---|
| `analytical` | Merton cerrada, respeta bounds y gross | 🟢 | óptima |
| `slsqp` | analítica violaba bounds, SLSQP convergió | 🟢 | buena |
| `gmv` | μ_target infeasible, GMV analítica | 🟡 | mínima varianza, ignora target |
| `equiweights` | todo lo anterior falló | 🔴 (en datos, no aborta) | ingenua, 1/n |

- **Log de cualquier fallback ≠ analytical**: `[FASE 2 | loop] {fecha} {modo}: fallback={tipo}, motivo={texto}`.
- **Excepción no capturada en SLSQP** ⟹ fallback a equipesos con `motivo=exception:...`.
- **Hoja de inspección**: `output/debug/fase2_markowitz.xlsx`, hojas `Meta_LO` y `Meta_LS`, columna `fallback`.

### 2.5 Cero rebalanceos exitosos
- **Causa**: ningún mes pasó los filtros de las secciones 2.1–2.3.
- **Comportamiento**: 🔴 aborta con `RuntimeError("run_rolling_markowitz {mode}: 0 rebalanceos exitosos.")`.
- **Ubicación**: [quant_pipeline.py:973](../quant_pipeline.py:973).

### 2.6 Σ singular
- **Causa**: covarianza no invertible (lookback corto, tickers correlacionados al 100%).
- **Comportamiento**: 🟢 `_sanitize_cov` añade jitter en la diagonal y reintenta.
- **Ubicación**: [quant_pipeline.py:599](../quant_pipeline.py:599), [quant_pipeline.py:622](../quant_pipeline.py:622).

### 2.7 Tickers con `fillna(0.0)` al calcular `r_port`
- **Causa**: en [quant_pipeline.py:982](../quant_pipeline.py:982), `aligned_returns.fillna(0.0)` rellena con cero los retornos de tickers no eligibles ese mes.
- **Comportamiento**: 🟢 si el peso del ticker en `t-1` es 0 (no estaba en universo), no afecta al cálculo. Si el peso era no-zero pero el ticker desapareció en `t`, el retorno se imputa a 0 (potencial subestimación de pérdidas).
- **Severidad real**: muy bajo — los pesos sólo se asignan a tickers eligibles con serie completa hasta `t-1`.

---

## FASE 3 — Hedge ratio rolling

### 3.1 Ventana < min_window=12
- **Causa**: `r_port` aún no tiene 12 observaciones.
- **Comportamiento**: 🟢 mes sin β.
- **Ubicación**: [quant_pipeline.py:1014](../quant_pipeline.py:1014) (`if n < min_window: continue`).
- **Impacto**: estrategias con `direccion="sin_cobertura"`, `motivo="beta_no_disponible"`.

### 3.2 Ventana < window=36 pero ≥ 12
- **Causa**: arranque de `r_port`, primeros ~24 meses tras min_window.
- **Comportamiento**: 🟢 β calculada con muestra reducida, `flag_short_window=True`.
- **Ubicación**: misma función, [quant_pipeline.py:1019](../quant_pipeline.py:1019).
- **Impacto en métricas**: β muestral con 12-35 observaciones tiene **error estándar grande**. Valores extremos (|β|>3) son matemáticamente válidos pero estadísticamente ruidosos. Por spec NO se aplica shrinkage ni clipping.

### 3.3 Var(bench) ≤ 0
- **Causa**: degenerado, mes con benchmark sin variación.
- **Comportamiento**: 🟢 β = NaN ese mes.
- **Ubicación**: [quant_pipeline.py:1029-1031](../quant_pipeline.py:1029).

---

## FASE 4 — BSM pricing

### 4.1 Inputs no válidos (S, σ, T)
- **Causa**: NaN o no-positivos.
- **Comportamiento**: 🟡 fallback intrínseco descontado: `call = max(S - K·e^(-rT), 0)`, `put = max(K·e^(-rT) - S, 0)`, delta=0.
- **Ubicación**: [quant_pipeline.py:1045-1067](../quant_pipeline.py:1045).
- **Impacto**: precio sin valor temporal en ese mes; cobertura aún se aplica pero subvaluada.

### 4.2 σ no disponible para `t-1`
- **Causa**: VIX con NaN en mes lag.
- **Comportamiento**: 🟡 ffill desde último σ válido.
- **Log**: `[WARNING] VIX ffill en {fecha}: σ={val:.4f} desde {fecha_origen}`.
- **Columna delatora**: `BSM_Pricing.sigma_source = "ffill:{fecha_origen}"`.
- **Ubicación**: [quant_pipeline.py:1102-1105](../quant_pipeline.py:1102).

### 4.3 q sin valor en `t-1`
- **Causa**: dividendo no calculable en lag.
- **Comportamiento**: 🟢 imputado a 0.
- **Columna delatora**: `BSM_Pricing.q_source = "zero"`.
- **Ubicación**: [quant_pipeline.py:1116-1117](../quant_pipeline.py:1116).

### 4.4 Mes sin S para `t-1` o sin r para `t-1`
- **Causa**: huecos en benchmark o rf.
- **Comportamiento**: 🟢 mes salta sin precio BSM.
- **Ubicación**: [quant_pipeline.py:1122](../quant_pipeline.py:1122), [quant_pipeline.py:1130](../quant_pipeline.py:1130).
- **Impacto**: estrategia ese mes recibe NaN ⟹ probablemente `cobertura_aplicada=False`.

---

## FASE 5 — Estrategias de opciones

### 5.1 β no disponible
- **Causa**: warm-up de Fase 3 (mes en `[1, 24]` desde inicio de `r_port`).
- **Comportamiento**: 🟢 `direccion="sin_cobertura"`, `motivo="beta_no_disponible"`, `r_estrategia = r_cartera`.
- **Ubicación**: [quant_pipeline.py:1224-1230](../quant_pipeline.py:1224).
- **Conteo**: hoja `fase5_estrategias.xlsx` columna `direccion` filtrar por `sin_cobertura`.

### 5.2 β = 0 exacto
- **Causa**: degenerado, prácticamente imposible con datos reales.
- **Comportamiento**: 🟢 sin cobertura, `motivo="beta_cero"`.
- **Log**: `[INFO] {fecha} {análisis}: β=0, sin cobertura.`
- **Ubicación**: [quant_pipeline.py:1226-1228](../quant_pipeline.py:1226).

### 5.3 n = 0 contratos (sizing redondeado a cero)
- **Causa**: `floor(|β|·W/(S·100)) = 0` ⟹ |β|·W < S·100. Con W=$1M y S=2000, ocurre si |β|<0.2.
- **Comportamiento**: 🟡 sin cobertura, `motivo="n_contratos_cero"`.
- **Log**: `[WARNING] {fecha} {análisis}: n=0, sin cobertura.`
- **Ubicación**: [quant_pipeline.py:1252-1255](../quant_pipeline.py:1252).

### 5.4 Estrategia desconocida
- **Causa**: bug en código (clave no en {PP, CC, Collar}).
- **Comportamiento**: 🔴 aborta con `ValueError`.
- **Ubicación**: [quant_pipeline.py:1308](../quant_pipeline.py:1308).

### 5.5 Wealth se vuelve negativa
- **Causa**: `r_estrategia(t) < -1`. Con sizing `n = |β|·W/(S·100)` y |β|>>1, una caída del SPX puede generar payoff negativo (short put o short call) que excede `Wealth_t`.
- **Comportamiento**: 🟡 `Wealth_{t+1} = Wealth_t · (1+r) < 0`. El pipeline continúa pero las métricas posteriores quedan contaminadas.
- **Ubicación**: [quant_pipeline.py:1336](../quant_pipeline.py:1336).
- **Impacto en Fase 6**: `(1+total) < 0` ⟹ CAGR antes producía complejos y crasheaba; ahora devuelve NaN.

---

## FASE 6 — Métricas

### 6.1 Serie vacía
- **Causa**: `r_strategia.dropna()` sin observaciones.
- **Comportamiento**: 🟢 todas las métricas = NaN.
- **Ubicación**: [quant_pipeline.py:1431](../quant_pipeline.py:1431).

### 6.2 Wealth final ≤ 0 (cartera quebrada)
- **Causa**: `(1+r).prod() ≤ 0`.
- **Comportamiento**: 🟡 CAGR = NaN, Calmar = NaN. Resto se calcula.
- **Ubicación**: [quant_pipeline.py:1434-1438](../quant_pipeline.py:1434) (post-fix).
- **Antes del fix**: 🔴 `TypeError: float() argument must be a string or a real number, not 'complex'` y crasheo total.

### 6.3 Std(excess) = 0
- **Causa**: serie constante.
- **Comportamiento**: 🟢 Sharpe = NaN.
- **Ubicación**: [quant_pipeline.py:1448-1450](../quant_pipeline.py:1448).

### 6.4 MaxDD = 0 o NaN
- **Causa**: serie monotónica creciente o vacía.
- **Comportamiento**: 🟢 Calmar = NaN.

---

## OUTPUT — Excel

### O.1 Excels intermedios
- **Causa**: error de escritura (fichero abierto, permisos, etc.).
- **Comportamiento**: 🟡 se loguea y continúa.
- **Log**: `[DEBUG XLSX] error escribiendo {path}: {exc}`.
- **Ubicación**: [quant_pipeline.py:166-167](../quant_pipeline.py:166).

### O.2 Excel consolidado
- **Causa**: error de escritura.
- **Comportamiento**: 🔴 traceback al final del pipeline. Las fases ya se han ejecutado; los Excels intermedios siguen disponibles.

---

## Resumen — niveles de protección

```
🟢 INFO (esperado, no afecta)        ────  warm-ups, NaN matemáticos
🟡 WARNING (revisar)                 ────  ffills, fallbacks de solver, n=0
🔴 ERROR (aborta)                    ────  VIX faltante, FRED+sin caché, 0 rebalanceos, ticker base ausente
```

## Cómo auditar una ejecución

1. **`pipeline.log`**: contar warnings y errores por fase.
2. **`data/raw/missing_tickers.txt`**: tickers excluidos.
3. **`output/debug/fase2_markowitz.xlsx` → `Meta_LO/LS`**: filtrar `fallback != "analytical"` para ver meses con cascada activada.
4. **`output/debug/fase3_hedge_ratio.xlsx`**: filtrar `flag_short_window=True` para identificar meses con β ruidosa.
5. **`output/debug/fase4_bsm.xlsx`**: filtrar `rf_source != "FRED"` o `sigma_source != "VIX"` para meses con ffill.
6. **`output/debug/fase5_estrategias.xlsx`**: agrupar por `direccion` y `motivo` para diagnosticar coberturas omitidas.
7. **`output/debug/fase6_metricas.xlsx` → `Resumen_Metricas`**: detectar NaN en CAGR/Calmar ⟹ cartera quebrada.
