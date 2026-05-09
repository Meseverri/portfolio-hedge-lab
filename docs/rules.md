# Reglas del proyecto — TFG_V2

Reglas vinculantes para cualquier modificación del pipeline o el conjunto de datos. Aplican a Claude, al usuario y a cualquier colaborador. **Cumplimiento obligatorio antes de modificar la serie de retornos, pesos, métricas o cualquier output del Excel consolidado.**

---

## R1. Documentación metodológica obligatoria

> **Ningún cambio metodológico se aplica sin trazabilidad documentada en `docs/`.**

Cuando una decisión modifica el comportamiento del modelo (filtros, umbrales, fórmulas, parámetros estadísticos, criterios de elegibilidad, etc.), antes de tocar el código se debe:

1. **Documentar el principio** en `docs/METODOLOGIA.md` con:
   - Justificación teórica.
   - Referencias bibliográficas (autor, año, publicación).
   - Caso de uso y excepciones.
   - Configurabilidad (toggle en `config.json` cuando aplique).

2. **Documentar los casos límite** en `docs/CASOS_LIMITE.md` con:
   - Causa.
   - Comportamiento del pipeline.
   - Severidad (🟢 info / 🟡 warning / 🔴 error).
   - Ubicación en el código (`file.py:line`).
   - Cómo auditar la decisión en los Excels intermedios.

3. **Generar artefacto de auditoría** en `output/debug/` cuando el cambio afecta a >1 observación:
   - Excel con metadatos completos por observación afectada.
   - Tabla de decisiones aplicadas (criterio, decisión, justificación).
   - Hojas separadas por categoría/clasificación.

## R2. Trazabilidad antes de filtrar

> **Antes de aplicar cualquier filtro automático sobre los datos (retornos, pesos, fechas, tickers), se requiere un diagnóstico previo que identifique cada observación afectada y la clasifique.**

Procedimiento obligatorio:

1. **Identificación**: listar todas las observaciones que cumplen el criterio del filtro.
2. **Enriquecimiento**: para cada observación guardar metadatos completos (ticker, fecha, valor, contexto temporal y de mercado, fuente del dato, evento corporativo asociado si existe).
3. **Clasificación metodológica**: cada observación se asigna a una categoría con criterios documentados (ej. dato inválido / evento mal ajustado / movimiento real / dudoso).
4. **Decisión por categoría**: cada categoría tiene una decisión metodológica explícita (filtrar / mantener / filtrar solo en variante robusta / etc.).
5. **Justificación individual**: cada observación lleva una columna `justificacion` con explicación concreta.
6. **Salida auditable**: Excel en `output/debug/_<dominio>_diagnostico.xlsx` con todas las hojas necesarias para inspección humana.
7. **Revisión humana antes del filtro**: el filtro definitivo NO se implementa hasta que el responsable revise el Excel y dé luz verde explícita.

## R3. Distinción entre error de datos y movimiento real

> **Un retorno extremo NO es necesariamente un error.**

Categorías canónicas en cualquier diagnóstico de outliers (ver `METODOLOGIA.md` §5.1 para formulación detallada):

- **A. Datos inválidos / corruptos**: precios fantasma, post-delisting, saltos incompatibles, ticker reutilizado o contaminación de fuente.
- **B. Eventos corporativos mal ajustados**: split, spin-off, reverse-split, dividendo especial, merger sin ajuste retroactivo fiable.
- **C. Movimientos reales extremos**: causa contemporánea verificable (squeeze, IPO, anuncio corporativo, sector rally en la fecha exacta), continuidad diaria, volumen coherente. **No se consideran errores. NO se interpretan como señal predictiva persistente.**
- **D. Casos dudosos**: no se puede verificar causa económica contemporánea ni descartar inconsistencia técnica.

### Causa directa vs contaminación general (R3.1)

> **Un evento corporativo posterior al outlier NO es una causa directa válida.**

Cada outlier debe documentar dos campos independientes:

- `causa_directa_outlier`: qué pasó EN esa fecha concreta (evento ±60 días o causa de mercado del mes).
- `causa_general_sospecha_serie`: patrón global de la serie completa (ratio, saltos, post-delisting).

Si el outlier es anterior al evento corporativo, el evento NO se puede usar como causa directa. La justificación se basa en el patrón global de la serie.

### Decisiones canónicas (R3.2)

| `decision_metodologica` | Modelo base | Modelo robusto |
|---|:---:|:---:|
| `filtrar_como_dato_invalido` | filtra | filtra |
| `filtrar_por_evento_corporativo_mal_ajustado` | filtra | filtra |
| `filtrar_por_prudencia_caso_dudoso` | filtra | filtra |
| `mantener_en_modelo_base` | **mantiene** | filtra |
| `excluir_solo_en_modelo_robusto` | mantiene | filtra |

## R4. Configurabilidad y backwards-compatibility

> **Todo cambio metodológico debe ser configurable desde `config.json` y backwards-compatible con runs anteriores.**

- Cada parámetro nuevo entra como toggle/valor en `config.json`.
- Si el toggle está ausente, valor `null` o `false`, el pipeline se comporta como antes del cambio.
- El `config.json` actual nunca se modifica para cambiar default behavior — se añaden claves nuevas.
- El config se vuelca íntegro al README del Excel (`_readme_rows`).

## R5. Logging y auditoría runtime

> **Toda decisión automática del pipeline debe quedar trazada en `pipeline.log` y/o columnas dedicadas en los Excels intermedios.**

- Por cada outlier filtrado: `[FASE X | filtro] {ticker} {fecha}: r={r:.4f} → NaN (categoría=X, decisión=Y)`.
- Resumen al final de cada fase: contadores de cada categoría aplicada.
- Excels intermedios incluyen columnas de origen del dato (`q_source`, `sigma_source`, `rf_source`, etc.).
- Nada se modifica silenciosamente.

## R6. Reproducibilidad

> **Cualquier resultado debe ser reproducible al 100% desde `config.json` + scripts.**

- Seeds fijas en componentes estocásticos (no aplica al pipeline actual).
- Versiones de dependencias fijadas en `requirements.txt`.
- Constante `VERSION` en `quant_pipeline.py` se incrementa en cada cambio metodológico.
- Los Excels intermedios incluyen metadatos de versión y fecha de ejecución.

## R7. Separación entre diagnóstico e implementación

> **Los scripts de diagnóstico viven en `scripts/` y NO modifican datos.**

- `scripts/diagnostico_outliers.py` → produce solo análisis, nunca filtra.
- `quant_pipeline.py` → aplica filtros leyendo del Excel de diagnóstico previo.
- Esta separación garantiza que el diagnóstico sea inspeccionable y revisable antes de aplicarse.

## R8. Spec original como contrato

> **El `prompt.txt` original es el contrato base. Cualquier desviación se documenta como decisión metodológica explícita.**

- No se cambian valores hardcodeados que el spec define (ej. `lookback_months=12`, `window=36`, etc.) sin justificación documentada.
- Las "Prohibiciones absolutas" del prompt (rf=0, EWMA, shrinkage, dividend hardcoded, β shrink/clip) se respetan salvo decisión metodológica explícita en `docs/METODOLOGIA.md`.
- Si un cambio entra en conflicto con el spec, se documenta en una sección "Desviaciones del spec original" con justificación.

## R9. NO ejecución de filtro sin revisión

> **Claude (u otro asistente) NO implementa un filtro definitivo sobre datos hasta que el responsable haya revisado el Excel de diagnóstico correspondiente y dado autorización explícita.**

Flujo obligatorio:

1. Detectar problema → diagnóstico (script independiente).
2. Generar Excel de diagnóstico → revisión humana.
3. Acordar reglas de clasificación → documentación en `METODOLOGIA.md`.
4. **Esperar autorización explícita** ("procede con la implementación", o equivalente).
5. Implementar filtro → log + columnas auditables.

## R10. Filtros vía `decision_metodologica`, nunca vía umbral mecánico

> **Los filtros sobre datos se aplican leyendo la columna `decision_metodologica` del Excel de diagnóstico, nunca con un umbral mecánico (`abs(r) > 1.0`).**

Razones:
- El umbral solo identifica candidatos; la clasificación humana decide qué hacer con cada uno.
- Garantiza que movimientos reales extremos (Cat C) se preserven en modelo base.
- Garantiza trazabilidad: cada NaN introducido por filtro tiene fila correspondiente en el Excel auditable.
- Permite re-correr el pipeline sin re-clasificar (siempre que el Excel siga vigente).

## R11. Tres escenarios reproducibles obligatorios

> **El pipeline soporta tres modos de filtro paralelos para auditoría y sensibilidad.**

| Escenario | Modo | Filtra |
|---|---|---|
| 0 — Sin filtro | `outlier_filter_mode = "none"` | nada |
| 1 — Filtro base (default) | `outlier_filter_mode = "base"` | A + B + D |
| 2 — Filtro robusto | `outlier_filter_mode = "robust"` | A + B + C + D |

Los tres se pueden ejecutar sin recompilar; cambiar el toggle en `config.json` o pasar `--filter-mode` por CLI.

## R12. Concentración Markowitz NO se mitiga con weight cap

> **La concentración del optimizador media-varianza con ventanas cortas se documenta como limitación inherente del modelo, no se corrige con restricciones adicionales.**

Razones:
- Aplicar weight cap alteraría la hipótesis del portafolio eficiente "puro".
- La inestabilidad inicial está parcialmente controlada por `flag_short_window` (cobertura no se aplica con β rolling estimada en muestra incompleta).
- Las métricas reportan doble vista (periodo completo + periodo estable) para aislar el efecto.
- Documentado en `METODOLOGIA.md` §5.1 con citas: Michaud (1989), López de Prado (2016).

---

## Estado actual del proyecto

| Decisión | Estado | Documentación |
|---|---|---|
| Crash Fase 6 (CAGR con wealth ≤ 0) | ✅ Implementado | METODOLOGIA §10 |
| Excels intermedios por fase | ✅ Implementado | METODOLOGIA §11 |
| Flag CLI `--skip-downloads` | ✅ Implementado | — |
| Flag CLI `--skip-markowitz` | ✅ Implementado | — |
| Skip cobertura durante `flag_short_window` | ✅ Implementado | METODOLOGIA §7 |
| Métricas en periodo estable (post warm-up) | ✅ Implementado | METODOLOGIA §10 |
| Diagnóstico de outliers de retornos (v2: causa directa vs general) | ✅ Diagnóstico generado | METODOLOGIA §5.1 |
| Tres escenarios `outlier_filter_mode` (none/base/robust) | ⏸ **Diseñado, pendiente de implementar** | METODOLOGIA §5.1, rules R10-R11 |
| Filtro de outliers en `compute_returns` vía decision_metodologica | ⏸ **Pendiente de autorización del usuario** | METODOLOGIA §5.1 |
