# Generador de evaluaciones

Proyecto para generar un Excel de valuacion y riesgo con datos financieros reales usando fuentes gratuitas, principalmente Yahoo Finance via `yfinance`.

## Que hace

- Genera un libro nuevo (no requiere plantilla de entrada).
- Crea hoja `Data` con datos, formulas y formato de tabla.
- Crea hoja `Correlaciones` (opcional) con matriz, estadisticas y heatmap.
- Permite agregar o quitar tickers editando `setup.py`.
- Permite configurar CAPM, base de correlacion y ventana de fechas.

## Hoja Data (columnas principales)

- Datos base: `TYPE`, `TICKET`, `PRICE`, `MARKET CAP`, `SHARES OUT (N° ACCIONES)`, `NET INCOME (UTILIDADES)`, `REVENUE (VENTAS)`, `EBITDA`, `ENTERPRISE VALUE`, `NAME`, `CURRENCY`, `SECTOR`, `INDUSTRY`, `SOURCE`, `UPDATED AT`, `ERROR`.
- Multiples y valuacion: `P/E RATIO`, `P/S RATIO`, `EV / EBITDA`, `P/E PROMEDIO`, `P/S PROMEDIO`, `P/E MARKET CAP`, `P/S MARKET CAP`, `P/E PRECIO JUSTO`, `P/S PRECIO JUSTO`, diferencias y status.
- Ratios adicionales: `P/B`, `ROE`, `BETA`, `P/E TRAILING`, `P/E FORWARD`, `DIVIDEND YIELD`, `GROSS MARGIN`, `OPERATING MARGIN`, `PROFIT MARGIN`.
- Riesgo/rendimiento: `CAPM`, `ANNUALIZED RETURN`, `ANNUALIZED STD DEV`, `SHARPE RATIO`, `TREYNOR RATIO`, `ALPHA`.

## Formulas clave

- `CAPM = Rf + beta * (Rm - Rf)`.
- `SHARPE RATIO = (Annualized Return - Rf) / Annualized Std Dev`.
- `TREYNOR RATIO = (Annualized Return - Rf) / Beta`.
- `ALPHA = Annualized Return - CAPM`.

## Configuracion (setup.py)

Parametros mas importantes en `CONFIG`:

- `output_workbook`: ruta de salida.
- `data_sheet_name`: nombre de la hoja de datos.
- `create_correlation_sheet`: activa/desactiva la hoja de correlaciones.
- `correlation_basis`: `annual` o `monthly`.
- `correlation_rolling_months`: solo para `monthly` (12/24/36/48/60).
- `correlation_period`: ventana de descarga de precios (`10y`, `max`, etc.).
- `correlation_start_date` y `correlation_end_date`: opcionales (`YYYY-MM-DD`) o `None` para no filtrar manualmente.
- `correlation_min_periods`: minimo de observaciones compartidas para cada correlacion.
- `capm_risk_free_rate`: `Rf`.
- `capm_market_return`: `Rm`.
- `tickers`: lista de simbolos a procesar.

## Uso

1. Edita `tickers` y configuraciones en `setup.py`.
2. Ejecuta:

```bash
python setup.py
```

3. El archivo se guarda en `output/`.

## Notas

- No se necesita archivo Excel en `input/`.
- La correlacion se calcula con historia comun entre tickers para comparabilidad.
- Si faltan campos para un ticker, algunas celdas pueden quedar vacias.
- Verifica fechas validas en configuracion (ejemplo: abril termina en dia 30).
