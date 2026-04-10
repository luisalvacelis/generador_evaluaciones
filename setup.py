from __future__ import annotations

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from generador_evaluaciones.runner import run_report  # type: ignore[reportMissingImports]
from generador_evaluaciones.static_methods import StaticMethod  # type: ignore[reportMissingImports]

OUTPUT_DIR = ROOT / "output"


CONFIG = {
    "output_workbook": str(OUTPUT_DIR / f"evaluaciones_{StaticMethod.current_datetime_format('%Y%m%d%H%M%S')}.xlsx"),
    "output_only_data_sheet": True,
    "data_sheet_name": "Data",
    "create_correlation_sheet": True,
    "correlation_sheet_name": "Correlaciones",
    # correlation_basis: "annual" or "monthly"
    "correlation_basis": "annual",
    # Required only when correlation_basis is "monthly": 12, 24, 36, 48, or 60.
    "correlation_rolling_months": 24,
    "correlation_period": "10y",
    # Optional, format: "YYYY-MM-DD". For annual basis, start at previous year-end to include first full year.
    "correlation_start_date": "",
    "correlation_end_date": "",
    "correlation_min_periods": 3,
    # CAPM = Rf + beta * (Rm - Rf)
    "capm_risk_free_rate": 0.045,
    "capm_market_return": 0.10,
    "tickers": [
        "SMFG",
        "GS",
        "NVDA",
        "MU",
        "QCOM",
        "ASML",
        "CAT",
        "AMZN",
        "GOOGL",
        "PLTR",
        "MSFT",
    ],
    "extra_metrics": True,
}


if __name__ == "__main__":
    StaticMethod.log("Iniciando generador de evaluaciones")
    StaticMethod.log(f"Salida configurada: {CONFIG['output_workbook']}")
    StaticMethod.log(f"Tickers configurados: {', '.join(CONFIG['tickers'])}")
    run_report(CONFIG)
