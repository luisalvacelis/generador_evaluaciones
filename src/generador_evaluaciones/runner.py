from __future__ import annotations

from pathlib import Path
from typing import Any

from openpyxl import Workbook

from .correlation_provider import CorrelationProvider
from .data_provider import YahooFinanceProvider
from .excel_updater import write_correlation_sheet, write_data_sheet
from .static_methods import StaticMethod


@StaticMethod.trace()
def run_report(config: dict[str, Any]) -> Path:
    output_path = Path(config["output_workbook"])

    tickers = [str(ticker).strip().upper() for ticker in config.get("tickers", []) if str(ticker).strip()]
    if not tickers:
        raise ValueError("La lista tickers en setup.py está vacía.")

    StaticMethod.log(f"Generando reporte en {output_path}")
    provider = YahooFinanceProvider()
    snapshots = provider.fetch_many(tickers)
    correlation_provider = CorrelationProvider()
    create_correlation_sheet = bool(config.get("create_correlation_sheet", True))

    correlation_matrix = None
    if create_correlation_sheet:
        correlation_matrix = correlation_provider.fetch_correlation_report(
            tickers=tickers,
            basis=str(config.get("correlation_basis", "annual")),
            rolling_months=config.get("correlation_rolling_months"),
            period=str(config.get("correlation_period", "max")),
            min_periods=int(config.get("correlation_min_periods", 30)),
            start_date=config.get("correlation_start_date"),
            end_date=config.get("correlation_end_date"),
        )

    name_by_ticker = {
        snapshot.ticker: (snapshot.long_name or snapshot.ticker)
        for snapshot in snapshots
    }

    StaticMethod.log("Generando libro nuevo desde formulas en codigo (sin plantilla de entrada)")
    workbook = Workbook()
    if workbook.sheetnames:
        del workbook[workbook.sheetnames[0]]
    write_data_sheet(
        workbook,
        snapshots,
        sheet_name=config.get("data_sheet_name", "Data"),
        capm_risk_free_rate=float(config.get("capm_risk_free_rate", 0.03)),
        capm_market_return=float(config.get("capm_market_return", 0.10)),
        metrics_report=correlation_matrix,
    )
    if create_correlation_sheet and correlation_matrix is not None:
        write_correlation_sheet(
            workbook,
            report=correlation_matrix,
            name_by_ticker=name_by_ticker,
            sheet_name=str(config.get("correlation_sheet_name", "Correlaciones")),
        )

    if config.get("recalculate_formulas", True):
        _request_full_recalculation(workbook)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    if config.get("use_excel_recalc", True):
        _recalculate_with_excel(output_path)
    StaticMethod.log(f"Archivo guardado en {output_path}")
    return output_path


@StaticMethod.trace()
def _request_full_recalculation(workbook: Any) -> None:
    calculation = getattr(workbook, "calculation", None)
    if calculation is None:
        return
    for attribute, value in (
        ("calcMode", "auto"),
        ("fullCalcOnLoad", True),
        ("forceFullCalc", True),
        ("calcOnSave", True),
    ):
        try:
            setattr(calculation, attribute, value)
        except Exception:
            continue


@StaticMethod.trace()
def _recalculate_with_excel(output_path: Path) -> None:
    try:
        import win32com.client  # type: ignore[import-not-found]
    except Exception:
        return

    excel = None
    workbook = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        workbook = excel.Workbooks.Open(str(output_path))
        workbook.RefreshAll()
        excel.CalculateFullRebuild()
        workbook.Save()
    except Exception:
        return
    finally:
        if workbook is not None:
            workbook.Close(SaveChanges=True)
        if excel is not None:
            excel.Quit()
