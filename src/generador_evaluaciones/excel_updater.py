from __future__ import annotations

from collections.abc import Sequence
from copy import copy
import re
import unicodedata
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell.cell import Cell
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import PatternFill
from openpyxl.formula.translate import Translator
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from .correlation_provider import CorrelationReport
from .models import StockSnapshot
from .static_methods import StaticMethod


RAW_FIELD_ALIASES: dict[str, list[str]] = {
    "security_type": ["TYPE", "TIPO"],
    "ticker": ["TICKET", "TICKER", "SYMBOL"],
    "price": ["PRICE", "PRECIO"],
    "market_cap": ["MARKET CAP", "CAP MARKET", "CAPITALIZATION"],
    "shares_outstanding": ["SHARES OUT (N° ACCIONES)", "SHARES OUT", "SHARES OUTSTANDING"],
    "net_income": ["NET INCOME (UTILIDADES)", "NET INCOME", "UTILIDADES"],
    "revenue": ["REVENUE (VENTAS)", "REVENUE", "VENTAS"],
}

DATA_SHEET_HEADERS = [
    "TYPE",
    "TICKET",
    "PRICE",
    "MARKET CAP",
    "SHARES OUT (N° ACCIONES)",
    "NET INCOME (UTILIDADES)",
    "P/E RATIO",
    "REVENUE (VENTAS)",
    "P/S RATIO",
    "EV / EBITDA",
    "P/E PROMEDIO",
    "P/S PROMEDIO",
    "P/E MARKET CAP",
    "P/S MARKET CAP",
    "P/E PRECIO JUSTO",
    "DIFERENCIA P/E PJ",
    "STATUS P/E PJ",
    "P/S PRECIO JUSTO",
    "DIFERENCIA P/S PJ",
    "STATUS P/S PJ",
    "P/B",
    "ROE",
    "BETA",
    "STATUS BETA",
    "CAPM",
    "ANNUALIZED RETURN",
    "ANNUAL RETURN 1Y",
    "ANNUAL RETURN 3Y",
    "ANNUAL RETURN 5Y",
    "ANNUAL RETURN 10Y",
    "STATUS HISTORIAL",
    "ANNUALIZED STD DEV",
    "SHARPE RATIO",
    "TREYNOR RATIO",
    "ALPHA",
    "STATUS ALPHA",
    "ALTMAN Z-SCORE",
    "STATUS ALTMAN Z",
    "EBITDA",
    "ENTERPRISE VALUE",
    "NAME",
    "CURRENCY",
    "SECTOR",
    "INDUSTRY",
    "P/E TRAILING",
    "P/E FORWARD",
    "DIVIDEND YIELD",
    "GROSS MARGIN",
    "OPERATING MARGIN",
    "PROFIT MARGIN",
    "SOURCE",
    "UPDATED AT",
    "ERROR",
]

USD_FORMAT = '"$"#,##0.00'
NUMBER_2D_FORMAT = "#,##0.00"
INTEGER_FORMAT = "#,##0"
PERCENT_2D_FORMAT = "0.00%"
DATETIME_FORMAT = "yyyy-mm-dd hh:mm:ss"

CURRENCY_COLUMNS = {
    "PRICE",
    "MARKET CAP",
    "NET INCOME (UTILIDADES)",
    "REVENUE (VENTAS)",
    "P/E MARKET CAP",
    "P/S MARKET CAP",
    "P/E PRECIO JUSTO",
    "DIFERENCIA P/E PJ",
    "P/S PRECIO JUSTO",
    "DIFERENCIA P/S PJ",
    "EBITDA",
    "ENTERPRISE VALUE",
}

NUMBER_COLUMNS_2D = {
    "P/E RATIO",
    "P/S RATIO",
    "EV / EBITDA",
    "P/E PROMEDIO",
    "P/S PROMEDIO",
    "P/B",
    "BETA",
    "P/E TRAILING",
    "P/E FORWARD",
    "SHARPE RATIO",
    "TREYNOR RATIO",
    "ALTMAN Z-SCORE",
}

PERCENT_COLUMNS_2D = {
    "ROE",
    "CAPM",
    "ANNUALIZED RETURN",
    "ANNUAL RETURN 1Y",
    "ANNUAL RETURN 3Y",
    "ANNUAL RETURN 5Y",
    "ANNUAL RETURN 10Y",
    "ANNUALIZED STD DEV",
    "ALPHA",
    "DIVIDEND YIELD",
    "GROSS MARGIN",
    "OPERATING MARGIN",
    "PROFIT MARGIN",
}

INTEGER_COLUMNS = {
    "SHARES OUT (N° ACCIONES)",
}

DATETIME_COLUMNS = {
    "UPDATED AT",
}

DIAGONAL_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
STATUS_GOOD_FILL = PatternFill(start_color="63BE7B", end_color="63BE7B", fill_type="solid")
STATUS_MEDIUM_FILL = PatternFill(start_color="FFEB84", end_color="FFEB84", fill_type="solid")
STATUS_LOW_FILL = PatternFill(start_color="F4B183", end_color="F4B183", fill_type="solid")
STATUS_BAD_FILL = PatternFill(start_color="F8696B", end_color="F8696B", fill_type="solid")


@StaticMethod.trace()
def update_main_sheet(sheet: Worksheet, snapshots: Sequence[StockSnapshot], header_row: int | None = None) -> None:
    if header_row is None:
        header_row = detect_header_row(sheet)
    column_map = build_column_map(sheet, header_row)
    if "ticker" not in column_map:
        raise ValueError("No se encontró la columna TICKET/TICKER en la plantilla.")

    table_start_row = header_row + 1
    separator_row = find_first_blank_row(sheet, table_start_row)

    for index, snapshot in enumerate(snapshots, start=1):
        row_number = table_start_row + index - 1
        if row_number >= separator_row:
            sheet.insert_rows(separator_row)
            if separator_row > table_start_row:
                copy_row(sheet, separator_row - 1, separator_row)
            separator_row += 1
        set_if_column_exists(sheet, row_number, column_map, "security_type", snapshot.security_type)
        set_if_column_exists(sheet, row_number, column_map, "ticker", snapshot.ticker)
        set_if_column_exists(sheet, row_number, column_map, "price", snapshot.price)
        set_if_column_exists(sheet, row_number, column_map, "market_cap", snapshot.market_cap)
        set_if_column_exists(sheet, row_number, column_map, "shares_outstanding", snapshot.shares_outstanding)
        set_if_column_exists(sheet, row_number, column_map, "net_income", snapshot.net_income)
        set_if_column_exists(sheet, row_number, column_map, "revenue", snapshot.revenue)

    clear_rows_from(sheet, table_start_row + len(snapshots), separator_row - 1)


@StaticMethod.trace()
def write_data_sheet(
    workbook: Workbook,
    snapshots: Sequence[StockSnapshot],
    sheet_name: str = "Datos API",
    capm_risk_free_rate: float = 0.03,
    capm_market_return: float = 0.10,
    metrics_report: CorrelationReport | None = None,
) -> None:
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]
    sheet = workbook.create_sheet(sheet_name)
    sheet.append(DATA_SHEET_HEADERS)
    header_index = {header: index + 1 for index, header in enumerate(DATA_SHEET_HEADERS)}
    data_start_row = 2
    data_end_row = len(snapshots) + 1
    for snapshot in snapshots:
        row_number = sheet.max_row + 1
        ticker_key = str(snapshot.ticker).strip().upper()
        sheet.append([None] * len(DATA_SHEET_HEADERS))
        set_data_value(sheet, row_number, header_index, "TYPE", snapshot.security_type)
        set_data_value(sheet, row_number, header_index, "TICKET", snapshot.ticker)
        set_data_value(sheet, row_number, header_index, "PRICE", snapshot.price)
        set_data_value(sheet, row_number, header_index, "MARKET CAP", snapshot.market_cap)
        set_data_value(sheet, row_number, header_index, "SHARES OUT (N° ACCIONES)", snapshot.shares_outstanding)
        set_data_value(sheet, row_number, header_index, "NET INCOME (UTILIDADES)", snapshot.net_income)
        set_data_value(sheet, row_number, header_index, "REVENUE (VENTAS)", snapshot.revenue)
        set_data_value(sheet, row_number, header_index, "EBITDA", snapshot.ebitda)
        set_data_value(sheet, row_number, header_index, "ENTERPRISE VALUE", snapshot.enterprise_value)
        set_data_value(sheet, row_number, header_index, "P/B", snapshot.price_to_book)
        set_data_value(sheet, row_number, header_index, "ROE", snapshot.roe)
        set_data_value(sheet, row_number, header_index, "BETA", snapshot.beta)
        set_data_value(sheet, row_number, header_index, "ALTMAN Z-SCORE", snapshot.altman_z_score)
        set_data_value(sheet, row_number, header_index, "ANNUAL RETURN 1Y", snapshot.annual_return_1y)
        set_data_value(sheet, row_number, header_index, "ANNUAL RETURN 3Y", snapshot.annual_return_3y)
        set_data_value(sheet, row_number, header_index, "ANNUAL RETURN 5Y", snapshot.annual_return_5y)
        set_data_value(sheet, row_number, header_index, "ANNUAL RETURN 10Y", snapshot.annual_return_10y)
        set_data_value(sheet, row_number, header_index, "P/E TRAILING", snapshot.trailing_pe)
        set_data_value(sheet, row_number, header_index, "P/E FORWARD", snapshot.forward_pe)
        set_data_value(sheet, row_number, header_index, "DIVIDEND YIELD", snapshot.dividend_yield)
        set_data_value(sheet, row_number, header_index, "GROSS MARGIN", snapshot.gross_margin)
        set_data_value(sheet, row_number, header_index, "OPERATING MARGIN", snapshot.operating_margin)
        set_data_value(sheet, row_number, header_index, "PROFIT MARGIN", snapshot.profit_margin)
        set_data_value(sheet, row_number, header_index, "NAME", snapshot.long_name)
        set_data_value(sheet, row_number, header_index, "CURRENCY", snapshot.currency)
        set_data_value(sheet, row_number, header_index, "SECTOR", snapshot.sector)
        set_data_value(sheet, row_number, header_index, "INDUSTRY", snapshot.industry)
        set_data_value(sheet, row_number, header_index, "SOURCE", snapshot.source)
        set_data_value(sheet, row_number, header_index, "UPDATED AT", snapshot.fetched_at)
        set_data_value(sheet, row_number, header_index, "ERROR", snapshot.error)
        if metrics_report is not None:
            set_data_value(
                sheet,
                row_number,
                header_index,
                "ANNUALIZED RETURN",
                _series_value(metrics_report.annualized_return, ticker_key),
            )
            set_data_value(
                sheet,
                row_number,
                header_index,
                "ANNUALIZED STD DEV",
                _series_value(metrics_report.annualized_std_dev, ticker_key),
            )

        set_formula(sheet, row_number, header_index, "P/E RATIO", f"=IFERROR({column_ref(header_index, 'MARKET CAP')}{row_number}/{column_ref(header_index, 'NET INCOME (UTILIDADES)')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "P/S RATIO", f"=IFERROR({column_ref(header_index, 'MARKET CAP')}{row_number}/{column_ref(header_index, 'REVENUE (VENTAS)')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "EV / EBITDA", f"=IFERROR({column_ref(header_index, 'ENTERPRISE VALUE')}{row_number}/{column_ref(header_index, 'EBITDA')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "P/E PROMEDIO", f"=IFERROR(AVERAGE(${column_ref(header_index, 'P/E RATIO')}${data_start_row}:${column_ref(header_index, 'P/E RATIO')}${data_end_row}),\"\")")
        set_formula(sheet, row_number, header_index, "P/S PROMEDIO", f"=IFERROR(AVERAGE(${column_ref(header_index, 'P/S RATIO')}${data_start_row}:${column_ref(header_index, 'P/S RATIO')}${data_end_row}),\"\")")
        set_formula(sheet, row_number, header_index, "P/E MARKET CAP", f"=IFERROR({column_ref(header_index, 'NET INCOME (UTILIDADES)')}{row_number}*{column_ref(header_index, 'P/E PROMEDIO')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "P/S MARKET CAP", f"=IFERROR({column_ref(header_index, 'REVENUE (VENTAS)')}{row_number}*{column_ref(header_index, 'P/S PROMEDIO')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "P/E PRECIO JUSTO", f"=IFERROR({column_ref(header_index, 'P/E MARKET CAP')}{row_number}/{column_ref(header_index, 'SHARES OUT (N° ACCIONES)')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "DIFERENCIA P/E PJ", f"=IFERROR({column_ref(header_index, 'P/E PRECIO JUSTO')}{row_number}-{column_ref(header_index, 'PRICE')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "STATUS P/E PJ", f"=IF({column_ref(header_index, 'DIFERENCIA P/E PJ')}{row_number}=\"\",\"\",IF({column_ref(header_index, 'DIFERENCIA P/E PJ')}{row_number}>=0,\"INFRAVALORADA\",\"SOBREVALORADA\"))")
        set_formula(sheet, row_number, header_index, "P/S PRECIO JUSTO", f"=IFERROR({column_ref(header_index, 'P/S MARKET CAP')}{row_number}/{column_ref(header_index, 'SHARES OUT (N° ACCIONES)')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "DIFERENCIA P/S PJ", f"=IFERROR({column_ref(header_index, 'P/S PRECIO JUSTO')}{row_number}-{column_ref(header_index, 'PRICE')}{row_number},\"\")")
        set_formula(sheet, row_number, header_index, "STATUS P/S PJ", f"=IF({column_ref(header_index, 'DIFERENCIA P/S PJ')}{row_number}=\"\",\"\",IF({column_ref(header_index, 'DIFERENCIA P/S PJ')}{row_number}>=0,\"INFRAVALORADA\",\"SOBREVALORADA\"))")
        set_formula(
            sheet,
            row_number,
            header_index,
            "CAPM",
            (
                f"=IFERROR(IF({column_ref(header_index, 'BETA')}{row_number}=\"\",\"\","
                f"{capm_risk_free_rate}+{column_ref(header_index, 'BETA')}{row_number}*({capm_market_return}-{capm_risk_free_rate})),\"\")"
            ),
        )
        set_formula(
            sheet,
            row_number,
            header_index,
            "STATUS BETA",
            (
                f"=IF({column_ref(header_index, 'BETA')}{row_number}=\"\",\"\","
                f"IF({column_ref(header_index, 'BETA')}{row_number}<0.8,\"DEFENSIVA\","
                f"IF({column_ref(header_index, 'BETA')}{row_number}<=1.2,\"NEUTRA\",\"AGRESIVA\")))"
            ),
        )
        set_formula(
            sheet,
            row_number,
            header_index,
            "STATUS HISTORIAL",
            (
                f"=IF({column_ref(header_index, 'ANNUAL RETURN 10Y')}{row_number}<>\"\",\"COBERTURA 10Y\","
                f"IF({column_ref(header_index, 'ANNUAL RETURN 5Y')}{row_number}<>\"\",\"COBERTURA 5Y\","
                f"IF({column_ref(header_index, 'ANNUAL RETURN 3Y')}{row_number}<>\"\",\"COBERTURA 3Y\","
                f"IF({column_ref(header_index, 'ANNUAL RETURN 1Y')}{row_number}<>\"\",\"COBERTURA 1Y\",\"SIN HISTORIAL\"))))"
            ),
        )
        set_formula(
            sheet,
            row_number,
            header_index,
            "SHARPE RATIO",
            (
                f"=IFERROR(IF(OR({column_ref(header_index, 'ANNUALIZED RETURN')}{row_number}=\"\","
                f"{column_ref(header_index, 'ANNUALIZED STD DEV')}{row_number}=\"\","
                f"{column_ref(header_index, 'ANNUALIZED STD DEV')}{row_number}=0),\"\","
                f"({column_ref(header_index, 'ANNUALIZED RETURN')}{row_number}-{capm_risk_free_rate})/"
                f"{column_ref(header_index, 'ANNUALIZED STD DEV')}{row_number}),\"\")"
            ),
        )
        set_formula(
            sheet,
            row_number,
            header_index,
            "TREYNOR RATIO",
            (
                f"=IFERROR(IF(OR({column_ref(header_index, 'ANNUALIZED RETURN')}{row_number}=\"\","
                f"{column_ref(header_index, 'BETA')}{row_number}=\"\","
                f"{column_ref(header_index, 'BETA')}{row_number}=0),\"\","
                f"({column_ref(header_index, 'ANNUALIZED RETURN')}{row_number}-{capm_risk_free_rate})/"
                f"{column_ref(header_index, 'BETA')}{row_number}),\"\")"
            ),
        )
        set_formula(
            sheet,
            row_number,
            header_index,
            "ALPHA",
            (
                f"=IFERROR(IF(OR({column_ref(header_index, 'ANNUALIZED RETURN')}{row_number}=\"\","
                f"{column_ref(header_index, 'CAPM')}{row_number}=\"\"),\"\","
                f"{column_ref(header_index, 'ANNUALIZED RETURN')}{row_number}-{column_ref(header_index, 'CAPM')}{row_number}),\"\")"
            ),
        )
        set_formula(
            sheet,
            row_number,
            header_index,
            "STATUS ALPHA",
            (
                f"=IF({column_ref(header_index, 'ALPHA')}{row_number}=\"\",\"\","
                f"IF({column_ref(header_index, 'ALPHA')}{row_number}>0,\"ALFA POSITIVA\","
                f"IF({column_ref(header_index, 'ALPHA')}{row_number}<0,\"ALFA NEGATIVA\",\"ALFA NEUTRA\")))"
            ),
        )
        set_formula(
            sheet,
            row_number,
            header_index,
            "STATUS ALTMAN Z",
            (
                f"=IF({column_ref(header_index, 'ALTMAN Z-SCORE')}{row_number}=\"\",\"\","
                f"IF({column_ref(header_index, 'ALTMAN Z-SCORE')}{row_number}<1.8,\"RIESGO ALTO\","
                f"IF({column_ref(header_index, 'ALTMAN Z-SCORE')}{row_number}<3,\"ZONA GRIS\",\"RIESGO BAJO\")))"
            ),
        )

    apply_data_sheet_formats(sheet, header_index, data_start_row=2, data_end_row=data_end_row)
    create_data_table(sheet, table_name="TablaData")
    StaticMethod.log(f"Hoja {sheet_name} generada con {len(snapshots)} filas y {len(DATA_SHEET_HEADERS)} columnas")


@StaticMethod.trace()
def write_correlation_sheet(
    workbook: Workbook,
    report: CorrelationReport,
    name_by_ticker: dict[str, str] | None = None,
    sheet_name: str = "Correlaciones",
) -> None:
    if sheet_name in workbook.sheetnames:
        del workbook[sheet_name]
    sheet = workbook.create_sheet(sheet_name)

    ordered_tickers = [str(t).strip().upper() for t in report.tickers if str(t).strip()]
    if not ordered_tickers:
        sheet.append(["Ticker"])
        return

    name_lookup = name_by_ticker or {}

    header = [
        "Name",
        "Ticker",
        *ordered_tickers,
        "Annualized Return",
        "Daily Standard Deviation",
        "Monthly Standard Deviation",
        "Annualized Standard Deviation",
    ]
    sheet.append(header)

    matrix_start_col = 3
    matrix_end_col = matrix_start_col + len(ordered_tickers) - 1
    stats_start_col = matrix_end_col + 1

    for row_ticker in ordered_tickers:
        row_values: list[Any] = [name_lookup.get(row_ticker, row_ticker), row_ticker]
        for col_ticker in ordered_tickers:
            value = None
            if (
                not report.correlation.empty
                and row_ticker in report.correlation.index
                and col_ticker in report.correlation.columns
            ):
                raw_value = report.correlation.loc[row_ticker, col_ticker]
                numeric_value = _to_float_or_none(raw_value)
                if numeric_value is not None and pd.notna(numeric_value):
                    value = numeric_value
            if value is None and row_ticker == col_ticker:
                value = 1.0
            row_values.append(value)

        row_values.append(_series_value(report.annualized_return, row_ticker))
        row_values.append(_series_value(report.daily_std_dev, row_ticker))
        row_values.append(_series_value(report.monthly_std_dev, row_ticker))
        row_values.append(_series_value(report.annualized_std_dev, row_ticker))
        sheet.append(row_values)

    row_start = 2
    row_end = len(ordered_tickers) + 1
    for row_number in range(row_start, row_end + 1):
        for column_number in range(matrix_start_col, matrix_end_col + 1):
            cell = sheet.cell(row=row_number, column=column_number)
            cell.number_format = "0.00"

    for row_number in range(row_start, row_end + 1):
        for column_number in range(stats_start_col, stats_start_col + 4):
            sheet.cell(row=row_number, column=column_number).number_format = "0.00%"

    for index, _ in enumerate(ordered_tickers):
        diag_cell = sheet.cell(row=row_start + index, column=matrix_start_col + index)
        diag_cell.fill = DIAGONAL_FILL

    matrix_start_letter = get_column_letter(matrix_start_col)
    matrix_end_letter = get_column_letter(matrix_end_col)
    color_rule = ColorScaleRule(
        start_type="num",
        start_value=-1,
        start_color="F4CCCC",
        mid_type="num",
        mid_value=0,
        mid_color="FFFFFF",
        end_type="num",
        end_value=1,
        end_color="9FC5E8",
    )
    sheet.conditional_formatting.add(f"{matrix_start_letter}{row_start}:{matrix_end_letter}{row_end}", color_rule)

    # Last stats column is 'Annualized Standard Deviation' (4 stats columns total).
    last_column_letter = get_column_letter(stats_start_col + 3)
    table = Table(displayName="TablaCorrelaciones", ref=f"A1:{last_column_letter}{row_end}")
    table_style = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    table.tableStyleInfo = table_style
    sheet.add_table(table)
    sheet.freeze_panes = "C2"

    note_row = row_end + 2
    basis_label = "annual returns" if report.basis == "annual" else f"monthly returns ({report.rolling_months}m rolling)"
    if report.data_start and report.data_end:
        period_label = f"{report.data_start:%Y-%m-%d} to {report.data_end:%Y-%m-%d}"
    else:
        period_label = "N/A"
    sheet.cell(row=note_row, column=1).value = f"Correlation basis: {basis_label}. Data period: {period_label}."

    StaticMethod.log(f"Hoja {sheet_name} generada con matriz {len(ordered_tickers)}x{len(ordered_tickers)}")


@StaticMethod.trace()
def _series_value(series: pd.Series, ticker: str) -> float | None:
    if ticker not in series.index:
        return None
    value = series.loc[ticker]
    if pd.isna(value):
        return None
    return float(value)


@StaticMethod.trace()
def detect_header_row(sheet: Worksheet, max_scan_rows: int = 100) -> int:
    best_row = 1
    best_score = -1
    for row_number in range(1, min(sheet.max_row, max_scan_rows) + 1):
        values = [normalize_text(cell.value) for cell in sheet[row_number]]
        score = 0
        if any(value in {"TICKET", "TICKER", "SYMBOL"} for value in values):
            score += 3
        if any(value in {"PRICE", "PRECIO"} for value in values):
            score += 2
        if any(value in {"MARKETCAP", "CAPMARKET", "CAPITALIZATION"} for value in values):
            score += 2
        if any(value in {"SHARESOUTNACCIONES", "SHARESOUT", "SHARESOUTSTANDING"} for value in values):
            score += 2
        if any(value in {"NETINCOMEUTILIDADES", "NETINCOME", "UTILIDADES"} for value in values):
            score += 2
        if any(value in {"REVENUEVENTAS", "REVENUE", "VENTAS"} for value in values):
            score += 2
        if score > best_score:
            best_score = score
            best_row = row_number
    return best_row


@StaticMethod.trace()
def build_column_map(sheet: Worksheet, header_row: int) -> dict[str, int]:
    header_map: dict[str, int] = {}
    for cell in sheet[header_row]:
        normalized = normalize_text(cell.value)
        if not normalized:
            continue
        column_index = cell.column if isinstance(cell.column, int) else None
        if column_index is None:
            continue
        for field_name, aliases in RAW_FIELD_ALIASES.items():
            if field_name in header_map:
                continue
            if normalized in {normalize_text(alias) for alias in aliases}:
                header_map[field_name] = column_index
    return header_map


@StaticMethod.trace()
def set_if_column_exists(sheet: Worksheet, row_number: int, column_map: dict[str, int], field_name: str, value: Any) -> None:
    column = column_map.get(field_name)
    if column is None or value is None:
        return
    target_cell = sheet.cell(row=row_number, column=column)
    if not isinstance(target_cell, Cell):
        return
    target_cell.value = value


@StaticMethod.trace()
def ensure_row_exists(sheet: Worksheet, row_number: int, template_row: int) -> None:
    if row_number <= sheet.max_row:
        return
    source_row = max(template_row + 1, sheet.max_row)
    sheet.insert_rows(row_number)
    copy_row(sheet, source_row, row_number)


@StaticMethod.trace()
def find_first_blank_row(sheet: Worksheet, start_row: int) -> int:
    for row_number in range(start_row, sheet.max_row + 1):
        if all(cell.value in (None, "") for cell in sheet[row_number]):
            return row_number
    return sheet.max_row + 1


@StaticMethod.trace()
def clear_rows_from(sheet: Worksheet, start_row: int, end_row: int) -> None:
    if end_row < start_row:
        return
    for row_number in range(start_row, end_row + 1):
        for column_index in range(1, sheet.max_column + 1):
            sheet.cell(row=row_number, column=column_index).value = None


@StaticMethod.trace()
def copy_row(sheet: Worksheet, source_row: int, target_row: int) -> None:
    for column_index in range(1, sheet.max_column + 1):
        source_cell = sheet.cell(row=source_row, column=column_index)
        target_cell = sheet.cell(row=target_row, column=column_index)
        if not isinstance(source_cell, Cell) or not isinstance(target_cell, Cell):
            continue
        if source_cell.has_style:
            target_cell._style = copy(source_cell._style)
        if source_cell.hyperlink:
            target_cell._hyperlink = copy(source_cell.hyperlink)
        if isinstance(source_cell.value, str) and source_cell.value.startswith("="):
            try:
                target_cell.value = Translator(source_cell.value, origin=source_cell.coordinate).translate_formula(
                    target_cell.coordinate
                )
            except Exception:
                target_cell.value = source_cell.value
        else:
            target_cell.value = source_cell.value


@StaticMethod.trace()
def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).strip().upper()
    text = unicodedata.normalize("NFKD", text)
    text = text.encode("ascii", "ignore").decode("ascii")
    text = re.sub(r"[^A-Z0-9]+", "", text)
    return text


@StaticMethod.trace()
def set_data_value(sheet: Worksheet, row_number: int, header_index: dict[str, int], header_name: str, value: Any) -> None:
    column = header_index.get(header_name)
    if column is None or value is None:
        return
    target_cell = sheet.cell(row=row_number, column=column)
    if not isinstance(target_cell, Cell):
        return
    target_cell.value = value


@StaticMethod.trace()
def set_formula(sheet: Worksheet, row_number: int, header_index: dict[str, int], header_name: str, formula: str) -> None:
    column = header_index.get(header_name)
    if column is None:
        return
    target_cell = sheet.cell(row=row_number, column=column)
    if not isinstance(target_cell, Cell):
        return
    target_cell.value = formula


@StaticMethod.trace()
def column_ref(header_index: dict[str, int], header_name: str) -> str:
    return get_column_letter(header_index[header_name])


@StaticMethod.trace()
def apply_data_sheet_formats(sheet: Worksheet, header_index: dict[str, int], data_start_row: int, data_end_row: int) -> None:
    if data_end_row < data_start_row:
        return

    for header in CURRENCY_COLUMNS:
        apply_number_format(sheet, header_index, header, data_start_row, data_end_row, USD_FORMAT)

    for header in NUMBER_COLUMNS_2D:
        apply_number_format(sheet, header_index, header, data_start_row, data_end_row, NUMBER_2D_FORMAT)

    for header in PERCENT_COLUMNS_2D:
        apply_number_format(sheet, header_index, header, data_start_row, data_end_row, PERCENT_2D_FORMAT)

    for header in INTEGER_COLUMNS:
        apply_number_format(sheet, header_index, header, data_start_row, data_end_row, INTEGER_FORMAT)

    for header in DATETIME_COLUMNS:
        apply_number_format(sheet, header_index, header, data_start_row, data_end_row, DATETIME_FORMAT)

    apply_difference_heatmap(sheet, header_index, "DIFERENCIA P/E PJ", data_start_row, data_end_row)
    apply_difference_heatmap(sheet, header_index, "DIFERENCIA P/S PJ", data_start_row, data_end_row)
    apply_return_heatmap(sheet, header_index, "ANNUALIZED RETURN", data_start_row, data_end_row)
    apply_return_heatmap(sheet, header_index, "ANNUAL RETURN 1Y", data_start_row, data_end_row)
    apply_return_heatmap(sheet, header_index, "ANNUAL RETURN 3Y", data_start_row, data_end_row)
    apply_return_heatmap(sheet, header_index, "ANNUAL RETURN 5Y", data_start_row, data_end_row)
    apply_return_heatmap(sheet, header_index, "ANNUAL RETURN 10Y", data_start_row, data_end_row)
    apply_status_historial_colors(sheet, header_index, "STATUS HISTORIAL", data_start_row, data_end_row)


@StaticMethod.trace()
def apply_difference_heatmap(
    sheet: Worksheet,
    header_index: dict[str, int],
    header_name: str,
    data_start_row: int,
    data_end_row: int,
) -> None:
    column = header_index.get(header_name)
    if column is None or data_end_row < data_start_row:
        return

    column_letter = get_column_letter(column)
    target_range = f"{column_letter}{data_start_row}:{column_letter}{data_end_row}"

    # Heatmap centered at 0: negatives red, near-zero yellow, positives green.
    color_rule = ColorScaleRule(
        start_type="min",
        start_color="F8696B",
        mid_type="num",
        mid_value=0,
        mid_color="FFEB84",
        end_type="max",
        end_color="63BE7B",
    )
    sheet.conditional_formatting.add(target_range, color_rule)


@StaticMethod.trace()
def apply_return_heatmap(
    sheet: Worksheet,
    header_index: dict[str, int],
    header_name: str,
    data_start_row: int,
    data_end_row: int,
) -> None:
    column = header_index.get(header_name)
    if column is None or data_end_row < data_start_row:
        return

    column_letter = get_column_letter(column)
    target_range = f"{column_letter}{data_start_row}:{column_letter}{data_end_row}"

    # Annual returns heatmap centered at 0: negative red, near-zero yellow, positive green.
    color_rule = ColorScaleRule(
        start_type="min",
        start_color="F8696B",
        mid_type="num",
        mid_value=0,
        mid_color="FFEB84",
        end_type="max",
        end_color="63BE7B",
    )
    sheet.conditional_formatting.add(target_range, color_rule)


@StaticMethod.trace()
def apply_status_historial_colors(
    sheet: Worksheet,
    header_index: dict[str, int],
    header_name: str,
    data_start_row: int,
    data_end_row: int,
) -> None:
    column = header_index.get(header_name)
    if column is None or data_end_row < data_start_row:
        return

    column_letter = get_column_letter(column)
    target_range = f"{column_letter}{data_start_row}:{column_letter}{data_end_row}"
    first_cell = f"{column_letter}{data_start_row}"

    sheet.conditional_formatting.add(
        target_range,
        FormulaRule(formula=[f'{first_cell}="COBERTURA 10Y"'], fill=STATUS_GOOD_FILL),
    )
    sheet.conditional_formatting.add(
        target_range,
        FormulaRule(formula=[f'OR({first_cell}="COBERTURA 5Y",{first_cell}="COBERTURA 3Y")'], fill=STATUS_MEDIUM_FILL),
    )
    sheet.conditional_formatting.add(
        target_range,
        FormulaRule(formula=[f'{first_cell}="COBERTURA 1Y"'], fill=STATUS_LOW_FILL),
    )
    sheet.conditional_formatting.add(
        target_range,
        FormulaRule(formula=[f'{first_cell}="SIN HISTORIAL"'], fill=STATUS_BAD_FILL),
    )


@StaticMethod.trace()
def apply_number_format(
    sheet: Worksheet,
    header_index: dict[str, int],
    header_name: str,
    data_start_row: int,
    data_end_row: int,
    number_format: str,
) -> None:
    column = header_index.get(header_name)
    if column is None:
        return
    for row_number in range(data_start_row, data_end_row + 1):
        sheet.cell(row=row_number, column=column).number_format = number_format


@StaticMethod.trace()
def create_data_table(sheet: Worksheet, table_name: str = "TablaData") -> None:
    if sheet.max_row < 2 or sheet.max_column < 1:
        return

    table_ref = f"A1:{get_column_letter(sheet.max_column)}{sheet.max_row}"
    table = Table(displayName=table_name, ref=table_ref)
    table_style = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    table.tableStyleInfo = table_style
    sheet.add_table(table)


@StaticMethod.trace()
def _to_float_or_none(value: Any) -> float | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    if number != number:
        return None
    return number
