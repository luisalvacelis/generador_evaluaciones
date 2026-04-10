from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime
from typing import Any

import numpy as np
import pandas as pd
import yfinance as yf

from .static_methods import StaticMethod


@dataclass(slots=True)
class CorrelationReport:
    tickers: list[str]
    correlation: pd.DataFrame
    annualized_return: pd.Series
    daily_std_dev: pd.Series
    monthly_std_dev: pd.Series
    annualized_std_dev: pd.Series
    basis: str
    rolling_months: int | None
    data_start: datetime | None
    data_end: datetime | None


class CorrelationProvider:
    ALLOWED_ROLLING_MONTHS = {12, 24, 36, 48, 60}

    @StaticMethod.trace()
    def fetch_correlation_report(
        self,
        tickers: list[str],
        basis: str = "annual",
        rolling_months: int | None = None,
        period: str = "max",
        min_periods: int = 12,
        start_date: str | None = None,
        end_date: str | None = None,
    ) -> CorrelationReport:
        cleaned_tickers = [str(ticker).strip().upper() for ticker in tickers if str(ticker).strip()]

        normalized_basis = basis.strip().lower()
        if normalized_basis not in {"annual", "monthly"}:
            raise ValueError("correlation_basis debe ser 'annual' o 'monthly'.")

        if normalized_basis == "monthly":
            if rolling_months is None:
                raise ValueError(
                    "Para correlation_basis='monthly' debes indicar correlation_rolling_months (12/24/36/48/60)."
                )
            if rolling_months not in self.ALLOWED_ROLLING_MONTHS:
                raise ValueError("correlation_rolling_months debe ser 12, 24, 36, 48 o 60.")

        try:
            downloaded = yf.download(
                tickers=cleaned_tickers,
                period=period,
                interval="1d",
                progress=False,
                auto_adjust=False,
                group_by="column",
                threads=True,
            )
        except Exception as exc:
            StaticMethod.log(f"No se pudieron descargar precios para correlaciones: {exc}")
            return self._empty_report(basis=normalized_basis, rolling_months=rolling_months, tickers=cleaned_tickers)

        close_prices = self._extract_close_prices(downloaded, cleaned_tickers)
        if close_prices.empty:
            return self._empty_report(basis=normalized_basis, rolling_months=rolling_months, tickers=cleaned_tickers)

        # Constrain to the common history so all pairwise correlations are comparable.
        aligned_prices = close_prices.dropna(how="any")
        aligned_prices = self._apply_date_bounds(aligned_prices, start_date=start_date, end_date=end_date)
        if aligned_prices.empty:
            return self._empty_report(basis=normalized_basis, rolling_months=rolling_months, tickers=cleaned_tickers)

        daily_returns = aligned_prices.pct_change().dropna(how="all")
        monthly_prices = aligned_prices.resample("ME").last()
        monthly_prices = self._drop_incomplete_last_month(monthly_prices, aligned_prices)
        monthly_returns = monthly_prices.pct_change().dropna(how="all")
        annual_prices = aligned_prices.resample("YE").last()
        annual_returns = annual_prices.pct_change().dropna(how="all")
        annual_returns = self._filter_full_calendar_years(annual_returns, aligned_prices, start_date=start_date, end_date=end_date)
        if normalized_basis == "monthly":
            monthly_window = 0 if rolling_months is None else int(rolling_months)
            correlation_input = monthly_returns.tail(monthly_window)
        else:
            correlation_input = annual_returns

        if correlation_input.empty:
            correlation = pd.DataFrame(index=cleaned_tickers, columns=cleaned_tickers, dtype=float)
        else:
            correlation = correlation_input.corr(min_periods=min_periods)
            correlation = correlation.reindex(index=cleaned_tickers, columns=cleaned_tickers)

        for ticker in cleaned_tickers:
            if ticker in correlation.index and ticker in correlation.columns:
                correlation.loc[ticker, ticker] = 1.0

        annualized_return = self._annualized_return_from_daily(daily_returns, cleaned_tickers)
        daily_std_dev = self._series_reindex(daily_returns.std(), cleaned_tickers)
        monthly_std_dev = self._series_reindex(monthly_returns.std(), cleaned_tickers)
        annualized_std_dev = daily_std_dev * np.sqrt(252)

        if not correlation_input.empty:
            data_start = correlation_input.index.min().to_pydatetime()
            data_end = correlation_input.index.max().to_pydatetime()
        elif not aligned_prices.empty:
            data_start = aligned_prices.index.min().to_pydatetime()
            data_end = aligned_prices.index.max().to_pydatetime()
        else:
            data_start = None
            data_end = None

        return CorrelationReport(
            tickers=cleaned_tickers,
            correlation=correlation,
            annualized_return=annualized_return,
            daily_std_dev=daily_std_dev,
            monthly_std_dev=monthly_std_dev,
            annualized_std_dev=annualized_std_dev,
            basis=normalized_basis,
            rolling_months=rolling_months,
            data_start=data_start,
            data_end=data_end,
        )

    @StaticMethod.trace()
    def _empty_report(
        self,
        basis: str,
        rolling_months: int | None,
        tickers: list[str] | None = None,
    ) -> CorrelationReport:
        ticker_list = tickers or []
        empty_series = pd.Series(index=ticker_list, dtype=float)
        empty_df = pd.DataFrame(index=ticker_list, columns=ticker_list, dtype=float)
        for ticker in ticker_list:
            empty_df.loc[ticker, ticker] = 1.0
        return CorrelationReport(
            tickers=ticker_list,
            correlation=empty_df,
            annualized_return=empty_series,
            daily_std_dev=empty_series,
            monthly_std_dev=empty_series,
            annualized_std_dev=empty_series,
            basis=basis.strip().lower(),
            rolling_months=rolling_months,
            data_start=None,
            data_end=None,
        )

    @StaticMethod.trace()
    def _annualized_return_from_daily(self, daily_returns: pd.DataFrame, tickers: list[str]) -> pd.Series:
        if daily_returns.empty:
            return pd.Series(index=tickers, dtype=float)

        compounded_growth = (1.0 + daily_returns).prod()
        observation_count = daily_returns.count()
        with np.errstate(divide="ignore", invalid="ignore"):
            annualized = compounded_growth.pow(252 / observation_count) - 1.0
        return self._series_reindex(annualized, tickers)

    @StaticMethod.trace()
    def _series_reindex(self, series: pd.Series, tickers: list[str]) -> pd.Series:
        return series.reindex(tickers)

    @StaticMethod.trace()
    def _apply_date_bounds(
        self,
        prices: pd.DataFrame,
        start_date: str | None,
        end_date: str | None,
    ) -> pd.DataFrame:
        bounded = prices
        if start_date:
            start_ts = pd.to_datetime(start_date)
            bounded = bounded[bounded.index >= start_ts]
        if end_date:
            end_ts = pd.to_datetime(end_date)
            bounded = bounded[bounded.index <= end_ts]
        return bounded

    @StaticMethod.trace()
    def _drop_incomplete_last_month(self, monthly_prices: pd.DataFrame, aligned_prices: pd.DataFrame) -> pd.DataFrame:
        if monthly_prices.empty or aligned_prices.empty:
            return monthly_prices
        last_trading_date = aligned_prices.index.max()
        month_end = last_trading_date.to_period("M").to_timestamp("M")
        if last_trading_date.date() < month_end.date() and monthly_prices.index[-1].date() == month_end.date():
            return monthly_prices.iloc[:-1]
        return monthly_prices

    @StaticMethod.trace()
    def _filter_full_calendar_years(
        self,
        annual_returns: pd.DataFrame,
        aligned_prices: pd.DataFrame,
        start_date: str | None,
        end_date: str | None,
    ) -> pd.DataFrame:
        if annual_returns.empty or aligned_prices.empty:
            return annual_returns

        # If user gave explicit dates, keep those years as requested.
        if start_date or end_date:
            return annual_returns

        first_date = aligned_prices.index.min()
        last_date = aligned_prices.index.max()

        start_year = first_date.year
        if first_date.month > 1:
            start_year += 1

        end_year = last_date.year
        if last_date.month < 12:
            end_year -= 1

        if end_year < start_year:
            return annual_returns.iloc[0:0]

        year_index = pd.DatetimeIndex(annual_returns.index).year
        return annual_returns[(year_index >= start_year) & (year_index <= end_year)]

    @StaticMethod.trace()
    def _extract_close_prices(self, downloaded: Any, tickers: list[str]) -> pd.DataFrame:
        if downloaded is None or getattr(downloaded, "empty", True):
            return pd.DataFrame()

        if isinstance(downloaded.columns, pd.MultiIndex):
            if "Close" not in downloaded.columns.get_level_values(0):
                return pd.DataFrame()
            close_prices = downloaded["Close"].copy()
            if isinstance(close_prices, pd.Series):
                close_prices = close_prices.to_frame(name=tickers[0])
            close_prices = close_prices.reindex(columns=tickers)
            return close_prices

        if "Close" in downloaded.columns:
            close_prices = downloaded[["Close"]].copy()
            close_prices.columns = [tickers[0]]
            return close_prices

        return pd.DataFrame()
