from __future__ import annotations

from html import unescape
import re
from datetime import timedelta
from typing import Any

import requests
import yfinance as yf

from .models import StockSnapshot
from .static_methods import StaticMethod


class YahooFinanceProvider:
    def __init__(self) -> None:
        self._fx_cache: dict[tuple[str, str], float] = {}
        self._finviz_snapshot_cache: dict[str, dict[str, str]] = {}
        self._finviz_session = requests.Session()
        self._finviz_session.headers.update(
            {
                "User-Agent": (
                    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/123.0.0.0 Safari/537.36"
                )
            }
        )

    @StaticMethod.trace()
    def fetch_many(self, tickers: list[str]) -> list[StockSnapshot]:
        StaticMethod.log(f"Procesando {len(tickers)} tickers: {', '.join(tickers)}")
        return [self.fetch(ticker) for ticker in tickers]

    @StaticMethod.trace()
    def fetch(self, ticker: str) -> StockSnapshot:
        snapshot = StockSnapshot.now(ticker=ticker.upper().strip())
        try:
            StaticMethod.log(f"Consultando datos de mercado para {snapshot.ticker}")
            used_finviz_fallback = False
            finviz_snapshot: dict[str, str] | None = None

            def get_finviz_snapshot() -> dict[str, str]:
                nonlocal finviz_snapshot
                if finviz_snapshot is None:
                    finviz_snapshot = self._fetch_finviz_snapshot_map(snapshot.ticker)
                return finviz_snapshot

            instrument = yf.Ticker(snapshot.ticker)
            info = self._safe_get_info(instrument)
            fast_info = self._safe_get_fast_info(instrument)
            price = self._first_number(
                fast_info,
                ["lastPrice", "regularMarketPrice", "previousClose"],
            )
            if price is None:
                price = self._history_close(instrument)
            annual_return_1y, annual_return_3y, annual_return_5y, annual_return_10y = self._compute_trailing_annual_returns(
                instrument
            )
            market_cap = self._first_number(info, ["marketCap"]) or self._first_number(fast_info, ["market_cap"])
            shares_outstanding = self._first_number(info, ["sharesOutstanding", "impliedSharesOutstanding"])
            currency = self._first_text(info, ["currency", "financialCurrency"])
            financial_currency = self._first_text(info, ["financialCurrency", "currency"])
            revenue, net_income = self._pick_revenue_net_income(
                instrument=instrument,
                info=info,
                currency=currency,
                financial_currency=financial_currency,
            )
            ebitda = self._first_number(info, ["ebitda"])
            enterprise_value = self._first_number(info, ["enterpriseValue"])
            price_to_book = self._first_number(info, ["priceToBook"])
            roe = self._normalize_ratio(self._first_number(info, ["returnOnEquity"]), threshold=1.0)
            beta = self._first_number(info, ["beta"])
            if beta is None:
                beta = self._finviz_number(get_finviz_snapshot(), "Beta")
                if beta is not None:
                    used_finviz_fallback = True
                    StaticMethod.log(f"{snapshot.ticker}: beta obtenido desde Finviz fallback")
            trailing_pe = self._first_number(info, ["trailingPE"])
            if trailing_pe is None:
                trailing_pe = self._finviz_number(get_finviz_snapshot(), "P/E")
                if trailing_pe is not None:
                    used_finviz_fallback = True
            forward_pe = self._first_number(info, ["forwardPE"])
            if forward_pe is None:
                forward_pe = self._finviz_number(get_finviz_snapshot(), "Forward P/E")
                if forward_pe is not None:
                    used_finviz_fallback = True
            dividend_yield = self._extract_dividend_yield(
                info=info,
                price=price,
                currency=currency,
                financial_currency=financial_currency,
            )
            if dividend_yield is None:
                dividend_yield = self._finviz_percent(get_finviz_snapshot(), "Dividend %")
                if dividend_yield is not None:
                    used_finviz_fallback = True
            gross_margin = self._normalize_ratio(self._first_number(info, ["grossMargins"]), threshold=1.0)
            if gross_margin is None:
                gross_margin = self._finviz_percent(get_finviz_snapshot(), "Gross Margin")
                if gross_margin is not None:
                    used_finviz_fallback = True
            operating_margin = self._normalize_ratio(self._first_number(info, ["operatingMargins"]), threshold=1.0)
            if operating_margin is None:
                operating_margin = self._finviz_percent(get_finviz_snapshot(), "Oper. Margin")
                if operating_margin is not None:
                    used_finviz_fallback = True
            profit_margin = self._normalize_ratio(self._first_number(info, ["profitMargins"]), threshold=1.0)
            if profit_margin is None:
                profit_margin = self._finviz_percent(get_finviz_snapshot(), "Profit Margin")
                if profit_margin is not None:
                    used_finviz_fallback = True
            long_name = self._first_text(info, ["longName", "shortName"])
            sector = self._first_text(info, ["sector"])
            industry = self._first_text(info, ["industry"])
            quote_type = self._first_text(info, ["quoteType"])

            if price_to_book is None:
                price_to_book = self._finviz_number(get_finviz_snapshot(), "P/B")
                if price_to_book is not None:
                    used_finviz_fallback = True
            if roe is None:
                roe = self._finviz_percent(get_finviz_snapshot(), "ROE")
                if roe is not None:
                    used_finviz_fallback = True

            if market_cap is None and price is not None and shares_outstanding is not None:
                market_cap = price * shares_outstanding
            if shares_outstanding is None and market_cap is not None and price not in (None, 0):
                shares_outstanding = market_cap / price
            working_capital = self._latest_balance_value(instrument, ["Working Capital"])
            if working_capital is None:
                current_assets = self._latest_balance_value(instrument, ["Current Assets", "Total Current Assets"])
                current_liabilities = self._latest_balance_value(
                    instrument,
                    ["Current Liabilities", "Total Current Liabilities"],
                )
                if current_assets is not None and current_liabilities is not None:
                    working_capital = current_assets - current_liabilities
            total_assets = self._latest_balance_value(instrument, ["Total Assets"])
            retained_earnings = self._latest_balance_value(instrument, ["Retained Earnings"])
            ebit = self._latest_statement_value(instrument, ["EBIT"])
            total_liabilities = self._latest_balance_value(
                instrument,
                ["Total Liabilities Net Minority Interest", "Total Liabilities"],
            )

            # Keep all Altman inputs in a common currency (quote currency).
            working_capital = self._convert_value(working_capital, financial_currency, currency)
            total_assets = self._convert_value(total_assets, financial_currency, currency)
            retained_earnings = self._convert_value(retained_earnings, financial_currency, currency)
            ebit = self._convert_value(ebit, financial_currency, currency)
            total_liabilities = self._convert_value(total_liabilities, financial_currency, currency)

            altman_z_score = self._compute_altman_z_score(
                working_capital=working_capital,
                retained_earnings=retained_earnings,
                ebit=ebit,
                market_value_equity=market_cap,
                sales=revenue,
                total_assets=total_assets,
                total_liabilities=total_liabilities,
            )
            if enterprise_value is None:
                enterprise_value = self._estimate_enterprise_value(info, market_cap)
            if revenue not in (None, 0) and market_cap is not None:
                price_to_sales = market_cap / revenue
            else:
                price_to_sales = None
            if price_to_sales is None:
                price_to_sales = self._finviz_number(get_finviz_snapshot(), "P/S")
                if price_to_sales is not None:
                    used_finviz_fallback = True
            if enterprise_value is not None and ebitda not in (None, 0):
                ev_to_ebitda = enterprise_value / ebitda
            else:
                ev_to_ebitda = None
            if ev_to_ebitda is None:
                ev_to_ebitda = self._finviz_number(get_finviz_snapshot(), "EV/EBITDA")
                if ev_to_ebitda is not None:
                    used_finviz_fallback = True

            snapshot.source = "yahoo_finance"
            if used_finviz_fallback:
                snapshot.source = "yahoo_finance+finviz"
            snapshot.security_type = self._normalize_type(quote_type)
            snapshot.long_name = long_name
            snapshot.currency = currency
            snapshot.sector = sector
            snapshot.industry = industry
            snapshot.price = price
            snapshot.market_cap = market_cap
            snapshot.shares_outstanding = shares_outstanding
            snapshot.net_income = net_income
            snapshot.revenue = revenue
            snapshot.ebitda = ebitda
            snapshot.enterprise_value = enterprise_value
            snapshot.price_to_book = price_to_book
            snapshot.roe = roe
            snapshot.beta = beta
            snapshot.altman_z_score = altman_z_score
            snapshot.annual_return_1y = annual_return_1y
            snapshot.annual_return_3y = annual_return_3y
            snapshot.annual_return_5y = annual_return_5y
            snapshot.annual_return_10y = annual_return_10y
            snapshot.price_to_sales = price_to_sales
            snapshot.ev_to_ebitda = ev_to_ebitda
            snapshot.trailing_pe = trailing_pe
            snapshot.forward_pe = forward_pe
            snapshot.dividend_yield = dividend_yield
            snapshot.gross_margin = gross_margin
            snapshot.operating_margin = operating_margin
            snapshot.profit_margin = profit_margin
            if currency and financial_currency and currency != financial_currency:
                StaticMethod.log(
                    f"{snapshot.ticker}: revenue/net income convertidos de {financial_currency} a {currency}"
                )
            StaticMethod.log(
                f"{snapshot.ticker} actualizado: price={snapshot.price}, market_cap={snapshot.market_cap}, net_income={snapshot.net_income}, revenue={snapshot.revenue}"
            )
            return snapshot
        except Exception as exc:
            snapshot.error = str(exc)
            StaticMethod.log(f"Error obteniendo {snapshot.ticker}: {exc}")
            return snapshot

    @StaticMethod.trace()
    def _safe_get_info(self, instrument: Any) -> dict[str, Any]:
        try:
            info = instrument.get_info()
        except Exception:
            try:
                info = instrument.info
            except Exception:
                info = {}
        return info or {}

    @StaticMethod.trace()
    def _safe_get_fast_info(self, instrument: Any) -> dict[str, Any]:
        try:
            fast_info = dict(instrument.fast_info)
        except Exception:
            fast_info = {}
        return fast_info

    @StaticMethod.trace()
    def _history_close(self, instrument: Any) -> float | None:
        try:
            history = instrument.history(period="5d", auto_adjust=False)
        except Exception:
            return None
        if history is None or history.empty or "Close" not in history:
            return None
        close_series = history["Close"].dropna()
        if close_series.empty:
            return None
        return self._to_float(close_series.iloc[-1])

    @StaticMethod.trace()
    def _compute_trailing_annual_returns(self, instrument: Any) -> tuple[float | None, float | None, float | None, float | None]:
        try:
            history = instrument.history(period="max", auto_adjust=True)
        except Exception:
            return (None, None, None, None)
        if history is None or history.empty or "Close" not in history:
            return (None, None, None, None)

        close_series = history["Close"].dropna()
        if close_series.empty:
            return (None, None, None, None)

        return (
            self._annualized_return_for_years(close_series, 1),
            self._annualized_return_for_years(close_series, 3),
            self._annualized_return_for_years(close_series, 5),
            self._annualized_return_for_years(close_series, 10),
        )

    @StaticMethod.trace()
    def _annualized_return_for_years(self, close_series: Any, years: int) -> float | None:
        if close_series is None or len(close_series) < 2:
            return None

        end_date = close_series.index.max()
        end_price = self._to_float(close_series.iloc[-1])
        if end_price in (None, 0):
            return None

        target_date = end_date - timedelta(days=365 * years)
        candidates = close_series[close_series.index <= target_date]
        if candidates.empty:
            return None

        start_price = self._to_float(candidates.iloc[-1])
        if start_price in (None, 0):
            return None

        try:
            return (end_price / start_price) ** (1.0 / years) - 1.0
        except Exception:
            return None

    @StaticMethod.trace()
    def _latest_statement_value(self, instrument: Any, row_names: list[str]) -> float | None:
        for statement_name in ("income_stmt", "financials", "quarterly_income_stmt"):
            statement = getattr(instrument, statement_name, None)
            if statement is None:
                continue
            for row_name in row_names:
                if row_name in statement.index:
                    series = statement.loc[row_name].dropna()
                    if not series.empty:
                        return self._to_float(series.iloc[0])
        return None

    @StaticMethod.trace()
    def _latest_balance_value(self, instrument: Any, row_names: list[str]) -> float | None:
        for statement_name in ("balance_sheet", "quarterly_balance_sheet"):
            statement = getattr(instrument, statement_name, None)
            if statement is None:
                continue
            for row_name in row_names:
                if row_name in statement.index:
                    series = statement.loc[row_name].dropna()
                    if not series.empty:
                        return self._to_float(series.iloc[0])
        return None

    @StaticMethod.trace()
    def _compute_altman_z_score(
        self,
        working_capital: float | None,
        retained_earnings: float | None,
        ebit: float | None,
        market_value_equity: float | None,
        sales: float | None,
        total_assets: float | None,
        total_liabilities: float | None,
    ) -> float | None:
        if total_assets in (None, 0) or total_liabilities in (None, 0):
            return None
        required_values = [
            working_capital,
            retained_earnings,
            ebit,
            market_value_equity,
            sales,
        ]
        if any(value is None for value in required_values):
            return None

        wc_ta = working_capital / total_assets
        re_ta = retained_earnings / total_assets
        ebit_ta = ebit / total_assets
        mve_tl = market_value_equity / total_liabilities
        sales_ta = sales / total_assets
        return 1.2 * wc_ta + 1.4 * re_ta + 3.3 * ebit_ta + 0.6 * mve_tl + 1.0 * sales_ta

    @StaticMethod.trace()
    def _pick_revenue_net_income(
        self,
        instrument: Any,
        info: dict[str, Any],
        currency: str | None,
        financial_currency: str | None,
    ) -> tuple[float | None, float | None]:
        revenue = self._first_number(info, ["totalRevenue"])
        net_income = self._first_number(info, ["netIncomeToCommon", "netIncome"])

        if revenue is None:
            revenue = self._latest_statement_value(instrument, ["Total Revenue", "Revenue"])
        if net_income is None:
            net_income = self._latest_statement_value(instrument, ["Net Income Common Stockholders", "Net Income"])

        converted_revenue = self._convert_value(revenue, financial_currency, currency)
        converted_net_income = self._convert_value(net_income, financial_currency, currency)
        return converted_revenue, converted_net_income

    @StaticMethod.trace()
    def _convert_value(
        self,
        value: float | None,
        from_currency: str | None,
        to_currency: str | None,
    ) -> float | None:
        if value is None:
            return None
        source = (from_currency or "").upper().strip()
        target = (to_currency or "").upper().strip()
        if not source or not target or source == target:
            return value

        rate = self._get_fx_rate(source, target)
        if rate is None:
            return value
        return value * rate

    @StaticMethod.trace()
    def _get_fx_rate(self, from_currency: str, to_currency: str) -> float | None:
        key = (from_currency, to_currency)
        if key in self._fx_cache:
            return self._fx_cache[key]

        direct_symbol = f"{from_currency}{to_currency}=X"
        inverse_symbol = f"{to_currency}{from_currency}=X"
        direct_rate = self._extract_fx_price(direct_symbol)
        if direct_rate not in (None, 0):
            self._fx_cache[key] = direct_rate
            return direct_rate

        inverse_rate = self._extract_fx_price(inverse_symbol)
        if inverse_rate not in (None, 0):
            computed = 1.0 / inverse_rate
            self._fx_cache[key] = computed
            return computed
        return None

    @StaticMethod.trace()
    def _extract_fx_price(self, symbol: str) -> float | None:
        try:
            fx = yf.Ticker(symbol)
            fast = self._safe_get_fast_info(fx)
            rate = self._first_number(fast, ["lastPrice", "regularMarketPrice", "previousClose"])
            if rate not in (None, 0):
                return rate
            history = fx.history(period="5d", auto_adjust=False)
            if history is not None and not history.empty and "Close" in history:
                series = history["Close"].dropna()
                if not series.empty:
                    return self._to_float(series.iloc[-1])
        except Exception:
            return None
        return None

    @StaticMethod.trace()
    def _estimate_enterprise_value(self, info: dict[str, Any], market_cap: float | None) -> float | None:
        if market_cap is None:
            return None
        total_debt = self._first_number(info, ["totalDebt"]) or 0.0
        total_cash = self._first_number(info, ["totalCash"]) or 0.0
        minority_interest = self._first_number(info, ["minorityInterest"]) or 0.0
        preferred_stock = self._first_number(info, ["preferredStock"]) or 0.0
        return market_cap + total_debt + minority_interest + preferred_stock - total_cash

    @StaticMethod.trace()
    def _normalize_type(self, quote_type: str | None) -> str | None:
        if not quote_type:
            return None
        value = quote_type.upper()
        if value in {"ETF", "MUTUALFUND", "MUTUAL_FUND"}:
            return "ETF"
        if value in {"EQUITY", "STOCK"}:
            return "STOCK"
        return value

    @StaticMethod.trace()
    def _first_number(self, data: dict[str, Any], keys: list[str]) -> float | None:
        for key in keys:
            if key not in data:
                continue
            value = self._to_float(data.get(key))
            if value is not None:
                return value
        return None

    @StaticMethod.trace()
    def _first_text(self, data: dict[str, Any], keys: list[str]) -> str | None:
        for key in keys:
            value = data.get(key)
            if value not in (None, ""):
                return str(value)
        return None

    @StaticMethod.trace()
    def _to_float(self, value: Any) -> float | None:
        if value in (None, ""):
            return None
        try:
            number = float(value)
        except (TypeError, ValueError):
            return None
        if number != number:
            return None
        return number

    @StaticMethod.trace()
    def _normalize_ratio(self, value: float | None, threshold: float = 1.0) -> float | None:
        if value is None:
            return None
        # Some fields come as percent points (2.69) instead of fraction (0.0269).
        if abs(value) > threshold:
            return value / 100.0
        return value

    @StaticMethod.trace()
    def _extract_dividend_yield(
        self,
        info: dict[str, Any],
        price: float | None,
        currency: str | None,
        financial_currency: str | None,
    ) -> float | None:
        raw_yield = self._first_number(info, ["dividendYield"])
        normalized_raw_yield = self._normalize_ratio(raw_yield, threshold=0.25)

        annual_dividend = self._first_number(info, ["trailingAnnualDividendRate", "lastDividendValue"])
        annual_dividend_converted = self._convert_value(annual_dividend, financial_currency, currency)
        computed_yield = None
        if annual_dividend_converted is not None and price not in (None, 0):
            # Investing commonly displays yield as annual cash dividend divided by current price.
            computed_yield = annual_dividend_converted / price

        if normalized_raw_yield is None:
            return computed_yield
        if computed_yield is None:
            return normalized_raw_yield

        source_currency = (financial_currency or "").upper().strip()
        target_currency = (currency or "").upper().strip()
        if source_currency and target_currency and source_currency != target_currency:
            # For cross-currency ADRs, conservative selection avoids overstated yields.
            return min(normalized_raw_yield, computed_yield)
        return normalized_raw_yield

    @StaticMethod.trace()
    def _fetch_finviz_snapshot_map(self, ticker: str) -> dict[str, str]:
        normalized_ticker = str(ticker).strip().upper()
        if normalized_ticker in self._finviz_snapshot_cache:
            return self._finviz_snapshot_cache[normalized_ticker]

        html_text = self._fetch_finviz_quote_html(normalized_ticker)
        if not html_text:
            self._finviz_snapshot_cache[normalized_ticker] = {}
            return {}

        snapshot_map = self._extract_finviz_snapshot_map(html_text)
        self._finviz_snapshot_cache[normalized_ticker] = snapshot_map
        return snapshot_map

    @StaticMethod.trace()
    def _fetch_finviz_quote_html(self, ticker: str) -> str | None:
        url = f"https://finviz.com/quote.ashx?t={ticker}&p=d"
        try:
            response = self._finviz_session.get(url, timeout=15)
        except Exception:
            return None
        if response.status_code != 200:
            return None
        return response.text

    @StaticMethod.trace()
    def _extract_finviz_snapshot_map(self, html_text: str) -> dict[str, str]:
        # Finviz quote page renders each metric as label/value pairs in the snapshot table.
        pattern = (
            r'snapshot-td-label">([^<]+)</div>\s*</td>\s*<td[^>]*>\s*'
            r'<div class="snapshot-td-content"><b>(.*?)</b>'
        )
        pairs = re.findall(pattern, html_text, flags=re.IGNORECASE | re.DOTALL)
        snapshot_map: dict[str, str] = {}
        for raw_label, raw_value in pairs:
            label = unescape(raw_label).strip()
            value_no_tags = re.sub(r"<[^>]+>", "", raw_value)
            value = unescape(value_no_tags).strip()
            if label:
                snapshot_map[label] = value
        return snapshot_map

    @StaticMethod.trace()
    def _finviz_number(self, snapshot_map: dict[str, str], label: str) -> float | None:
        raw_value = snapshot_map.get(label)
        return self._parse_finviz_number(raw_value)

    @StaticMethod.trace()
    def _finviz_percent(self, snapshot_map: dict[str, str], label: str) -> float | None:
        raw_value = snapshot_map.get(label)
        if raw_value in (None, "", "-", "N/A"):
            return None
        cleaned = raw_value.replace(",", "").replace("%", "").strip()
        number = self._to_float(cleaned)
        if number is None:
            return None
        return number / 100.0

    @StaticMethod.trace()
    def _parse_finviz_number(self, raw_value: str | None) -> float | None:
        if raw_value in (None, "", "-", "N/A"):
            return None
        cleaned = raw_value.replace(",", "").replace("%", "").strip()
        return self._to_float(cleaned)
