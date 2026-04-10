from __future__ import annotations

from typing import Any

import yfinance as yf

from .models import StockSnapshot
from .static_methods import StaticMethod


class YahooFinanceProvider:
    def __init__(self) -> None:
        self._fx_cache: dict[tuple[str, str], float] = {}

    @StaticMethod.trace()
    def fetch_many(self, tickers: list[str]) -> list[StockSnapshot]:
        StaticMethod.log(f"Procesando {len(tickers)} tickers: {', '.join(tickers)}")
        return [self.fetch(ticker) for ticker in tickers]

    @StaticMethod.trace()
    def fetch(self, ticker: str) -> StockSnapshot:
        snapshot = StockSnapshot.now(ticker=ticker.upper().strip())
        try:
            StaticMethod.log(f"Consultando datos de mercado para {snapshot.ticker}")
            instrument = yf.Ticker(snapshot.ticker)
            info = self._safe_get_info(instrument)
            fast_info = self._safe_get_fast_info(instrument)
            price = self._first_number(
                fast_info,
                ["lastPrice", "regularMarketPrice", "previousClose"],
            )
            if price is None:
                price = self._history_close(instrument)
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
            trailing_pe = self._first_number(info, ["trailingPE"])
            forward_pe = self._first_number(info, ["forwardPE"])
            dividend_yield = self._extract_dividend_yield(
                info=info,
                price=price,
                currency=currency,
                financial_currency=financial_currency,
            )
            gross_margin = self._normalize_ratio(self._first_number(info, ["grossMargins"]), threshold=1.0)
            operating_margin = self._normalize_ratio(self._first_number(info, ["operatingMargins"]), threshold=1.0)
            profit_margin = self._normalize_ratio(self._first_number(info, ["profitMargins"]), threshold=1.0)
            long_name = self._first_text(info, ["longName", "shortName"])
            sector = self._first_text(info, ["sector"])
            industry = self._first_text(info, ["industry"])
            quote_type = self._first_text(info, ["quoteType"])

            if market_cap is None and price is not None and shares_outstanding is not None:
                market_cap = price * shares_outstanding
            if shares_outstanding is None and market_cap is not None and price not in (None, 0):
                shares_outstanding = market_cap / price
            if enterprise_value is None:
                enterprise_value = self._estimate_enterprise_value(info, market_cap)
            if revenue not in (None, 0) and market_cap is not None:
                price_to_sales = market_cap / revenue
            else:
                price_to_sales = None
            if enterprise_value is not None and ebitda not in (None, 0):
                ev_to_ebitda = enterprise_value / ebitda
            else:
                ev_to_ebitda = None

            snapshot.source = "yahoo_finance"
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
