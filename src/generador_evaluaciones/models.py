from __future__ import annotations

from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from typing import Any

from .static_methods import StaticMethod


@dataclass(slots=True)
class StockSnapshot:
    ticker: str
    fetched_at: datetime
    source: str = "yahoo_finance"
    security_type: str | None = None
    long_name: str | None = None
    currency: str | None = None
    sector: str | None = None
    industry: str | None = None
    price: float | None = None
    market_cap: float | None = None
    shares_outstanding: float | None = None
    net_income: float | None = None
    revenue: float | None = None
    ebitda: float | None = None
    enterprise_value: float | None = None
    price_to_book: float | None = None
    roe: float | None = None
    beta: float | None = None
    altman_z_score: float | None = None
    annual_return_1y: float | None = None
    annual_return_3y: float | None = None
    annual_return_5y: float | None = None
    annual_return_10y: float | None = None
    price_to_sales: float | None = None
    ev_to_ebitda: float | None = None
    trailing_pe: float | None = None
    forward_pe: float | None = None
    dividend_yield: float | None = None
    gross_margin: float | None = None
    operating_margin: float | None = None
    profit_margin: float | None = None
    error: str | None = None

    @classmethod
    @StaticMethod.trace()
    def now(cls, ticker: str) -> "StockSnapshot":
        return cls(ticker=ticker, fetched_at=datetime.now(timezone.utc).replace(tzinfo=None))

    @StaticMethod.trace()
    def as_dict(self) -> dict[str, Any]:
        return asdict(self)
