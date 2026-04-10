from __future__ import annotations

from datetime import datetime
from functools import wraps
from typing import Any, Callable, ParamSpec, TypeVar
from zoneinfo import ZoneInfo

P = ParamSpec("P")
R = TypeVar("R")


class StaticMethod:
    @staticmethod
    def current_datetime_format(format: str) -> str:
        now_time = datetime.now(ZoneInfo("America/Lima"))
        return now_time.strftime(format)

    @staticmethod
    def log(message: str) -> None:
        print(f"[{StaticMethod.current_datetime_format('%d-%m-%Y %H:%M:%S %p')}] {message}")

    @staticmethod
    def trace(label: str | None = None) -> Callable[[Callable[P, R]], Callable[P, R]]:
        def decorator(function: Callable[P, R]) -> Callable[P, R]:
            @wraps(function)
            def wrapper(*args: P.args, **kwargs: P.kwargs) -> R:
                name = label or function.__qualname__
                StaticMethod.log(f"ENTER {name}")
                try:
                    result = function(*args, **kwargs)
                except Exception as exc:
                    StaticMethod.log(f"ERROR {name}: {exc}")
                    raise
                StaticMethod.log(f"EXIT {name}")
                return result

            return wrapper

        return decorator