"""Excel-kompatible Hilfsfunktionen (Rundung, LOOKUP, Vergleich, Fehlerwerte).

Ziel: identisches Verhalten wie Microsoft Excel, damit die Migration 1:1 prüfbar ist.
"""
from __future__ import annotations

import math
from decimal import ROUND_HALF_UP, Decimal
from typing import Any, Sequence


class XlError(Exception):
    """Excel-Fehlerwert (#N/A, #VALUE!, #DIV/0!, #NUM!). Wird wie in Excel durchgereicht."""

    def __init__(self, code: str) -> None:
        super().__init__(code)
        self.code = code

    def __repr__(self) -> str:
        return f"XlError({self.code})"

    def __eq__(self, other: object) -> bool:
        return isinstance(other, XlError) and other.code == self.code

    def __hash__(self) -> int:
        return hash(self.code)


NA, VALUE, DIV0, NUM = (XlError(c) for c in ("#N/A", "#VALUE!", "#DIV/0!", "#NUM!"))


def num(x: Any) -> float:
    """Arithmetische Koerzierung wie Excel: Zahl bleibt, leer=0, "12"->12, "X"->#VALUE!."""
    if isinstance(x, XlError):
        raise x
    if x is None:
        return 0.0
    if isinstance(x, bool):
        return float(x)
    if isinstance(x, (int, float)):
        return float(x)
    if isinstance(x, str):
        try:
            return float(x.strip().replace(",", ".")) if x.strip() else 0.0
        except ValueError:
            raise VALUE from None
    raise VALUE


def xl_round(x: Any, digits: int = 0) -> float:
    """Excel ROUND: kaufmännisch (half away from zero) auf Basis der 15-stelligen Dezimaldarstellung."""
    v = num(x)
    if math.isnan(v) or math.isinf(v):
        raise NUM
    q = Decimal(1).scaleb(-digits)
    d = Decimal(repr(v)).quantize(q, rounding=ROUND_HALF_UP) if v >= 0 else -Decimal(repr(-v)).quantize(q, rounding=ROUND_HALF_UP)
    return float(d)


def xl_sqrt(x: Any) -> float:
    v = num(x)
    if v < 0:
        raise NUM
    return math.sqrt(v)


def xl_div(a: Any, b: Any) -> float:
    d = num(b)
    if d == 0:
        raise DIV0
    return num(a) / d


def _rank(v: Any) -> int:
    return 2 if isinstance(v, bool) else (1 if isinstance(v, str) else 0)


def xl_cmp(a: Any, b: Any) -> int:
    """Vergleich wie Excel: Zahl < Text < Wahrheitswert; Text ohne Groß/Kleinschreibung."""
    for v in (a, b):
        if isinstance(v, XlError):
            raise v
    a = 0 if a is None else a
    b = 0 if b is None else b
    ra, rb = _rank(a), _rank(b)
    if ra != rb:
        return -1 if ra < rb else 1
    if ra == 1:
        a, b = a.casefold(), b.casefold()
    return (a > b) - (a < b)


def xl_eq(a: Any, b: Any) -> bool:
    return xl_cmp(a, b) == 0


def lookup(value: Any, vector: Sequence[Any], result: Sequence[Any]) -> Any:
    """Excel LOOKUP (Vektorform, Näherungssuche): größter Wert <= value; Vektor muss aufsteigend sein."""
    if isinstance(value, XlError):
        raise value
    best = None
    for i, v in enumerate(vector):
        if v is None or isinstance(v, str) != isinstance(value, str):
            continue
        if xl_cmp(v, value) <= 0:
            best = i
        else:
            break
    if best is None:
        raise NA
    return result[best]


def text_num(x: Any) -> str:
    """Zahl->Text wie CONCATENATE in deutscher Excel-Ländereinstellung (Dezimalkomma)."""
    if isinstance(x, (int, float)) and not isinstance(x, bool):
        s = f"{x:.15g}"
        return s.replace(".", ",")
    return str(x)

