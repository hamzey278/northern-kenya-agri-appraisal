"""Shared number formatting so documents and the consistency checker render figures identically."""


def usd(x, d=1):
    """USD millions, e.g. 'USD 50.0m' or 'USD -5.9m'."""
    return f"USD {x:,.{d}f}m"


def pct(x, d=1):
    if isinstance(x, str):
        return x
    return f"{x*100:.{d}f}%"


def num(x, d=0):
    return f"{x:,.{d}f}"


def ratio(x, d=2):
    if isinstance(x, str):
        return x
    return f"{x:.{d}f}"
