# Rate_Calculation.py
import re
import calendar
from datetime import date, datetime

# If you're on Python <3.10, replace the "|" unions with Optional[...] from typing.

_PCT_RE = re.compile(r'^\s*(\d+(\.\d+)?)\s*%\s*$')

def parse_and_validate_pct(s):
    """
    If s is a string ending in '%', extract the number and return it as a float.
    Returns None if invalid or out of 0–100.
    """
    if s is None:
        return None
    m = _PCT_RE.match(str(s))
    if not m:
        return None
    value = float(m.group(1))
    return value if 0 <= value <= 100 else None


def calc_all_in_rate(rate_spread, sofr_rate, *, as_formula=False,
                     cell_spread=None, cell_sofr=None):
    """
    All-in rate:
      • value mode:  spread% + sofr%
      • formula mode: =<cell_spread> + <cell_sofr>
    """
    if as_formula:
        if not (cell_spread and cell_sofr):
            raise ValueError("calc_all_in_rate(as_formula=True) needs cell_spread and cell_sofr")
        return f"={cell_spread}+{cell_sofr}"

    sp_val = parse_and_validate_pct(rate_spread)
    sf_val = parse_and_validate_pct(sofr_rate)
    if sp_val is None or sf_val is None:
        return None
    return (sp_val / 100.0) + (sf_val / 100.0)


def interest_period(d):
    """
    Days from given date up to the last day of that month (exclusive of last day).
    """
    year, month = d.year, d.month
    last_day = calendar.monthrange(year, month)[1]
    last_date = d.replace(day=last_day)
    delta = last_date - d
    return delta.days


def date_diff(d, d2):
    """Return (d - d2) in days."""
    return (d - d2).days


def calc_tid(all_in_rate, days, principal, *, as_formula=False,
             cell_air=None, cell_days=None, cell_principal=None):
    """
    Total interest due:
      • value mode:  (AIR / 360) * days * principal
      • formula mode: =(<cell_air>/360) * <cell_days> * <cell_principal>
    """
    if as_formula:
        if not (cell_air and cell_days and cell_principal):
            raise ValueError("calc_tid(as_formula=True) needs cell_air, cell_days, cell_principal")
        return f"=({cell_air}/360)*{cell_days}*{cell_principal}"

    interest_factor = all_in_rate / 360.0
    return interest_factor * float(days) * float(principal)


def calc_pik_interest(total_interest, pik, *, as_formula=False,
                      cell_pik=None, cell_principal=None, cell_days=None):
    """
    PIK interest:
      • value mode (current behavior): (pik%) * total_interest
      • formula mode (per your spec):  =<cell_pik>*<cell_principal>*<cell_days>/360
    """
    if as_formula:
        if not (cell_pik and cell_principal and cell_days):
            raise ValueError("calc_pik_interest(as_formula=True) needs cell_pik, cell_principal, cell_days")
        return f"={cell_pik}*{cell_principal}*{cell_days}/360"

    # pik is expected as decimal fraction (e.g., 0.082 -> 8.2%)
    return float(pik) * float(total_interest)


def calc_cash_interest(total_interest, cash_interest, *, as_formula=False,
                       cell_cash_rate=None, cell_prev_principal=None, cell_days=None):
    """
    Cash interest:
      • value mode (current behavior): cash_interest (decimal) * total_interest
      • formula mode (per your spec):  =<cell_cash_rate>*<cell_prev_principal>*<cell_days>/360
    """
    if as_formula:
        if not (cell_cash_rate and cell_prev_principal and cell_days):
            raise ValueError("calc_cash_interest(as_formula=True) needs cell_cash_rate, cell_prev_principal, cell_days")
        return f"={cell_cash_rate}*{cell_prev_principal}*{cell_days}/360"

    return float(cash_interest) * float(total_interest)