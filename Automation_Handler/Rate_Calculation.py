import re
import calendar
from datetime import date, datetime

_PCT_RE = re.compile(r'^\s*(\d+(\.\d+)?)\s*%\s*$')


def parse_and_validate_pct(s: str) -> float | None:
    """
    If s is a string ending in '%', extracts the number and returns it as a float.
    Returns None if the format is invalid or out of 0–100 range.
    """
    m = _PCT_RE.match(s)
    if not m:
        return None
    value = float(m.group(1))
    return value if 0 <= value <= 100 else None


def calc_all_in_rate(rate_spread, sofr_rate):
    """
    Calculation for All in Interest Rate
    Between the rate spread and the SOFR Rate

    rate_spread: The % value for the rate spread (e.g. "1.25%")
    sofr_rate:   The % value for the SOFR rate   (e.g. "4.32887%")
    """
    print('Calculating All In Rate...')
    sp_val = parse_and_validate_pct(rate_spread)
    sf_val = parse_and_validate_pct(sofr_rate)

    # Only fail if parsing itself returned None
    if sp_val is None or sf_val is None:
        return None

    # Now both are numeric; convert to decimals and sum
    return (sp_val / 100) + (sf_val / 100)



def interest_period(d: date | datetime) -> int:
    """
    Return the number of days from given up to (and including) the last day of its month.
    
    Examples:
      • If d is 2025-08-04, and August has 31 days, returns 27.
      • If d is 2025-02-28 (non-leap year), returns 0.
    """
    # Extract year and month
    year, month = d.year, d.month
    # Find the last day of that month
    last_day = calendar.monthrange(year, month)[1]
    # Build a date for the month's last day
    last_date = d.replace(day=last_day)
    # Compute difference
    delta = last_date - d
    return delta.days

def date_diff(d:date | datetime, d2:date |datetime) -> int:
    delta = d - d2
    return delta.days

def calc_tid(all_in_rate, interest_period, loan_balance):
    '''
    Calculation for Total Interest Due


    all_in_rate: The Value generated from @calc_all_in_rate
    interest_period: The number of days in the interest period
    loan_balance: The total loan balance left

    ** To add additional checks for values to ensure proper behavior - v0.1
    '''
    interest_values = all_in_rate/360
    tid_value = (interest_values * float(interest_period)) * float(loan_balance)
    return tid_value

def calc_pik_interest(total_interest, pik):
    """
    Calculation for PIK Interest Due
    
    total_interest: The value generated from @calc_tid
    pik: The PIK interest percentage
    """

    pik_interest_due = (float(pik) / 100)*total_interest

    return pik_interest_due

def calc_cash_interest(total_interest, cash_interest):
    """
    Calculation for Cash Interest Due
    
    total_interest: The value generated from @calc_tid
    cash_interest: The cash interest percentage
    """

    cash_interest_due = float(cash_interest) * total_interest

    return cash_interest_due




