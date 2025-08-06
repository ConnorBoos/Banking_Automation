import re
from datetime import datetime

def _pct_to_decimal(s) -> float:
    """
    Turn either:
      • A string with a % suffix, e.g. "4.25%", into 0.0425  
      • A float/int in 0–1, treated as a fraction (e.g. 0.0425 → 0.0425)  
      • A float/int in 0–100, treated as a percent  (e.g. 4.25  → 0.0425)
      • Empty or None → 0.0
    """
    if s is None:
        return 0.0

    # Already a number?
    if isinstance(s, (int, float)):
        # If it's >1, assume it's percent points (4.25 → 4.25%)
        if s > 1:
            return float(s) / 100
        # Else it's already a fraction (0.0425)
        return float(s)

    # Otherwise force to str and strip whitespace
    st = str(s).strip()
    if not st:
        return 0.0

    # If it ends with %, parse the number before it
    if st.endswith('%'):
        try:
            return float(st.rstrip('%')) / 100
        except ValueError:
            return 0.0

    # Otherwise it might be like "4.25" (percent points) or "0.0425"
    try:
        val = float(st)
    except ValueError:
        return 0.0

    # Heuristic: >1 → percent points, <=1 → fraction
    return val / 100 if val > 1 else val

class Transaction:
    def __init__(
        self,
        transaction_type,
        transaction_date,
        days,
        transaction_amount,
        principal,
        interest,
        pik,
        all_in_interest_rate,
        accrued_interest,
        beginning_principal,
        ending_principal,
        unpaid_accrued_interest,
        sofr,
        cash_rate,
        floor,
        pik_rate,
        spread,
        cash_spread,
        unused_fee_rate,
        reserve,
        escrow,
        reserve_rate
    ):
        self.transaction_type   = transaction_type
        self.transaction_date   = datetime.strptime(transaction_date, "%m/%d/%Y")
        self.days = days
        self.transaction_amount = transaction_amount
        self.principal          = principal
        self.interest           = interest
        self.pik                = pik
        self.all_in_interest_rate = all_in_interest_rate
        self.accrued_interest   = accrued_interest
        self.beginning_principal = beginning_principal
        self.ending_principal = ending_principal
        self.unpaid_accrued_interest = unpaid_accrued_interest
        self.sofr         = _pct_to_decimal(sofr)
        self.cash_rate    = _pct_to_decimal(cash_rate)
        self.floor        = _pct_to_decimal(floor)
        self.pik_rate     = _pct_to_decimal(pik_rate)
        self.spread       = _pct_to_decimal(spread)
        self.cash_spread        = cash_spread
        self.unused_fee_rate    = unused_fee_rate
        self.reserve            = reserve
        self.escrow             = escrow
        self.reserve_rate       = reserve_rate

    def to_row(self) -> list:
        return [
            self.transaction_type,
            self.transaction_date,
            self.days,
            self.transaction_amount,
            self.principal,
            self.interest,
            self.pik,
            self.all_in_interest_rate,
            self.accrued_interest,
            self.beginning_principal,
            self.ending_principal,
            self.unpaid_accrued_interest,
            self.sofr,
            self.cash_rate,
            self.floor,
            self.pik_rate,
            self.spread,
            self.cash_spread,
            self.unused_fee_rate,
            self.reserve,
            self.escrow,
            self.reserve_rate,
        ]


class InitialFunding(Transaction):
    def __init__(
        self,
        transaction_date,
        transaction_amount,
        principal,
        interest,
        pik,
        accrued_interest,
        beginning_principal,
        ending_principal,
        unpaid_accrued_interest,
        sofr,
        cash_rate,
        floor,
        pik_rate,
        spread,
        cash_spread,
        unused_fee_rate,
        reserve,
        escrow,
        reserve_rate
    ):
        tx_type = "Initial Funding"

        super().__init__(
            tx_type,
            transaction_date,
            transaction_amount,
            principal,
            interest,
            pik,
            accrued_interest,
            beginning_principal,
            ending_principal,
            unpaid_accrued_interest,
            sofr,
            cash_rate,
            floor,
            pik_rate,
            spread,
            cash_spread,
            unused_fee_rate,
            reserve,
            escrow,
            reserve_rate
        )

class InterestAccural(Transaction):
    def __init__(
        self,
        transaction_date,
        transaction_amount,
        principal,
        interest,
        pik,
        accrued_interest,
        beginning_principal,
        ending_principal,
        unpaid_accrued_interest,
        sofr,
        cash_rate,
        floor,
        pik_rate,
        spread,
        cash_spread,
        unused_fee_rate,
        reserve,
        escrow,
        reserve_rate
    ):
        tx_type = "Interest accrual"

        super().__init__(
            tx_type,
            transaction_date,
            transaction_amount,
            principal,
            interest,
            pik,
            accrued_interest,
            beginning_principal,
            ending_principal,
            unpaid_accrued_interest,
            sofr,
            cash_rate,
            floor,
            pik_rate,
            spread,
            cash_spread,
            unused_fee_rate,
            reserve,
            escrow,
            reserve_rate
        )

class Draw(Transaction):
    def __init__(
        self,
        transaction_date,
        transaction_amount,
        principal,
        interest,
        pik,
        accrued_interest,
        beginning_principal,
        ending_principal,
        unpaid_accrued_interest,
        sofr,
        cash_rate,
        floor,
        pik_rate,
        spread,
        cash_spread,
        unused_fee_rate,
        reserve,
        escrow,
        reserve_rate
    ):
        tx_type = "Draw"

        super().__init__(
            tx_type,
            transaction_date,
            transaction_amount,
            principal,
            interest,
            pik,
            accrued_interest,
            beginning_principal,
            ending_principal,
            unpaid_accrued_interest,
            sofr,
            cash_rate,
            floor,
            pik_rate,
            spread,
            cash_spread,
            unused_fee_rate,
            reserve,
            escrow,
            reserve_rate
        )