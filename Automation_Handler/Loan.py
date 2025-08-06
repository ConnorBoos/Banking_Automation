from datetime import datetime 
class Loan:

    #Class Attributes (shared by all intances of the class)

    def __init__(self, loan_amount, rate_spread, sofr_rate, closing_date, pik_interest):
        self.loan_amount = loan_amount
        self.rate_spread = rate_spread
        self.sofr_rate = sofr_rate
        self.closing_date = datetime.strptime(closing_date, "%Y-%m-%d")
        self.pik_interest = pik_interest
        self.cash_interest = 1-float(pik_interest.strip('%')) / 100
