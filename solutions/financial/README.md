# Financial Calculations & Analysis Solutions

*Educational only, provided "as is." Not professional advice. See the [full disclaimer](../../README.md#important-disclaimer).*

> **Loans, investments, depreciation, and financial modeling**

> **Copying formulas:** Text after `//` or `→`, and labels in front of the `=`, are notes. Copy only from the `=` to the end of the formula. "2021+ / 365" means Excel 2021, 2024, and Microsoft 365.

## Quick Solutions

| I want to... | Solution |
|--------------|----------|
| Calculate loan payment | [PMT Function](#loan-payment-pmt) |
| Figure out how much I can borrow | [Loan Amount from Payment](#calculate-loan-amount) |
| Calculate investment growth | [Future Value](#future-value-of-investment) |
| Find present value | [Present Value](#present-value-pv) |
| Calculate ROI/IRR | [Internal Rate of Return](#internal-rate-of-return-irr) |
| Compare investments with NPV | [Net Present Value](#net-present-value-npv) |
| Calculate depreciation | [Depreciation Methods](#depreciation) |
| Build an amortization schedule | [Loan Amortization](#amortization-schedule) |
| Calculate compound interest | [Compound Interest](#compound-interest) |
| Find break-even point | [Break-Even Analysis](#break-even-analysis) |

---

## Loan Payment (PMT)

### The Challenge
Calculate the monthly payment for a loan given principal, interest rate, and term.

### Quick Answer
```excel
=PMT(rate/12, term*12, -principal)
```

### Full Example

**Loan Details:**
| Item | Value |
|------|-------|
| Loan Amount | $250,000 |
| Annual Interest Rate | 6.5% |
| Term | 30 years |

**Formula:** `=PMT(6.5%/12, 30*12, -250000)`

**Result:** `$1,580.17` per month

**Explanation:**
- `6.5%/12` = monthly interest rate (0.5417%)
- `30*12` = total payments (360 months)
- `-250000` = entered as a negative so the payment shows as a positive number. Under Excel's sign rule, money you receive is positive and money you pay is negative, so `=PMT(6.5%/12, 30*12, 250000)` returns `-1,580.17`
- Principal and interest only. Taxes, insurance, and fees are extra

### Total Paid and Total Interest
With B1 = loan amount, B2 = annual rate, B3 = years:
```excel
Monthly Payment: =PMT(B2/12, B3*12, -B1)
Total Paid:      =PMT(B2/12, B3*12, -B1) * B3 * 12
Total Interest:  =(PMT(B2/12, B3*12, -B1) * B3 * 12) - B1
```
For the example, total paid is about $568,861.22 and total interest about $318,861.22.

---

## Calculate Loan Amount

### The Challenge
Figure out how much you can borrow based on what you can afford to pay monthly.

### Quick Answer
```excel
=PV(rate/12, term*12, -payment)
```

### Full Example

**What You Know:**
| Item | Value |
|------|-------|
| Can Afford Monthly | $2,000 |
| Interest Rate | 5.5% |
| Term | 15 years |

**Formula:** `=PV(5.5%/12, 15*12, -2000)`

**Result:** `$244,773.04` (maximum loan amount)

---

## Future Value of Investment

### The Challenge
Calculate how much an investment will be worth after a period of time with regular contributions.

### Quick Answer
```excel
=FV(rate/periods, total_periods, -payment, -initial_investment, type)
```

### Full Example - Retirement Savings

**Investment Plan:**
| Item | Value |
|------|-------|
| Initial Investment | $10,000 |
| Monthly Contribution | $500 |
| Annual Return | 7% |
| Years | 25 |

**Formula:** `=FV(7%/12, 25*12, -500, -10000, 0)`

**Result:** `$462,290.03`

**Breakdown:**
- Initial $10,000 grows to ~$57,254
- Monthly $500 contributions grow to ~$405,036
- Total: ~$462,290

This assumes a steady 7% nominal rate compounded monthly, before taxes, fees, and inflation. Actual returns vary and are not guaranteed.

### Simple Future Value (No Contributions)
```excel
=FV(rate, periods, 0, -principal)
```

**Example:** $10,000 at 5% for 10 years
```excel
=FV(5%, 10, 0, -10000)  → $16,288.95
```

---

## Present Value (PV)

### The Challenge
Calculate how much a future amount is worth today (or how much to invest now).

### Quick Answer
```excel
=PV(rate, periods, 0, -future_value)
```

### Full Example

**Goal:** Have $100,000 in 10 years at 6% annual return

**Formula:** `=PV(6%, 10, 0, -100000)`

**Result:** `$55,839.48` (invest this today)

### Present Value of Annuity
How much is a series of future payments worth today?

**Example:** Receive $1,000/month for 5 years, 5% annual rate
```excel
=PV(5%/12, 5*12, -1000)  → $52,990.71
```

---

## Internal Rate of Return (IRR)

### The Challenge
Find the actual return rate of an investment whose cash flows vary in amount. `IRR` assumes the cash flows are equally spaced in time. For irregular dates, use `XIRR`.

### Quick Answer
```excel
=IRR(cash_flows)
```

### Full Example

**Investment Cash Flows:**
| Year | Cash Flow | Description |
|------|-----------|-------------|
| 0 | -$50,000 | Initial investment |
| 1 | $15,000 | Year 1 return |
| 2 | $18,000 | Year 2 return |
| 3 | $20,000 | Year 3 return |
| 4 | $22,000 | Year 4 return |

**Data in A1:A5:** `-50000, 15000, 18000, 20000, 22000`

**Formula:** `=IRR(A1:A5)`

**Result:** `17.19%` annual return

### XIRR for Specific Dates
When cash flows occur on specific dates:

| Date | Cash Flow |
|------|-----------|
| 1/1/2024 | -$50,000 |
| 6/15/2024 | $10,000 |
| 12/1/2024 | $15,000 |
| 7/1/2025 | $35,000 |

```excel
=XIRR(B1:B4, A1:A4)  → 16.92%
```

`IRR` and `XIRR` can give more than one answer, or none, when cash flows change sign more than once. Check the result against NPV.

---

## Net Present Value (NPV)

### The Challenge
Determine if an investment is worth making by calculating its value in today's dollars.

### Quick Answer
```excel
=NPV(rate, future_cash_flows) + initial_investment
```
The initial investment is a negative number. Keep it outside `NPV`: the function treats its first value as arriving at the **end** of year 1.

### Full Example

**Project Analysis:**
| Year | Cash Flow |
|------|-----------|
| 0 | -$100,000 (investment) |
| 1 | $30,000 |
| 2 | $35,000 |
| 3 | $40,000 |
| 4 | $45,000 |

**Discount Rate:** 8%

**Formula:** `=NPV(8%, B2:B5) + B1`

Where B1 = -100000, B2:B5 = future cash flows

**Result:** `$22,614.27`

**Decision:**
- NPV > 0 → Expected to earn more than the discount rate
- NPV < 0 → Expected to earn less than the discount rate
- NPV = 0 → Expected to earn exactly the discount rate

The answer depends on the discount rate and the cash flow estimates. Test several of each before deciding.

### Compare Two Projects
| | Project A | Project B |
|--|-----------|-----------|
| Initial | -$50,000 | -$80,000 |
| Year 1 | $20,000 | $30,000 |
| Year 2 | $25,000 | $35,000 |
| Year 3 | $30,000 | $40,000 |
| **NPV (10%)** | **$11,382** | **$6,251** |

Project A has the higher NPV, so it ranks first at this discount rate, assuming the risks are similar.

---

## Depreciation

These functions calculate book-style depreciation. They do **not** calculate US tax depreciation (MACRS), which has its own recovery periods, conventions, and tables. See [IRS Publication 946](https://www.irs.gov/publications/p946).

### Straight-Line Depreciation (SLN)
Equal depreciation each year.

```excel
=SLN(cost, salvage, life)
```

**Example:** $50,000 asset, $5,000 salvage, 10-year life
```excel
=SLN(50000, 5000, 10)  → $4,500 per year
```

### Declining Balance (DB)
Accelerated depreciation - more in early years.

```excel
=DB(cost, salvage, life, period)
```

**Example:** Year 1 depreciation. Excel rounds the rate to three decimals (20.6% here)
```excel
=DB(50000, 5000, 10, 1)  → $10,300
```

### Double Declining Balance (DDB)
Uses twice the straight-line rate. `DDB` does not switch to straight-line in later years. Use `VDB` if your policy does.

```excel
=DDB(cost, salvage, life, period)
```

**Example:** Year 1
```excel
=DDB(50000, 5000, 10, 1)  → $10,000
```

### Sum-of-Years Digits (SYD)
```excel
=SYD(cost, salvage, life, period)
```

### Depreciation Schedule Example

| Year | SLN | DB | DDB | SYD |
|------|-----|-----|-----|-----|
| 1 | $4,500 | $10,300 | $10,000 | $8,182 |
| 2 | $4,500 | $8,178 | $8,000 | $7,364 |
| 3 | $4,500 | $6,493 | $6,400 | $6,545 |
| ... | ... | ... | ... | ... |

---

## Amortization Schedule

### Build Complete Schedule

**Setup:**
| A | B |
|---|---|
| Loan Amount | $200,000 |
| Annual Rate | 6% |
| Years | 30 |
| Monthly Payment | =PMT(B2/12,B3*12,-B1) |

**Schedule (headers in row 5, opening balance in row 6, first payment in row 7):**
| A: Payment # | B: Payment | C: Principal | D: Interest | E: Balance |
|-----------|---------|-----------|----------|---------|
| 0 | | | | $200,000.00 |
| 1 | $1,199.10 | $199.10 | $1,000.00 | $199,800.90 |

**Formulas:**
```excel
E6 (opening balance):  =B1
A7 (Payment #):        =ROW()-6
B7 (Payment):          =$B$4
D7 (Interest):         =E6*$B$2/12      (previous balance × monthly rate)
C7 (Principal):        =B7-D7           (payment - interest)
E7 (Balance):          =E6-C7           (previous balance - principal)
```

**Copy A7:E7 down through row 366 (360 payments).** The last balance should be zero. If it is not, a formula did not copy correctly.

Lenders round each payment and interest amount to the cent, so the final payment usually differs slightly. To match a lender's schedule, wrap payment and interest in `ROUND(..., 2)` and adjust the last payment.

### Quick Payoff Calculator
Months to pay off with extra payment:
```excel
=NPER(rate/12, -(payment + extra), balance)
```
Round up to whole months. Confirm that the lender applies extra payments to principal and charges no prepayment penalty.

---

## Compound Interest

### Basic Compound Interest
```excel
=principal * (1 + rate/n)^(n*years)
```

Where n = compounding periods per year

### Example
$10,000 at 5% for 10 years, compounded:

| Frequency | n | Formula | Result |
|-----------|---|---------|--------|
| Annually | 1 | `=10000*(1+5%/1)^(1*10)` | $16,288.95 |
| Quarterly | 4 | `=10000*(1+5%/4)^(4*10)` | $16,436.19 |
| Monthly | 12 | `=10000*(1+5%/12)^(12*10)` | $16,470.09 |
| Daily | 365 | `=10000*(1+5%/365)^(365*10)` | $16,486.65 |

### Continuous Compounding
```excel
=principal * EXP(rate * years)
```

---

## Break-Even Analysis

### The Challenge
Find the sales volume needed to cover all costs.

### Quick Answer
```excel
=Fixed_Costs / (Price - Variable_Cost)
```

### Full Example

| Item | Value |
|------|-------|
| Fixed Costs | $50,000 |
| Price per Unit | $25 |
| Variable Cost per Unit | $10 |

**Formula:** `=50000/(25-10)`

**Result:** `3,333.33`, so 3,334 whole units to break even. Use `=ROUNDUP(50000/(25-10), 0)`

### Break-Even Revenue
```excel
=Fixed_Costs / (1 - Variable_Cost/Price)
=50000 / (1 - 10/25)  → $83,333.33
```

### Break-Even with Target Profit
```excel
=(Fixed_Costs + Target_Profit) / (Price - Variable_Cost)
=(50000 + 20000) / (25 - 10)  → 4,666.67, so 4,667 units
```

---

## Financial Ratios

### Profitability Ratios
```excel
Gross Margin:       =(Revenue - COGS) / Revenue
Net Margin:         =Net_Income / Revenue
ROE:                =Net_Income / Shareholders_Equity
ROA:                =Net_Income / Total_Assets
```
ROE and ROA often use average balances for the year. Definitions vary, so follow the one in the loan agreement or policy you are testing.

### Liquidity Ratios
```excel
Current Ratio:      =Current_Assets / Current_Liabilities
Quick Ratio:        =(Current_Assets - Inventory - Prepaids) / Current_Liabilities
```

### Leverage Ratios
```excel
Debt-to-Equity:     =Total_Debt / Total_Equity
Interest Coverage:  =EBIT / Interest_Expense
```

---

## Interest Rate Conversions

### Nominal to Effective (Annual)
```excel
=EFFECT(nominal_rate, periods_per_year)
```

**Example:** 6% compounded monthly
```excel
=EFFECT(6%, 12)  → 6.17% effective annual rate
```

### Effective to Nominal
```excel
=NOMINAL(effective_rate, periods_per_year)
```

---

## Common Financial Errors & Fixes

| Error | Cause | Fix |
|-------|-------|-----|
| #NUM! in IRR | No sign change in cash flows | Ensure negative initial investment |
| Wrong PMT result | Rate/period mismatch | Use rate/12 for monthly payments |
| Negative result | Sign confusion | Check if principal should be negative |
| #VALUE! | Text in numbers | Ensure all values are numeric |

---

## Pro Tips

1. **Consistent Time Periods:** Match rate and nper (annual rate with annual periods, or monthly rate with monthly periods)

2. **Sign Conventions:**
   - Money you pay out = negative
   - Money you receive = positive

3. **Type Argument:**
   - 0 = payment at end of period (default)
   - 1 = payment at beginning of period

4. **Validation:** Cross-check results against the loan documents or an independent calculation before you act on them

---

## Related Solutions

- [Date & Time Calculations](../dates-times/README.md) - For payment dates
- [Conditional Calculations](../conditional-calculations/README.md) - For financial criteria
- [Data Analysis](../data-analysis/README.md) - For financial modeling

---

[🏠 Back to Home](../../README.md) | [🎯 All Solutions](../README.md)
