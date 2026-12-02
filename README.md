# Personal Finance Zero-Based Budget, Debt Snowball & Net-Worth Spreadsheet Formulas

An open-source, macro-free Excel & Google Sheets formula reference for **zero-based monthly budgeting**, **debt snowball vs avalanche rollover schedules**, **sinking funds**, and **net-worth tracking**—built for people who want offline ownership without $100+/yr bank-linked subscription apps.

> **Ready-to-Use 6,354-Formula Suite:** Download the complete 8-tab Excel & Google Sheets system (6,354 verified formulas, pre-filled demo + clean blank starter, 25-debt rollover engine, and 15-min quick-start PDF) at **[ClearLedger 2027](https://ledger.heldandtold.com)** ($29 Core or $43 Complete Bundle, one-time).
>
> **Comparing spreadsheets vs YNAB & Monarch Money?** Read the side-by-side breakdown: **[ClearLedger 2027 vs YNAB & Monarch Money](https://ledger.heldandtold.com/vs/ynab-monarch-money-budget-spreadsheet-alternative)**.

---

## 1. Zero-Based Budget & 50/30/20 Rollup Formulas

Assume a `Transactions` tab with columns:
- `A`: Date (`YYYY-MM-DD`)
- `B`: Category (`Housing`, `Groceries`, `Dining`, `Savings`, etc.)
- `C`: Bucket (`Needs`, `Wants`, `Savings/Debt`, `Income`)
- `D`: Amount (positive numbers)

### Monthly Category Actuals (Excel & Google Sheets)
```excel
=SUMIFS(Transactions!$D:$D, Transactions!$B:$B, $A5, Transactions!$A:$A, ">="&DATE($B$1,$B$2,1), Transactions!$A:$A, "<="&EOMONTH(DATE($B$1,$B$2,1),0))
```

### Zero-Based "Unassigned Cash" Check
```excel
=B3 - SUM(C5:C35)
```
*(Where `B3` is Net Monthly Income and `C5:C35` are Planned Allocations across Needs, Wants, Sinking Funds, and Extra Debt Payment. Target = `$0.00`.)*

### Real Savings Rate (%)
```excel
=IFERROR((SUMIFS(C5:C35, B5:B35, "Savings/Debt") + MAX(0, B3 - SUM(D5:D35))) / B3, 0)
```

---

## 2. Debt Snowball vs. Avalanche Monthly Rollover Formulas

For a single debt with Starting Balance (`B2`), Annual APR (`C2`), Monthly Payment (`D2`):

### Monthly Interest Charge
```excel
=ROUND(B2 * (C2 / 12), 2)
```

### Principal Reduction
```excel
=MAX(0, MIN(B2, D2 - E2))
```
*(Where `E2` is the Monthly Interest Charge.)*

### Ending Balance
```excel
=MAX(0, B2 + E2 - MIN(B2 + E2, D2))
```

### Estimated Months to Payoff (Fixed Payment)
```excel
=IFERROR(NPER(C2/12, -D2, B2), "Payment < Interest")
```

### Rollover Extra Payment Logic
When Debt #1 hits `$0`, roll its freed minimum payment (`Min_1`) into Debt #2:
```excel
=IF(Debt1_EndBal=0, Debt2_Min + Debt1_Min + Extra_Budget, Debt2_Min)
```

- **Snowball order:** Sort debts ascending by `Balance` (fastest psychological wins + quickest cash-flow freed).
- **Avalanche order:** Sort debts descending by `APR` (lowest total lifetime interest).

---

## 3. Sinking Funds Target Calculator

For irregular annual/semi-annual expenses (car insurance, property tax, holidays, home maintenance):

| Column | Formula | Purpose |
| :--- | :--- | :--- |
| Monthly Contribution | `=IFERROR(MAX(0, (Target - Current_Bal) / Months_Left), 0)` | Exact monthly set-aside |
| Progress % | `=IFERROR(MIN(1, Current_Bal / Target), 0)` | Visual progress bar |
| Status | `=IF(Current_Bal>=Target, "Funded", IF(Months_Left<=1, "Due Soon", "On Track"))` | Quick alert tag |

---

## 4. Net Worth & Liquidity Formulas

```excel
Total Assets      = SUM(Cash_Accounts, Brokerage, Retirement, Real_Estate)
Total Liabilities = SUM(Credit_Cards, Auto_Loans, Student_Loans, Mortgage)
Net Worth         = Total_Assets - Total_Liabilities
Emergency Runway  = IFERROR(Liquid_Cash / Monthly_Core_Needs, 0)  // in months
```

---

## Sample CSV (`sample-budget-template.csv`)

See [`sample-budget-template.csv`](./sample-budget-template.csv) for a clean starter template you can import directly into Excel or Google Sheets.

---

## Links & Resources

- **ClearLedger 2027 (6,354 Verified Formulas Excel + Google Sheets Suite, $29 Core / $43 Complete Bundle):** [https://ledger.heldandtold.com](https://ledger.heldandtold.com)
- **Comparison (ClearLedger vs YNAB & Monarch Money):** [https://ledger.heldandtold.com/vs/ynab-monarch-money-budget-spreadsheet-alternative](https://ledger.heldandtold.com/vs/ynab-monarch-money-budget-spreadsheet-alternative)
- **License:** MIT
