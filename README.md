# Financial Calculator

**Author: YohanDev**

Professional Excel financial calculator with loan and investment analysis.

---

## Features

### 📊 Loan Calculator
- Calculate monthly payments
- Full amortization schedule (36 months)
- Total interest calculation
- Visual progress bars for remaining balance

### 📈 Investment Calculator
- Compound interest calculation
- Monthly contribution support
- 20-year growth projection
- ROI calculation

### ⚖️ Quick Compare
- Compare up to 3 loan offers side-by-side
- Automatic "Best Option" indicator
- Total cost comparison

---

## How to Use

### Loan Calculator
1. Enter **Loan Amount** (e.g., $50,000)
2. Enter **Annual Interest Rate** (e.g., 8.5%)
3. Enter **Loan Term** in months (e.g., 36)
4. Results update automatically!

### Investment Calculator
1. Enter **Initial Investment** (e.g., $10,000)
2. Enter **Monthly Contribution** (e.g., $500)
3. Enter **Annual Return Rate** (e.g., 10%)
4. Enter **Investment Period** in years (e.g., 20)
5. See your future wealth grow!

### Quick Compare
1. Enter details for up to 3 different loan offers
2. See which one saves you the most money
3. Green checkmark shows the best option

---

## Formulas Used

| Calculation | Excel Formula |
|-------------|---------------|
| Monthly Payment | `=PMT(rate/12, months, -principal)` |
| Future Value | `=FV(rate/12, months, -contribution, -initial)` |
| Total Interest | `=Total Payment - Principal` |
| ROI | `=Earnings / Contributions` |

---

## Screenshots

**Loan Calculator:**
- Yellow cells = Input (change these)
- Green cells = Results (calculated automatically)
- Blue progress bars = Remaining balance visualization

---

## Color Coding

| Color | Meaning |
|-------|---------|
| 🟡 Yellow | Input cells (edit these) |
| 🟢 Green | Calculated results |
| 🔵 Blue | Headers and titles |

---

## Requirements

- Microsoft Excel 2016 or later
- Google Sheets (compatible)
- LibreOffice Calc (compatible)

---

## Contact

**YohanDev** — Code & Automation
