# 💰 Personal Expense Tracker (MS Excel)

![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)
![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)
![openpyxl](https://img.shields.io/badge/openpyxl-Automation-blue?style=for-the-badge)
![License](https://img.shields.io/badge/License-MIT-green?style=for-the-badge)

An interactive **Excel-based expense tracker and budget dashboard** that records daily expenses, compares spending against monthly budgets, and highlights overspending automatically. Pick a month from a dropdown and every number and chart on the dashboard updates.

![Dashboard](screenshots/dashboard.png)

---

## 📌 Problem Statement

As a student, it is easy to lose track of where money goes each month. This project answers three simple questions:

1. **How much did I spend this month, and on what?**
2. **Which categories went over budget?**
3. **Is my spending going up or down month to month?**

---

## ✨ Features

| Feature | What it does |
|---|---|
| 📅 **Month selector** | A dropdown on the Dashboard switches all KPIs and charts to the chosen month |
| 🧾 **Structured expense log** | Excel Table with Date, Month, Item, Category, Payment Mode and Amount |
| ✅ **Data validation** | Dropdowns for Category and Payment Mode; amounts must be greater than 0 |
| 📊 **Budget vs Actual** | Per-category budget, actual spend, difference, % used and status |
| 🚦 **Conditional formatting** | Status turns green / yellow / red; data bars show % of budget used; big single expenses (> ₹800) are highlighted |
| 📈 **Dashboard charts** | Pie (category split), clustered column (budget vs actual), line (monthly trend), bar (payment mode split) |
| 🔢 **Key numbers** | Total spent, remaining budget, top category, biggest expense, average per expense, categories over budget |
| 🐍 **Python automation** | `scripts/build_tracker.py` rebuilds the whole workbook (data, formulas, formatting, charts) with `openpyxl` |

---

## 🗂️ Workbook Structure

| Sheet | Purpose |
|---|---|
| **Dashboard** | Month selector, key numbers, monthly trend, payment-mode summary and 4 charts |
| **Expenses** | Raw expense log (input sheet) |
| **Budget** | Category-wise Budget vs Actual for the selected month |
| **Lists** | Source lists used by the dropdowns |

![Budget vs Actual](screenshots/budget_vs_actual.png)

---

## 🧮 Key Excel Formulas Used

| Purpose | Formula |
|---|---|
| Auto-fill month from date | `=IF(A2="","",TEXT(A2,"mmm-yyyy"))` |
| Actual spent per category for the selected month | `=SUMIFS(Expenses!F:F, Expenses!D:D, A4, Expenses!B:B, Dashboard!C4)` |
| Remaining budget | `=B4-C4` |
| % of budget used | `=IFERROR(C4/B4, 0)` |
| Budget status | `=IF(C4>B4,"Over Budget",IF(C4>=0.8*B4,"Near Limit","Within Budget"))` |
| Number of expenses | `=COUNTIFS(Expenses!D:D, A4, Expenses!B:B, Dashboard!C4)` |
| Top spending category | `=INDEX(Budget!A4:A10, MATCH(MAX(Budget!C4:C10), Budget!C4:C10, 0))` |
| Biggest single expense | `=MAXIFS(Expenses!F:F, Expenses!B:B, C4)` |
| Categories over budget | `=COUNTIF(Budget!F4:F10, "Over Budget")` |

**Excel skills shown:** SUMIF / SUMIFS · COUNTIF / COUNTIFS · IF (nested) · INDEX + MATCH · MAXIFS · IFERROR · TEXT · Excel Tables · Data Validation · Conditional Formatting (rules, data bars) · Charts · Freeze Panes · Cross-sheet references

---

## 🔍 Sample Insights (Nov 2026 data)

- Total spent **₹6,967** against a budget of **₹8,300** → **84%** of budget used.
- **Shopping** was the top category and went **153%** over its budget (new shoes + clothes).
- **Entertainment** was slightly over budget (115%).
- Monthly spending rose from **₹3,537 (Sep)** to **₹6,967 (Nov)**, a clear upward trend to control.
- **UPI** is the most-used payment mode.

---

## 🚀 How to Use

1. Download **`Personal_Expense_Tracker.xlsx`** and open it in Microsoft Excel.
2. Go to **Expenses** and add a row: date, item, pick a category and payment mode, enter the amount.
3. Go to **Budget** and set your monthly budget in the **yellow** cells.
4. Open **Dashboard** and choose a month from the yellow dropdown. Everything updates automatically.

### Rebuild the workbook with Python (optional)

```bash
pip install openpyxl
python scripts/build_tracker.py
```

---

## 📁 Project Structure

```
Personal_Expense_Tracker/
├── Personal_Expense_Tracker.xlsx   # Main Excel workbook
├── data/
│   └── sample_expenses.csv         # Sample expense data (Sep–Nov 2026)
├── scripts/
│   └── build_tracker.py            # Python (openpyxl) script that builds the workbook
├── screenshots/
│   ├── dashboard.png
│   ├── budget_vs_actual.png
│   └── expenses_sheet.png
├── LICENSE
└── README.md
```

---

## 🔮 Future Improvements

- Add a **Pivot Table** sheet for year-wise analysis
- Add **savings goal** tracking
- Connect to a **Google Form** for quick mobile entry
- Build a **Power BI** version of the dashboard

---

## 👤 Author

**M. Balaji Sakthivel**
B.Tech CSE, Amrita Vishwa Vidyapeetham, Coimbatore
[GitHub](https://github.com/MBalajiSakthivel007) · [LinkedIn](https://www.linkedin.com/in/balaji-sakthivel-452795357/)
