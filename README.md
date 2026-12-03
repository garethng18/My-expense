# My expense

Daily Expense Tracker — a Google Apps Script web app backed by Google Sheets.

## Live app

https://script.google.com/macros/s/AKfycbxMmF_E3Q1eZ2IROSiPAmQUsqPdlDaT6lm13CXroHwy2uizp-qpZiwM5nvK94UE-gyO/exec

## Project files

| File | Role |
|------|------|
| `Code.gs` | Server-side Apps Script (dashboard data, add/update expenses, Fin dashboard) |
| `Index.html` | Daily expense UI |
| `Fin.html` | Monthly budget page. The Daily page has a Monthly budget button, and this page has a Daily expenses button. The deployed address is the same web app with `?page=fin`. |

## Setup (Google Apps Script)

1. Create a Google Sheet with sheets named **Expenses** and **Budget**.
2. Open **Extensions → Apps Script** and paste `Code.gs` and `Index.html`.
3. Deploy as a **Web app** (execute as you; access as appropriate for your use).
4. On the **Budget** sheet, one row per month: Month (`yyyy-MM`) and Target Budget. Actual Expense and Extra Expense are filled from the Expenses tab: Extra is the Extra category, and Actual Expense is everything else. The web app recalculates every month when an expense is saved and when the page loads.

### Expenses columns

Date | Category | Amount | Items | Significant | Record timestamp

### Day templates

The first dashboard load creates a **Templates** sheet. It stores three day setups. Each setup holds expenses you can add or remove. Applying a template appends every saved expense to the Expenses sheet for the date you pick. Redeploy the web app after updating `Code.gs` and `Index.html`.
