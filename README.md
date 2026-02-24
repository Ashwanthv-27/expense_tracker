# Expense Tracker (Multi-Page Local App)

A local multi-page expense + investment tracker where users can:
- upload bank statements for auto-filled transactions,
- upload investments (or enter them manually),
- review dashboard/reports,
- maintain custom categories.

## Pages
- **Dashboard**: overall transaction and investment KPIs.
- **Transactions**: upload bank statements (CSV/XLSX), auto-categorize, and review flagged rows.
- **Investments**: upload investment CSV or add manual entries.
- **Accounts & Categories**: account type reference + custom category management.
- **Reports**: top expense categories summary.

## Key capabilities
- Auto-detects common statement columns (`date`, `description`, `amount`, `debit`, `credit`).
- Infers debit/credit, instrument (UPI/NEFT/cards/cash), category/subcategory, confidence.
- Flags uncertain rows for manual review.
- Persists data locally in SQLite (`expense_tracker.db`).

## Run
```bash
python app.py
```
Open: `http://localhost:8000`

Optional host/port override:
```bash
EXPENSE_TRACKER_HOST=0.0.0.0 EXPENSE_TRACKER_PORT=8000 python app.py
```

## Tests
```bash
pytest -q
```
