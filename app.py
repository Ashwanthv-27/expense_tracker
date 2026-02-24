from __future__ import annotations

import csv
import html
import io
import os
import re
import sqlite3
import zipfile
from dataclasses import dataclass
from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer
from pathlib import Path
from typing import Any
import xml.etree.ElementTree as ET

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "expense_tracker.db"

CATEGORY_RULES: dict[str, list[str]] = {
    "Food & Dining": ["swiggy", "zomato", "restaurant", "cafe", "starbucks", "food"],
    "Groceries": ["grocery", "supermarket", "dmart", "bigbasket", "instamart"],
    "Transport": ["uber", "ola", "metro", "fuel", "petrol", "diesel", "parking"],
    "Utilities": ["electricity", "water", "gas", "broadband", "internet", "mobile bill", "recharge"],
    "Housing": ["rent", "maintenance", "society", "mortgage"],
    "Healthcare": ["pharmacy", "hospital", "clinic", "medicine", "health"],
    "Shopping": ["amazon", "flipkart", "myntra", "mall", "store"],
    "Entertainment": ["netflix", "spotify", "movie", "bookmyshow", "prime video"],
    "Education": ["course", "udemy", "coursera", "school", "college", "tuition"],
    "Income": ["salary", "interest", "refund", "dividend", "cashback", "credit"],
    "Transfers": ["upi", "neft", "imps", "rtgs", "transfer"],
    "Fees & Charges": ["charge", "fee", "penalty", "gst"],
}

SUBCATEGORY_MAP: dict[str, dict[str, str]] = {
    "Food & Dining": {"swiggy": "Food Delivery", "zomato": "Food Delivery", "restaurant": "Restaurant", "cafe": "Cafe"},
    "Transport": {"uber": "Ride Hailing", "ola": "Ride Hailing", "fuel": "Fuel", "metro": "Public Transport"},
    "Utilities": {"electricity": "Electricity", "water": "Water", "gas": "Cooking Gas", "broadband": "Internet", "mobile bill": "Mobile"},
    "Income": {"salary": "Salary", "interest": "Interest", "refund": "Refund", "dividend": "Dividend"},
}

ACCOUNT_TYPES = ["Savings Account", "Current Account", "Credit Card", "Debit Card", "Loan Account", "Wallet", "Cash"]
INVESTMENT_TYPES = ["Stocks", "Mutual Funds", "ETF", "Bonds", "Fixed Deposit", "PPF", "NPS", "Crypto", "Gold", "Other"]


@dataclass
class ParsedTransaction:
    date: str
    description: str
    amount: float
    txn_type: str
    instrument: str
    account: str
    category: str
    subcategory: str
    confidence: str
    needs_review: bool


def db_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db() -> None:
    with db_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS transactions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                txn_date TEXT NOT NULL,
                description TEXT NOT NULL,
                amount REAL NOT NULL,
                txn_type TEXT NOT NULL,
                instrument TEXT NOT NULL,
                account TEXT NOT NULL,
                category TEXT NOT NULL,
                subcategory TEXT NOT NULL,
                confidence TEXT NOT NULL,
                needs_review INTEGER NOT NULL DEFAULT 0,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS investments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                invest_date TEXT NOT NULL,
                name TEXT NOT NULL,
                investment_type TEXT NOT NULL,
                amount REAL NOT NULL,
                current_value REAL NOT NULL,
                notes TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS custom_categories (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                kind TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )


def _key(name: str) -> str:
    return re.sub(r"\s+", "_", name.strip().lower())


def normalize_rows(rows: list[dict[str, str]]) -> list[dict[str, Any]]:
    out: list[dict[str, Any]] = []
    for raw in rows:
        row = {_key(k): (v or "").strip() for k, v in raw.items()}
        row["description"] = row.get("description") or row.get("narration") or row.get("remarks") or row.get("particulars") or row.get("details", "")
        row["date"] = row.get("date") or row.get("txn_date") or row.get("transaction_date") or row.get("value_date", "")

        if row.get("amount"):
            amount = float(row["amount"])
        else:
            debit = float(row.get("debit") or 0)
            credit = float(row.get("credit") or 0)
            amount = credit - debit

        if not row["description"] or not row["date"]:
            raise ValueError("Each row requires date and description columns.")

        out.append({"date": row["date"], "description": row["description"], "amount": amount})
    return out


def classify_transaction(description: str, amount: float) -> tuple[str, str, str, bool]:
    text = description.lower()
    best_category, best_subcategory, confidence, needs_review = "Uncategorized", "Needs Manual Review", "Low", True
    for category, keywords in CATEGORY_RULES.items():
        if any(k in text for k in keywords):
            best_category, confidence, needs_review = category, "High", False
            break
    if best_category in SUBCATEGORY_MAP:
        best_subcategory = next((sub for k, sub in SUBCATEGORY_MAP[best_category].items() if k in text), "General")
    elif best_category != "Uncategorized":
        best_subcategory = "General"
    if amount > 0 and "refund" in text:
        best_category, best_subcategory, confidence, needs_review = "Income", "Refund", "Medium", False
    return best_category, best_subcategory, confidence, needs_review


def infer_instrument(description: str) -> str:
    text = description.lower()
    if "credit card" in text or "cc " in text:
        return "Credit Card"
    if "debit card" in text or "pos" in text:
        return "Debit Card"
    if "upi" in text:
        return "UPI"
    if "neft" in text:
        return "NEFT"
    if "imps" in text:
        return "IMPS"
    if "cash" in text:
        return "Cash"
    return "Bank Transfer"


def parse_csv(data: bytes) -> list[dict[str, Any]]:
    text = data.decode("utf-8-sig")
    rows = list(csv.DictReader(io.StringIO(text)))
    if not rows:
        raise ValueError("No rows found in CSV.")
    return normalize_rows(rows)


def _xlsx_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    try:
        xml = zf.read("xl/sharedStrings.xml")
    except KeyError:
        return []
    root = ET.fromstring(xml)
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    return ["".join(t.text or "" for t in si.findall(".//x:t", ns)) for si in root.findall("x:si", ns)]


def parse_xlsx(data: bytes) -> list[dict[str, Any]]:
    with zipfile.ZipFile(io.BytesIO(data)) as zf:
        shared = _xlsx_shared_strings(zf)
        sheet = ET.fromstring(zf.read("xl/worksheets/sheet1.xml"))
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    rows: list[list[str]] = []
    for row in sheet.findall(".//x:row", ns):
        vals: list[str] = []
        for cell in row.findall("x:c", ns):
            ctype = cell.attrib.get("t")
            v = cell.find("x:v", ns)
            val = v.text if v is not None and v.text is not None else ""
            if ctype == "s" and val.isdigit():
                val = shared[int(val)]
            vals.append(val)
        rows.append(vals)
    if len(rows) < 2:
        raise ValueError("No transaction rows found in XLSX.")
    headers = rows[0]
    dict_rows = [dict(zip(headers, r + [""] * (len(headers) - len(r)))) for r in rows[1:]]
    return normalize_rows(dict_rows)


def parse_statement(data: bytes, filename: str, account: str) -> list[ParsedTransaction]:
    normalized_rows = parse_csv(data) if filename.lower().endswith(".csv") else parse_xlsx(data)
    parsed: list[ParsedTransaction] = []
    for row in normalized_rows:
        amount = float(row["amount"])
        category, subcategory, confidence, needs_review = classify_transaction(row["description"], amount)
        parsed.append(
            ParsedTransaction(
                date=row["date"],
                description=row["description"],
                amount=round(amount, 2),
                txn_type="Credit" if amount > 0 else "Debit",
                instrument=infer_instrument(row["description"]),
                account=account,
                category=category,
                subcategory=subcategory,
                confidence=confidence,
                needs_review=needs_review,
            )
        )
    return parsed


def parse_investments_csv(data: bytes) -> list[dict[str, Any]]:
    text = data.decode("utf-8-sig")
    rows = list(csv.DictReader(io.StringIO(text)))
    out: list[dict[str, Any]] = []
    for row in rows:
        r = {_key(k): (v or "").strip() for k, v in row.items()}
        date = r.get("date") or r.get("invest_date") or datetime.now().strftime("%Y-%m-%d")
        name = r.get("name") or r.get("instrument") or r.get("fund")
        inv_type = r.get("type") or r.get("investment_type") or "Other"
        if not name:
            continue
        amount = float(r.get("amount") or r.get("invested_amount") or 0)
        current_value = float(r.get("current_value") or r.get("market_value") or amount)
        notes = r.get("notes") or ""
        out.append({"date": date, "name": name, "investment_type": inv_type, "amount": amount, "current_value": current_value, "notes": notes})
    if not out:
        raise ValueError("No valid investment rows found in CSV.")
    return out


def now_str() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def save_transactions(rows: list[ParsedTransaction]) -> None:
    with db_conn() as conn:
        conn.executemany(
            """
            INSERT INTO transactions (txn_date, description, amount, txn_type, instrument, account, category, subcategory, confidence, needs_review, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            [
                (
                    r.date,
                    r.description,
                    r.amount,
                    r.txn_type,
                    r.instrument,
                    r.account,
                    r.category,
                    r.subcategory,
                    r.confidence,
                    1 if r.needs_review else 0,
                    now_str(),
                )
                for r in rows
            ],
        )


def save_investments(rows: list[dict[str, Any]]) -> None:
    with db_conn() as conn:
        conn.executemany(
            """
            INSERT INTO investments (invest_date, name, investment_type, amount, current_value, notes, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            [(r["date"], r["name"], r["investment_type"], r["amount"], r["current_value"], r["notes"], now_str()) for r in rows],
        )


def page_shell(title: str, body: str) -> str:
    nav = """
    <nav class='tabs'>
      <a href='/'>Dashboard</a>
      <a href='/transactions'>Transactions</a>
      <a href='/investments'>Investments</a>
      <a href='/accounts'>Accounts & Categories</a>
      <a href='/reports'>Reports</a>
    </nav>
    """
    return f"<!doctype html><html><head><meta charset='utf-8'><title>{html.escape(title)}</title><link rel='stylesheet' href='/style.css'></head><body><main class='container'><h1>{html.escape(title)}</h1>{nav}{body}</main></body></html>"


def dashboard_page() -> str:
    with db_conn() as conn:
        totals = conn.execute(
            """
            SELECT
                COUNT(*) AS txn_count,
                COALESCE(SUM(CASE WHEN amount < 0 THEN ABS(amount) END), 0) AS total_debit,
                COALESCE(SUM(CASE WHEN amount > 0 THEN amount END), 0) AS total_credit,
                COALESCE(SUM(needs_review), 0) AS needs_review
            FROM transactions
            """
        ).fetchone()
        invest = conn.execute(
            "SELECT COUNT(*) AS c, COALESCE(SUM(amount), 0) AS invested, COALESCE(SUM(current_value), 0) AS current FROM investments"
        ).fetchone()

    body = f"""
    <section class='summary'>
      <h2>Overview</h2>
      <div class='grid'>
        <div><strong>Transactions:</strong> {totals['txn_count']}</div>
        <div><strong>Total Debits:</strong> {round(totals['total_debit'],2)}</div>
        <div><strong>Total Credits:</strong> {round(totals['total_credit'],2)}</div>
        <div><strong>Needs Review:</strong> {totals['needs_review']}</div>
        <div><strong>Investment Entries:</strong> {invest['c']}</div>
        <div><strong>Total Invested:</strong> {round(invest['invested'],2)}</div>
        <div><strong>Current Value:</strong> {round(invest['current'],2)}</div>
        <div><strong>P/L:</strong> {round(invest['current']-invest['invested'],2)}</div>
      </div>
    </section>
    <p>Use tabs above to upload bank statements, track investments, manage categories, and inspect reports.</p>
    """
    return page_shell("Expense Tracker Dashboard", body)


def transactions_page(message: str = "") -> str:
    with db_conn() as conn:
        rows = conn.execute(
            "SELECT txn_date, description, amount, txn_type, instrument, account, category, subcategory, confidence, needs_review FROM transactions ORDER BY id DESC LIMIT 200"
        ).fetchall()
    message_html = f"<p class='ok'>{html.escape(message)}</p>" if message else ""
    table_rows = "".join(
        f"<tr class='{'review' if r['needs_review'] else ''}'><td>{html.escape(r['txn_date'])}</td><td>{html.escape(r['description'])}</td><td>{r['amount']}</td><td>{r['txn_type']}</td><td>{r['instrument']}</td><td>{r['account']}</td><td>{r['category']}</td><td>{r['subcategory']}</td><td>{r['confidence']}</td><td>{'Yes' if r['needs_review'] else 'No'}</td></tr>"
        for r in rows
    )
    body = f"""
    {message_html}
    <section class='card'>
      <h2>Upload Bank Statement</h2>
      <form method='post' action='/transactions/upload' enctype='multipart/form-data'>
        <label>Associated Account</label>
        <select name='account'>{''.join(f"<option value='{a}'>{a}</option>" for a in ACCOUNT_TYPES)}</select>
        <label>Statement (CSV/XLSX)</label>
        <input type='file' name='statement' accept='.csv,.xlsx' required>
        <button type='submit'>Upload & Auto-Fill</button>
      </form>
    </section>
    <h2>Recent Transactions</h2>
    <table><thead><tr><th>Date</th><th>Description</th><th>Amount</th><th>Type</th><th>Instrument</th><th>Account</th><th>Category</th><th>Subcategory</th><th>Confidence</th><th>Manual Review</th></tr></thead><tbody>{table_rows}</tbody></table>
    """
    return page_shell("Transactions", body)


def investments_page(message: str = "") -> str:
    with db_conn() as conn:
        rows = conn.execute(
            "SELECT invest_date, name, investment_type, amount, current_value, notes FROM investments ORDER BY id DESC LIMIT 200"
        ).fetchall()
    message_html = f"<p class='ok'>{html.escape(message)}</p>" if message else ""
    table_rows = "".join(
        f"<tr><td>{html.escape(r['invest_date'])}</td><td>{html.escape(r['name'])}</td><td>{r['investment_type']}</td><td>{r['amount']}</td><td>{r['current_value']}</td><td>{round(r['current_value']-r['amount'],2)}</td><td>{html.escape(r['notes'])}</td></tr>"
        for r in rows
    )
    body = f"""
    {message_html}
    <section class='card'>
      <h2>Upload Investments (CSV)</h2>
      <form method='post' action='/investments/upload' enctype='multipart/form-data'>
        <label>File (columns: date,name,type,amount,current_value,notes)</label>
        <input type='file' name='investment_file' accept='.csv' required>
        <button type='submit'>Upload Investments</button>
      </form>
    </section>

    <section class='card'>
      <h2>Manual Investment Entry</h2>
      <form method='post' action='/investments/manual'>
        <label>Date</label><input type='date' name='date' required>
        <label>Name</label><input type='text' name='name' required>
        <label>Type</label><select name='investment_type'>{''.join(f"<option value='{t}'>{t}</option>" for t in INVESTMENT_TYPES)}</select>
        <label>Invested Amount</label><input type='number' step='0.01' name='amount' required>
        <label>Current Value</label><input type='number' step='0.01' name='current_value' required>
        <label>Notes</label><input type='text' name='notes'>
        <button type='submit'>Add Investment</button>
      </form>
    </section>

    <h2>Recent Investments</h2>
    <table><thead><tr><th>Date</th><th>Name</th><th>Type</th><th>Invested</th><th>Current</th><th>P/L</th><th>Notes</th></tr></thead><tbody>{table_rows}</tbody></table>
    """
    return page_shell("Investments", body)


def accounts_page(message: str = "") -> str:
    with db_conn() as conn:
        cats = conn.execute("SELECT name, kind, created_at FROM custom_categories ORDER BY id DESC").fetchall()
    message_html = f"<p class='ok'>{html.escape(message)}</p>" if message else ""
    category_rows = "".join(f"<tr><td>{html.escape(c['name'])}</td><td>{html.escape(c['kind'])}</td><td>{c['created_at']}</td></tr>" for c in cats)
    body = f"""
    {message_html}
    <section class='card'>
      <h2>Supported Account Types</h2>
      <p>{', '.join(ACCOUNT_TYPES)}</p>
    </section>

    <section class='card'>
      <h2>Add Custom Category</h2>
      <form method='post' action='/accounts/categories'>
        <label>Category Name</label><input type='text' name='name' required>
        <label>Kind</label>
        <select name='kind'><option value='Expense'>Expense</option><option value='Income'>Income</option><option value='Investment'>Investment</option></select>
        <button type='submit'>Add Category</button>
      </form>
    </section>

    <h2>Custom Categories</h2>
    <table><thead><tr><th>Name</th><th>Kind</th><th>Created</th></tr></thead><tbody>{category_rows}</tbody></table>
    """
    return page_shell("Accounts & Categories", body)


def reports_page() -> str:
    with db_conn() as conn:
        expense_by_cat = conn.execute(
            """
            SELECT category, ROUND(SUM(ABS(amount)),2) AS total
            FROM transactions
            WHERE amount < 0
            GROUP BY category
            ORDER BY total DESC
            LIMIT 12
            """
        ).fetchall()
    items = "".join(f"<li><strong>{html.escape(r['category'])}</strong>: {r['total']}</li>" for r in expense_by_cat)
    body = f"""
    <section class='card'>
      <h2>Top Expense Categories</h2>
      <ul>{items}</ul>
      <p>Tip: review uncategorized transactions in the Transactions tab and adjust categories manually later.</p>
    </section>
    """
    return page_shell("Reports", body)


def parse_multipart(headers: dict[str, str], body: bytes) -> dict[str, dict[str, Any]]:
    ctype = headers.get("Content-Type", "")
    match = re.search(r"boundary=(.+)", ctype)
    if not match:
        return {}
    boundary = match.group(1).encode()
    parts = body.split(b"--" + boundary)
    output: dict[str, dict[str, Any]] = {}
    for part in parts:
        if b"Content-Disposition" not in part:
            continue
        try:
            head, content = part.split(b"\r\n\r\n", 1)
        except ValueError:
            continue
        content = content.rstrip(b"\r\n-")
        name_match = re.search(br'name="([^"]+)"', head)
        if not name_match:
            continue
        name = name_match.group(1).decode()
        file_match = re.search(br'filename="([^"]*)"', head)
        if file_match:
            output[name] = {"filename": file_match.group(1).decode(), "data": content}
        else:
            output[name] = {"value": content.decode(errors="ignore")}
    return output


def to_form_urlencoded(body: bytes) -> dict[str, str]:
    out: dict[str, str] = {}
    for pair in body.decode(errors="ignore").split("&"):
        if "=" not in pair:
            continue
        k, v = pair.split("=", 1)
        out[k.replace("+", " ")] = v.replace("+", " ")
    return {k: re.sub(r"%([0-9A-Fa-f]{2})", lambda m: chr(int(m.group(1), 16)), v) for k, v in out.items()}


class Handler(BaseHTTPRequestHandler):
    def send_html(self, content: str, code: int = 200) -> None:
        self.send_response(code)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.end_headers()
        self.wfile.write(content.encode())

    def redirect(self, location: str) -> None:
        self.send_response(303)
        self.send_header("Location", location)
        self.end_headers()

    def do_GET(self) -> None:  # noqa: N802
        path = self.path.split("?", 1)[0]
        if path == "/style.css":
            with open(BASE_DIR / "static/style.css", "rb") as f:
                content = f.read()
            self.send_response(200)
            self.send_header("Content-Type", "text/css")
            self.end_headers()
            self.wfile.write(content)
            return
        if path == "/":
            self.send_html(dashboard_page())
            return
        if path == "/transactions":
            self.send_html(transactions_page("Upload successful" if "success=1" in self.path else ""))
            return
        if path == "/investments":
            self.send_html(investments_page("Saved successfully" if "success=1" in self.path else ""))
            return
        if path == "/accounts":
            self.send_html(accounts_page("Category added" if "success=1" in self.path else ""))
            return
        if path == "/reports":
            self.send_html(reports_page())
            return
        self.send_html("Not Found", 404)

    def do_POST(self) -> None:  # noqa: N802
        path = self.path.split("?", 1)[0]
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length)

        if path == "/transactions/upload":
            parts = parse_multipart(dict(self.headers), body)
            statement = parts.get("statement", {})
            account = parts.get("account", {}).get("value", "Savings Account")
            if not statement.get("data"):
                self.send_html(transactions_page("Upload failed: file missing."), 400)
                return
            try:
                parsed = parse_statement(statement["data"], statement.get("filename", "statement.csv"), account)
                save_transactions(parsed)
                self.redirect("/transactions?success=1")
            except Exception as exc:  # noqa: BLE001
                self.send_html(transactions_page(f"Upload failed: {exc}"), 400)
            return

        if path == "/investments/upload":
            parts = parse_multipart(dict(self.headers), body)
            statement = parts.get("investment_file", {})
            if not statement.get("data"):
                self.send_html(investments_page("Upload failed: file missing."), 400)
                return
            try:
                rows = parse_investments_csv(statement["data"])
                save_investments(rows)
                self.redirect("/investments?success=1")
            except Exception as exc:  # noqa: BLE001
                self.send_html(investments_page(f"Upload failed: {exc}"), 400)
            return

        if path == "/investments/manual":
            form = to_form_urlencoded(body)
            try:
                row = {
                    "date": form.get("date", datetime.now().strftime("%Y-%m-%d")),
                    "name": form["name"],
                    "investment_type": form.get("investment_type", "Other"),
                    "amount": float(form.get("amount", "0")),
                    "current_value": float(form.get("current_value", "0")),
                    "notes": form.get("notes", ""),
                }
                save_investments([row])
                self.redirect("/investments?success=1")
            except Exception as exc:  # noqa: BLE001
                self.send_html(investments_page(f"Manual entry failed: {exc}"), 400)
            return

        if path == "/accounts/categories":
            form = to_form_urlencoded(body)
            name = form.get("name", "").strip()
            kind = form.get("kind", "Expense")
            if not name:
                self.send_html(accounts_page("Category name is required."), 400)
                return
            try:
                with db_conn() as conn:
                    conn.execute(
                        "INSERT INTO custom_categories (name, kind, created_at) VALUES (?, ?, ?)",
                        (name, kind, now_str()),
                    )
                self.redirect("/accounts?success=1")
            except sqlite3.IntegrityError:
                self.send_html(accounts_page("Category already exists."), 400)
            return

        self.send_html("Not Found", 404)


if __name__ == "__main__":
    init_db()
    host = os.environ.get("EXPENSE_TRACKER_HOST", "0.0.0.0")
    port = int(os.environ.get("EXPENSE_TRACKER_PORT", "8000"))
    server = HTTPServer((host, port), Handler)
    print(f"Expense tracker running on http://localhost:{port}")
    server.serve_forever()
