from app import (
    classify_transaction,
    infer_instrument,
    normalize_rows,
    parse_csv,
    parse_investments_csv,
    to_form_urlencoded,
)


def test_classify_food_transaction():
    category, sub, confidence, review = classify_transaction("Swiggy order", -230)
    assert category == "Food & Dining"
    assert sub == "Food Delivery"
    assert confidence == "High"
    assert review is False


def test_infer_instrument_upi():
    assert infer_instrument("UPI transfer to friend") == "UPI"


def test_normalize_rows_with_credit_debit():
    rows = [{"Txn Date": "2026-01-01", "Narration": "Salary credit", "Debit": "0", "Credit": "1000"}]
    out = normalize_rows(rows)
    assert out[0]["date"] == "2026-01-01"
    assert out[0]["description"] == "Salary credit"
    assert out[0]["amount"] == 1000


def test_parse_csv_success():
    data = b"Date,Description,Amount\n2026-01-01,Uber ride,-199\n"
    rows = parse_csv(data)
    assert len(rows) == 1
    assert rows[0]["description"] == "Uber ride"


def test_parse_investments_csv_success():
    data = b"date,name,type,amount,current_value\n2026-01-01,Nifty ETF,ETF,10000,11000\n"
    rows = parse_investments_csv(data)
    assert rows[0]["name"] == "Nifty ETF"
    assert rows[0]["current_value"] == 11000


def test_form_urlencoded_parser():
    form = to_form_urlencoded(b"name=Index+Fund&notes=Long%20term")
    assert form["name"] == "Index Fund"
    assert form["notes"] == "Long term"
