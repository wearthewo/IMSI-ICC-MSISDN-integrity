import sys
import os
import io
sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import pytest
import openpyxl
from app import app as flask_app


@pytest.fixture
def client():
    flask_app.config["TESTING"] = True
    with flask_app.test_client() as c:
        yield c


def _make_xlsx_bytes(rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def test_index_loads(client):
    resp = client.get("/")
    assert resp.status_code == 200
    assert b"xlsx-guardrail" in resp.data


def test_rejects_non_xlsx(client):
    data = {"file": (io.BytesIO(b"not an excel file"), "notes.txt")}
    resp = client.post("/analyze", data=data, content_type="multipart/form-data", follow_redirects=True)
    assert resp.status_code == 200
    assert b"Only .xlsx" in resp.data


def test_clean_file_reports_no_discrepancies(client):
    buf = _make_xlsx_bytes([
        ["IMSI", "ICCID"],
        ["310150123456789", "89883030000123456781"],
    ])
    data = {"file": (buf, "clean.xlsx")}
    resp = client.post("/analyze", data=data, content_type="multipart/form-data")
    assert resp.status_code == 200
    assert b"No discrepancies found." in resp.data


def test_corrupted_file_offers_download(client):
    buf = _make_xlsx_bytes([
        ["IMSI", "ICCID"],
        ["310150123456789", 8988303000012345679],
    ])
    data = {"file": (buf, "broken.xlsx")}
    resp = client.post("/analyze", data=data, content_type="multipart/form-data")
    assert resp.status_code == 200
    assert b"Download corrected .xlsx" in resp.data
