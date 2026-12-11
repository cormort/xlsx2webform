"""Auto-detection of the 基金名稱 column on upload."""
import io
import openpyxl
from fastapi.testclient import TestClient
from backend.main import app, _detect_fund_col

c = TestClient(app)


def _rows(*rows):
    return [[{"value": v} for v in r] for r in rows]


def test_detect_fund_col():
    assert _detect_fund_col(_rows(["項次", "基金名稱", "金額"], ["1", "x", "3"])) == 1
    assert _detect_fund_col(_rows(["序", "數量", "主管機關"], ["1", "2", "x"])) == 2
    # no header keyword → column with most registry hits
    assert _detect_fund_col(_rows(["序", "名稱", "金額"], ["1", "中央銀行", "3"], ["2", "台糖", "4"])) == 1
    assert _detect_fund_col(_rows(["a", "b"], ["1", "2"])) == 0
    assert _detect_fund_col([]) == 0


def test_upload_sets_fund_col():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["項次", "基金名稱", "金額"])
    ws.append([1, "中央銀行", 3])
    buf = io.BytesIO(); wb.save(buf)
    tk = c.post("/api/admin/login", json={"password": "testpw"}).json()["token"]
    H = {"X-Admin-Token": tk}
    sid = c.post("/api/upload-xlsx", files={"file": ("f.xlsx", buf.getvalue())},
                 data={"email": "a@b.c"}, headers=H).json()["session_id"]
    assert c.get(f"/api/sessions/{sid}", headers=H).json()["fund_col"] == 1


def test_injected_head_script_is_closed():
    html = c.get("/").text
    assert '<script>window.LANDING_MODE="projects";window.ADMIN_REQUIRED=true;</script>' in html
