"""複製為新期: copies table/fund_col/original Excel, drops responses and publish state."""
import io
import openpyxl
from fastapi.testclient import TestClient
from backend import main
from backend.main import app

c = TestClient(app)


def test_duplicate_session_for_new_period():
    H = {"X-Admin-Token": c.post("/api/admin/login", json={"password": "testpw"}).json()["token"]}
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["項次", "基金名稱", "金額"]); ws.append([1, "中央銀行", None])
    buf = io.BytesIO(); wb.save(buf)
    sid = c.post("/api/upload-xlsx", files={"file": ("f.xlsx", buf.getvalue())},
                 data={"email": "a@b.c", "password": "pw123456"}, headers=H).json()["session_id"]
    token = c.post(f"/api/sessions/{sid}/publish", headers=H).json()["share_token"]
    assert c.post(f"/api/fill/{token}/submit", json={"data": [[{"value": "x"}]]}).status_code == 200

    new = c.post(f"/api/sessions/{sid}/duplicate", headers=H).json()["session_id"]
    s, o = main.sessions[new], main.sessions[sid]
    assert new != sid and s.name.endswith("（新期）")
    assert s.current_data == o.current_data and s.fund_col == o.fund_col == 1
    assert s.email == "a@b.c" and s.password_hash == o.password_hash and not s.published_at
    assert not main.response_store.get(new) and new not in main.published_forms
    assert list(main.UPLOAD_DIR.glob(f"{new}_*"))
    # copy is independent of the source
    s.current_data[1][2]["value"] = "9"
    assert o.current_data[1][2]["value"] != "9"
    # no write access → refused
    assert c.post(f"/api/sessions/{sid}/duplicate").status_code in (401, 403)
