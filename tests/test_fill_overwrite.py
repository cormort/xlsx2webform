"""填表紀錄不能被冒名覆蓋：Email 必須搭配密碼，無密碼的舊紀錄不能被改寫或「補設」密碼。"""
from fastapi.testclient import TestClient
from backend import main
from backend.main import app

c = TestClient(app)


def _form():
    H = {"X-Admin-Token": c.post("/api/admin/login", json={"password": "testpw"}).json()["token"]}
    sid = c.post("/api/upload-xlsx", files={"file": ("f.xlsx", _xlsx())}, data={"email": "o@x.y"}, headers=H).json()["session_id"]
    return sid, c.post(f"/api/sessions/{sid}/publish", headers=H).json()["share_token"]


def _xlsx():
    import io, openpyxl
    wb = openpyxl.Workbook(); wb.active.append(["基金名稱", "金額"]); wb.active.append(["甲基金", None])
    b = io.BytesIO(); wb.save(b); return b.getvalue()


def _submit(tk, v, email="a@x.y", password=""):
    data = [[{"value": "基金名稱"}, {"value": "金額"}], [{"value": "甲基金"}, {"value": v}]]
    return c.post(f"/api/fill/{tk}/submit", json={"data": data, "email": email, "password": password})


def test_email_requires_password():
    _, tk = _form()
    assert _submit(tk, "1").status_code == 400
    assert _submit(tk, "1", email="").status_code == 200  # anonymous submissions still allowed


def test_impostor_cannot_overwrite_or_lock_out():
    sid, tk = _form()
    assert _submit(tk, "100", password="owner-pw").status_code == 200
    assert _submit(tk, "999", password="impostor").status_code == 403
    assert _submit(tk, "200", password="owner-pw").status_code == 200
    assert main.response_store[sid][0]["data"][1][1]["value"] == "200"


def test_legacy_passwordless_record_is_not_overwritable():
    sid, tk = _form()
    main.response_store[sid] = [{"id": "r1", "session_id": sid, "email": "a@x.y", "password_hash": "",
                                 "respondent": "", "data": [[{"value": "x"}]], "submitted_at": "", "modified": False}]
    r = _submit(tk, "999", password="impostor")
    assert r.status_code == 403
    assert main.response_store[sid][0]["password_hash"] == "" and main.response_store[sid][0]["data"] == [[{"value": "x"}]]
