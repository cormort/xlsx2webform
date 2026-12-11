"""Regression tests for all security, correctness, and stability fixes from the code review."""
import io
import os
import sys
import time
import json
import openpyxl
import pytest
from fastapi.testclient import TestClient

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), '..')))

import backend.main as main
from backend.main import app, sessions, SessionData
from backend.xlsx_parser import (
    extract_form_data,
    process_xlsx,
    translate_formula,
    worksheet_to_html,
)

c = TestClient(app)


def _h(t):
    return {"X-Admin-Token": t}


def _admin():
    r = c.post("/api/admin/login", json={"password": "testpw"})
    assert r.status_code == 200, r.text
    return r.json()["token"]


def _make_user(atok, email, password="pw", sup=None, role=""):
    body = {"email": email, "password": password}
    if sup:
        body |= {"supervisor_domain": sup[0], "supervisor_code": sup[1]}
    r = c.post("/api/admin/users", json=body, headers=_h(atok))
    assert r.status_code == 200, r.text
    if role:
        rr = c.put(f"/api/admin/users/{email}/role", json={"role": role}, headers=_h(atok))
        assert rr.status_code == 200, rr.text
    lr = c.post("/api/auth/login", json={"email": email, "password": password})
    assert lr.status_code == 200, lr.text
    return lr.json()["token"]


def _simple_xlsx(rows, merges=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in rows:
        ws.append(r)
    for m in (merges or []):
        ws.merge_cells(m)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return buf.getvalue()


def test_export_xlsx_sparse_coords_no_oom():
    t0 = time.time()
    r = c.post("/api/export-xlsx", json={
        "name": "sparse",
        "data": [[{"row": 1048576, "col": 16384, "value": "boom"}]]
    })
    assert r.status_code == 200
    assert time.time() - t0 < 3.0


def test_export_xlsx_merged_cells_with_skip_does_not_crash():
    data = [
        [{"row": 1, "col": 1, "value": "大標", "colspan": 2, "bold": True}, {"_skip": True, "value": ""}],
        [{"row": 2, "col": 1, "value": "A"}, {"row": 2, "col": 2, "value": "100"}],
    ]
    r = c.post("/api/export-xlsx", json={"name": "merged", "data": data})
    assert r.status_code == 200, r.text
    wb = openpyxl.load_workbook(io.BytesIO(r.content))
    try:
        ws = wb.active
        assert ws["A1"].value == "大標"
        assert ws["B2"].value == "100"
        assert any(str(rng) == "A1:B1" for rng in ws.merged_cells.ranges)
    finally:
        wb.close()


def test_export_xlsx_formula_injection_sanitized():
    data = [[
        {"row": 1, "col": 1, "value": "=HYPERLINK(\"http://evil\",\"click\")"},
        {"row": 1, "col": 2, "value": "+CMD|' /C calc'!A0"},
        {"row": 1, "col": 3, "value": "-123.45"},
        {"row": 1, "col": 4, "value": "\t=1+1"},
    ]]
    r = c.post("/api/export-xlsx", json={"name": "inj", "data": data})
    assert r.status_code == 200
    wb = openpyxl.load_workbook(io.BytesIO(r.content))
    try:
        ws = wb.active
        assert ws["A1"].data_type == "s" and ws["A1"].value.startswith("'")
        assert ws["B1"].data_type == "s" and ws["B1"].value.startswith("'")
        assert ws["C1"].value == "-123.45"  # valid plain negative number preserved
        assert ws["D1"].data_type == "s" and ws["D1"].value.startswith("'")
    finally:
        wb.close()


def test_export_csv_escapes_respondent_and_has_bom():
    atok = _admin()
    sid = "csvinj01"
    hdr = [{"value": "基金名稱"}, {"value": "金額"}]
    sessions[sid] = SessionData(
        id=sid, name="t", created_at="x", updated_at="x",
        original_html="", original_json=[hdr], metadata={}, current_data=[hdr],
    )
    tok = c.post(f"/api/sessions/{sid}/publish", headers=_h(atok)).json()["share_token"]
    r = c.post(f"/api/fill/{tok}/submit", json={
        "respondent": "=HYPERLINK(\"http://evil\")",
        "data": [hdr, [{"value": "甲基金"}, {"value": " =1+1"}]],
    })
    assert r.status_code == 200
    csv_resp = c.get(f"/api/sessions/{sid}/responses/export/csv", headers=_h(atok))
    assert csv_resp.status_code == 200
    assert csv_resp.content.startswith(b"\xef\xbb\xbf")  # UTF-8 BOM
    text = csv_resp.content.decode("utf-8-sig")
    assert "'=HYPERLINK" in text
    assert "' =1+1" in text


def test_translate_formula_strict_validation_and_scientific_notation():
    assert translate_formula("=ABS(B6)", 4) is None
    assert translate_formula("=LOG10(B6)", 4) is None
    assert translate_formula("=CHECKSUM(A5:B6)", 4) is None
    assert translate_formula("=PI()*B6", 4) is None
    assert translate_formula("=SUM(A5,,B5)", 4) is None
    assert translate_formula("=A6*1E6", 4) == "=A2*1E6"
    assert translate_formula("=SUM(D6:B6,F6)", 4) == "=(B2+C2+D2+F2)"


def test_xlsx_parser_rejects_merge_and_dimension_bombs(tmp_path):
    # Merge bomb: A1:XFD100
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws.merge_cells("A1:XFD100")
    p_merge = tmp_path / "merge_bomb.xlsx"
    wb.save(p_merge)
    wb.close()
    with pytest.raises(ValueError):
        process_xlsx(str(p_merge))

    # Dimension bomb: single cell at col 500
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.cell(row=1, column=500, value="far")
    p_dim = tmp_path / "dim_bomb.xlsx"
    wb2.save(p_dim)
    wb2.close()
    with pytest.raises(ValueError):
        process_xlsx(str(p_dim))


def test_bcrypt_72_byte_password_returns_400_not_500():
    atok = _admin()
    long_cjk = "密" * 25  # 75 UTF-8 bytes > 72
    assert c.post("/api/admin/users", json={"email": "u@x.com", "password": long_cjk}, headers=_h(atok)).status_code == 400
    utok = _make_user(atok, "u@x.com", "pw")
    assert c.put("/api/auth/change-password", json={"old_password": "pw", "new_password": long_cjk}, headers=_h(utok)).status_code == 400
    # Login with >72-byte password fails cleanly with 403 (never 500)
    assert c.post("/api/auth/login", json={"email": "u@x.com", "password": long_cjk}).status_code == 403
    # Upload with >72-byte project password returns 400
    xlsx = _simple_xlsx([["基金名稱", "金額"], ["甲", "10"]])
    r = c.post("/api/upload-xlsx", files={"file": ("a.xlsx", xlsx)}, data={"password": long_cjk}, headers=_h(atok))
    assert r.status_code == 400


def test_dgbas_cannot_take_over_project_by_deleting_owner():
    atok = _admin()
    dtok = _make_user(atok, "dg@x.com", "pw", role="dgbas")
    _make_user(atok, "owner@x.com", "pw")
    sessions["own01"] = SessionData(
        id="own01", name="owned", created_at="x", updated_at="x",
        original_html="", original_json=[], metadata={}, current_data=[],
        email="owner@x.com",
    )
    # dgbas cannot delete a user who owns projects
    assert c.delete("/api/admin/users/owner@x.com", headers=_h(dtok)).status_code == 403
    # Even if owner was deleted by admin, dgbas cannot re-register that email to hijack orphaned projects
    assert c.delete("/api/admin/users/owner@x.com", headers=_h(atok)).status_code == 200
    assert c.post("/api/admin/users", json={"email": "owner@x.com", "password": "hack"}, headers=_h(dtok)).status_code == 403


def test_same_supervisor_cannot_bypass_project_password_lockout():
    atok = _admin()
    sup = ("special", "03")
    _make_user(atok, "a@x.com", "pw", sup=sup)
    btok = _make_user(atok, "b@x.com", "pw", sup=sup)
    sessions["lock01"] = SessionData(
        id="lock01", name="p", created_at="x", updated_at="x",
        original_html="", original_json=[], metadata={}, current_data=[],
        email="a@x.com", password_hash=main._hash_password("secret"),
    )
    for _ in range(main.PWD_MAX_FAILURES):
        r = c.get("/api/sessions/lock01", headers={**_h(btok), "X-Project-Password": "wrong"})
        assert r.status_code == 200 and r.json()["can_edit"] is False
    # Next attempt with password header must hit 429 lockout
    r = c.get("/api/sessions/lock01", headers={**_h(btok), "X-Project-Password": "secret"})
    assert r.status_code == 429


def test_change_password_revokes_other_tokens():
    atok = _admin()
    _make_user(atok, "rev@x.com", "oldpw")
    t1 = c.post("/api/auth/login", json={"email": "rev@x.com", "password": "oldpw"}).json()["token"]
    t2 = c.post("/api/auth/login", json={"email": "rev@x.com", "password": "oldpw"}).json()["token"]
    r = c.put("/api/auth/change-password", json={"old_password": "oldpw", "new_password": "newpw"}, headers=_h(t1))
    assert r.status_code == 200
    # t1 (caller) stays valid, t2 (other session) is revoked
    assert c.get("/api/auth/verify", headers=_h(t1)).json()["authenticated"] is True
    assert c.get("/api/auth/verify", headers=_h(t2)).json()["authenticated"] is False


def test_template_id_traversal_and_json_import_validation():
    atok = _admin()
    assert c.get("/api/templates/..%2F..%2Fetc", headers=_h(atok)).status_code == 404
    assert c.delete("/api/templates/bad-id!", headers=_h(atok)).status_code == 404

    sessions["imp01"] = SessionData(
        id="imp01", name="t", created_at="x", updated_at="x",
        original_html="", original_json=[], metadata={}, current_data=[],
    )
    bad_json = json.dumps({"data": [1, 2, 3]}).encode("utf-8")
    r = c.post("/api/sessions/imp01/import/json", files={"file": ("bad.json", bad_json)}, headers=_h(atok))
    assert r.status_code == 400


def test_profile_update_and_active_funds_validation():
    atok = _admin()
    _make_user(atok, "prof@x.com", "pw")
    # Update profile without needing dummy email/password fields
    r = c.put("/api/admin/users/prof@x.com/profile", json={
        "supervisor_domain": "special", "supervisor_code": "03", "agency_name": "國發會"
    }, headers=_h(atok))
    assert r.status_code == 200
    assert r.json()["supervisor"]["code"] == "03"
    # Invalid supervisor code returns 400 instead of silently clearing
    bad = c.put("/api/admin/users/prof@x.com/profile", json={
        "supervisor_domain": "special", "supervisor_code": "9999", "agency_name": "X"
    }, headers=_h(atok))
    assert bad.status_code == 400
    # Malformed active_funds rejected
    assert c.post("/api/active-funds", json=["not-a-dict"], headers=_h(atok)).status_code == 400


def test_ga_stripped_from_editor_and_fill_pages():
    atok = _admin()
    sessions["ga01"] = SessionData(
        id="ga01", name="p", created_at="x", updated_at="x",
        original_html="", original_json=[], metadata={}, current_data=[],
    )
    tok = c.post("/api/sessions/ga01/publish", headers=_h(atok)).json()["share_token"]

    home_html = c.get("/").text
    assert "googletagmanager.com" in home_html
    editor_html = c.get("/editor/ga01").text
    assert "googletagmanager.com" not in editor_html
    fill_html = c.get(f"/fill/{tok}").text
    assert "googletagmanager.com" not in fill_html


def test_template_export_reimport_round_trip():
    atok = _admin()
    # Multi-row header workbook (header on rows 3-4)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "年度執行情形"
    ws.merge_cells("A3:A4"); ws["A3"] = "基金名稱"
    ws.merge_cells("B3:C3"); ws["B3"] = "預算數"
    ws["B4"], ws["C4"] = "以前年度", "本年度"
    ws["A5"], ws["B5"], ws["C5"] = "甲基金", 10, 20
    buf = io.BytesIO(); wb.save(buf); wb.close()

    up = c.post("/api/upload-xlsx", files={"file": ("tpl.xlsx", buf.getvalue())}, headers=_h(atok)).json()
    sid = up["session_id"]
    assert up["metadata"]["header_rows"] == [3, 4]
    tok = c.post(f"/api/sessions/{sid}/publish", headers=_h(atok)).json()["share_token"]

    # Export collapsed table via /api/export-xlsx, modify B2 to 99, then re-import via /fill/{tok}/parse-xlsx
    exported_data = up["json"]
    exported_data[1][1]["value"] = "99"
    exp = c.post("/api/export-xlsx", json={"name": "tpl", "data": exported_data})
    assert exp.status_code == 200

    reimp = c.post(f"/api/fill/{tok}/parse-xlsx", files={"file": ("edited.xlsx", exp.content)})
    assert reimp.status_code == 200
    j = reimp.json()["json"]
    assert [x["value"] for x in j[0]] == ["基金名稱", "預算數／以前年度", "預算數／本年度"]
    assert j[1][0]["value"] == "甲基金" and j[1][1]["value"] == "99"


def test_enforce_template_locks_restores_dropped_rows_and_audit_logs_actor():
    atok = _admin()
    hdr = [{"value": "基金名稱"}, {"value": "金額"}]
    row1 = [{"value": "甲基金"}, {"value": ""}]
    row2 = [{"value": "乙基金"}, {"value": ""}]
    sessions["drop01"] = SessionData(
        id="drop01", name="t", created_at="x", updated_at="x",
        original_html="", original_json=[hdr, row1, row2], metadata={}, current_data=[hdr, row1, row2],
    )
    tok = c.post("/api/sessions/drop01/publish", headers=_h(atok)).json()["share_token"]
    # Submit only header row (attempting to drop locked rows 1 & 2)
    r = c.post(f"/api/fill/{tok}/submit", json={"data": [hdr]})
    assert r.status_code == 200
    stored = main.response_store["drop01"][0]["data"]
    assert len(stored) == 3
    assert stored[1][0]["value"] == "甲基金" and stored[2][0]["value"] == "乙基金"

    # Logout must be audited under the real actor, not guest
    utok = _make_user(atok, "actor@x.com", "pw")
    assert c.post("/api/auth/logout", headers=_h(utok)).status_code == 200
    entries = c.get("/api/admin/audit-log", headers=_h(atok)).json()["entries"]
    logout_rec = next(e for e in entries if e["action"] == "POST /api/auth/logout")
    assert logout_rec["role"] == "user" and logout_rec["email"] == "actor@x.com"


def test_extract_form_data_and_worksheet_to_html_merges():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.merge_cells("A1:B1"); ws["A1"] = "基本資料"
    ws["A2"] = "申請機關："; ws["B2"] = "經濟部"
    ws["A3"] = "聯絡人"; ws["B3"] = None
    form = extract_form_data(ws)
    assert form["total_fields"] == 2
    fields = form["sections"][0]["fields"]
    assert fields[0]["label"] == "申請機關" and fields[0]["value"] == "經濟部"
    assert fields[1]["label"] == "聯絡人" and fields[1]["value"] == ""

    # All-merged second row keeps <tr> so rowspan stays aligned
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2["A1"] = "H"; ws2.merge_cells("A1:A2")
    ws2["A3"] = "after"
    html_out = worksheet_to_html(ws2)
    assert html_out.count("<tr>") == 3
    wb.close(); wb2.close()
