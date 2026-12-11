import os

# Must be set before backend.main is imported (it checks at module level)
os.environ.setdefault("ADMIN_PASSWORD", "testpw")

import pytest

_STORES = ("users", "admin_tokens", "user_tokens", "sessions",
           "publish_store", "published_forms", "response_store", "_pwd_failures")


@pytest.fixture(autouse=True)
def _isolate_storage(monkeypatch, tmp_path):
    """Point every on-disk path at tmp_path and give each test empty in-memory stores,
    so the suite never touches the real data/, uploads/ or templates/."""
    from backend import main

    data, uploads, templates = tmp_path / "data", tmp_path / "uploads", tmp_path / "templates"
    for d in (data, uploads, templates):
        d.mkdir()
    monkeypatch.setattr(main, "DATA_DIR", data)
    monkeypatch.setattr(main, "PERSIST_FILES", {k: data / v.name for k, v in main.PERSIST_FILES.items()})
    monkeypatch.setattr(main, "UPLOAD_DIR", uploads)
    monkeypatch.setattr(main, "TEMPLATE_DIR", templates)
    monkeypatch.setattr(main, "AUDIT_LOG", data / "audit.log")
    monkeypatch.setattr(main, "ADMIN_PASSWORD", "testpw")
    monkeypatch.setattr(main, "_active_funds_cache", None)
    if hasattr(main.app.state, "limiter"):
        monkeypatch.setattr(main.app.state.limiter, "enabled", False)

    snapshot = {name: dict(getattr(main, name)) for name in _STORES}
    for name in _STORES:
        getattr(main, name).clear()
    yield
    for name, saved in snapshot.items():
        store = getattr(main, name)
        store.clear()
        store.update(saved)
