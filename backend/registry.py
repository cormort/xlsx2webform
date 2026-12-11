#!/usr/bin/env python3
"""
Fund / supervising-authority registry.

Loads the official numbering tables (fund_registry.json) and resolves a free-text
fund name from form data to its canonical entry — standard name, fund code, and
supervising authority (主管機關) — so responses can be consolidated by
主管機關 → 機關/基金.

Matching order (ported from cormort/excel_merge):
  1. exact match on a normalized alias or canonical name
  2. fuzzy match: same first 4 characters AND identical length
"""

import re
import json
import logging
from pathlib import Path

from backend.storage import atomic_write_text

logger = logging.getLogger(__name__)

REGISTRY_PATH = Path(__file__).parent / "fund_registry.json"

_registry = {"version": "", "domains": {}}
_alias_index = {}    # normalized name/alias -> entry
_prefix_index = {}   # (first4, length) -> entry  (fuzzy fallback)


def _norm(s):
    """Normalize for matching: drop all whitespace, keep characters as-is."""
    return re.sub(r"\s+", "", str(s if s is not None else "")).strip()


def _rebuild_indexes():
    """Rebuild in-memory lookup indexes from the current _registry dict."""
    global _alias_index, _prefix_index
    _alias_index = {}
    _prefix_index = {}
    for dom, dd in _registry.get("domains", {}).items():
        sups = dd.get("supervisors", {})
        for f in dd.get("funds", []):
            entry = {
                "domain": dom,
                "code": f.get("code", ""),
                "name": f.get("name", ""),
                "supervisor": f.get("supervisor", ""),
                "supervisor_name": sups.get(f.get("supervisor", ""), ""),
                "category": f.get("category", ""),
            }
            # exact index: canonical name + all aliases (first writer wins)
            for key in [f.get("name", "")] + list(f.get("aliases", []) or []):
                nk = _norm(key)
                if nk:
                    _alias_index.setdefault(nk, entry)
            # fuzzy index on canonical name (skip ambiguous collisions)
            nm = _norm(f.get("name", ""))
            if len(nm) >= 4:
                pk = (nm[:4], len(nm))
                if pk not in _prefix_index:
                    _prefix_index[pk] = entry
                elif _prefix_index[pk] is not None and _prefix_index[pk]["code"] != entry["code"]:
                    _prefix_index[pk] = None

    logger.info("Loaded fund registry: %d names indexed across %d domain(s)",
                len(_alias_index), len(_registry.get("domains", {})))


def load_registry():
    """(Re)load the registry from disk and rebuild lookup indexes."""
    global _registry, _alias_index, _prefix_index
    _alias_index = {}
    _prefix_index = {}
    if not REGISTRY_PATH.exists():
        logger.warning("fund_registry.json not found at %s", REGISTRY_PATH)
        _registry = {"version": "", "domains": {}}
        return _registry
    try:
        _registry = json.loads(REGISTRY_PATH.read_text(encoding="utf-8"))
    except Exception as e:
        logger.error("Failed to parse fund_registry.json: %s", e)
        _registry = {"version": "", "domains": {}}
        return _registry

    _rebuild_indexes()
    return _registry


def match_fund(name, *, allow_fuzzy: bool = True):
    """Resolve a fund name to its canonical entry, or None if no match.

    Returns a dict: {domain, code, name, supervisor, supervisor_name, category}.
    """
    nk = _norm(name)
    if not nk:
        return None
    hit = _alias_index.get(nk)
    if hit:
        return hit
    if allow_fuzzy and len(nk) >= 4:
        return _prefix_index.get((nk[:4], len(nk)))
    return None


def get_registry():
    """Return a deep copy of the raw registry dict (for the /api/registry endpoint)."""
    return json.loads(json.dumps(_registry))


def list_supervisors():
    """Flat list of all supervising authorities across domains."""
    out = []
    for dom, dd in _registry.get("domains", {}).items():
        label = dd.get("label", dom)
        for code, nm in dd.get("supervisors", {}).items():
            out.append({"domain": dom, "domain_label": label, "code": code, "name": nm})
    return out


def save_registry():
    """Persist the current in-memory registry to disk and rebuild indexes."""
    atomic_write_text(REGISTRY_PATH, json.dumps(_registry, ensure_ascii=False, indent=2), encoding="utf-8")
    _rebuild_indexes()


def upsert_supervisor(domain: str, code: str, name: str):
    code = (code or "").strip()
    name = (name or "").strip()
    if not code or not name:
        raise ValueError("主管機關代碼與名稱不可為空")
    dd = _registry.get("domains", {}).get(domain)
    if dd is None:
        raise KeyError(f"Unknown domain: {domain}")
    sups = dd.setdefault("supervisors", {})
    prev = sups.get(code)
    existed = code in sups
    sups[code] = name
    try:
        save_registry()
    except BaseException:
        if existed:
            sups[code] = prev
        else:
            sups.pop(code, None)
        _rebuild_indexes()
        raise


def supervisor_referenced_by_funds(domain: str, code: str) -> list[str]:
    """Return fund names within domain that still reference supervisor code."""
    dd = _registry.get("domains", {}).get(domain)
    if dd is None:
        return []
    return [f.get("name", "") for f in dd.get("funds", []) if f.get("supervisor") == code]


def delete_supervisor(domain: str, code: str):
    dd = _registry.get("domains", {}).get(domain)
    if dd is None:
        raise KeyError(f"Unknown domain: {domain}")
    sups = dd.get("supervisors", {})
    if code not in sups:
        raise KeyError(f"Supervisor code {code} not found")
    prev = sups.pop(code)
    try:
        save_registry()
    except BaseException:
        sups[code] = prev
        _rebuild_indexes()
        raise


# Load once at import.
load_registry()
