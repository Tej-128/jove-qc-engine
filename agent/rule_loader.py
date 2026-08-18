# agent/rule_loader.py
# =============================================================================
# Rule Library Loader
# Reads rule_library.json and exposes helpers used by confidence_tracker.py
# and run_master_engine.py.
# =============================================================================

from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Dict, Optional, Set

_LIB_PATH = Path(__file__).parent / "rule_library.json"
_cache: Optional[Dict[str, Any]] = None


def load() -> Dict[str, Any]:
    global _cache
    if _cache is None:
        with open(_LIB_PATH, encoding="utf-8") as f:
            _cache = json.load(f)
    return _cache


def get_core_rule_ids() -> Set[str]:
    """Return the set of rule IDs marked is_core=true — always fire as FAIL."""
    lib = load()
    return {
        rule_id
        for rule_id, rule in lib.get("rules", {}).items()
        if rule.get("is_core", False)
    }


def get_rule(rule_id: str) -> Optional[Dict[str, Any]]:
    lib = load()
    return lib.get("rules", {}).get(rule_id)


def get_proposed_rules() -> list:
    lib = load()
    return lib.get("proposed_rules", [])


def add_proposed_rule(rule: Dict[str, Any]) -> None:
    """Append a Claude-proposed rule to the proposed_rules list and save."""
    global _cache
    lib = load()
    lib.setdefault("proposed_rules", []).append(rule)
    lib["_meta"]["version"] = lib["_meta"].get("version", 1) + 1
    with open(_LIB_PATH, "w", encoding="utf-8") as f:
        json.dump(lib, f, indent=2, ensure_ascii=False)
    _cache = None   # invalidate cache
