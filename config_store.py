"""Persistent user settings for desktop / PyInstaller builds."""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path
from typing import Any


CONFIG_FILENAME = "user_config.json"

# Fixed extraction model — not user-configurable.
PRODUCTION_MODEL = "gpt-6-luna"

DEFAULT_CONFIG: dict[str, Any] = {
    "setup_complete": False,
    "openai_api_key": "",
    "tally_company": "Enterprise-Infotech",
    "tally_url": "http://localhost:9000",
    "my_gstin": "",
    "my_business_names": "",
    "tally_fy_from": "",
    "tally_fy_to": "",
    "confidence_threshold": 70,
}


def app_home() -> Path:
    """Folder next to the .exe (frozen) or this project (dev)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_dir() -> Path:
    """Bundled resources (_MEIPASS) when frozen; project dir otherwise."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return Path(__file__).resolve().parent


def config_path() -> Path:
    override = os.getenv("PURCHASE_BILL_CONFIG", "").strip()
    if override:
        return Path(override)
    return app_home() / CONFIG_FILENAME


def load_user_config() -> dict[str, Any]:
    path = config_path()
    data = dict(DEFAULT_CONFIG)
    if not path.is_file():
        return data
    try:
        loaded = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(loaded, dict):
            data.update(loaded)
    except (OSError, json.JSONDecodeError):
        pass
    # Drop legacy keys that are no longer used.
    data.pop("openai_model", None)
    data.pop("auto_push", None)
    data.pop("push_warnings", None)
    return data


def save_user_config(updates: dict[str, Any]) -> Path:
    path = config_path()
    data = load_user_config()
    data.update(updates)
    data.pop("openai_model", None)
    data.pop("auto_push", None)
    data.pop("push_warnings", None)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2), encoding="utf-8")
    return path
