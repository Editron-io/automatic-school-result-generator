"""Remembered column mappings, keyed by a fingerprint of the header set."""

import hashlib
import json
import os

from config import PROFILE_DIR

def fingerprint(sheets):
    """Stable hash of all sheet names + headers."""
    parts = []
    for sheet in sheets:
        parts.append(sheet["name"].strip().lower())
        parts.extend(str(h).strip().lower() for h in sheet["headers"])
    raw = "\n".join(parts).encode("utf-8")
    return hashlib.sha1(raw).hexdigest()[:20]

def _path(key):
    return os.path.join(PROFILE_DIR, f"{key}.json")

def load_profile(key):
    path = _path(key)
    if not os.path.isfile(path):
        return None
    try:
        with open(path, "r", encoding="utf-8") as handle:
            return json.load(handle)
    except (OSError, ValueError):
        return None

def save_profile(key, mappings):
    try:
        with open(_path(key), "w", encoding="utf-8") as handle:
            json.dump(mappings, handle, indent=2, ensure_ascii=False)
    except OSError:
        pass

def list_profiles():
    items = []
    for name in sorted(os.listdir(PROFILE_DIR)):
        if not name.endswith(".json"):
            continue
        try:
            with open(os.path.join(PROFILE_DIR, name), "r", encoding="utf-8") as handle:
                data = json.load(handle)
            items.append({
                "key": name[:-5],
                "sheets": list(data.keys()),
            })
        except (OSError, ValueError):
            continue
    return items

def delete_profile(key):
    path = _path(key)
    if os.path.isfile(path):
        os.remove(path)
