"""Central paths and user-editable settings.

Settings live in data/config/settings.json so the school office can change
school name, grade rules, pass mark, active design, etc. from the Settings page
without editing Python.
"""

import json
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_DIR = os.path.join(BASE_DIR, "data")
UPLOAD_DIR = os.path.join(DATA_DIR, "uploads")
OUTPUT_DIR = os.path.join(DATA_DIR, "output")
CONFIG_DIR = os.path.join(DATA_DIR, "config")
PROFILE_DIR = os.path.join(CONFIG_DIR, "profiles")
SETTINGS_FILE = os.path.join(CONFIG_DIR, "settings.json")
SECRET_FILE = os.path.join(CONFIG_DIR, "secret.key")

CARDS_DIR = os.path.join(BASE_DIR, "templates", "cards")
THEMES_DIR = os.path.join(BASE_DIR, "static", "themes")
STATIC_DIR = os.path.join(BASE_DIR, "static")
LOGO_DIR = os.path.join(STATIC_DIR, "uploads")

for _path in (DATA_DIR, UPLOAD_DIR, OUTPUT_DIR, CONFIG_DIR, PROFILE_DIR, LOGO_DIR):
    os.makedirs(_path, exist_ok=True)

DEFAULT_SETTINGS = {
    "school_name": "WISER GRAMMAR SCHOOL",
    "campus_name": "Muzaffar-Abad Campus, Multan",
    "school_address": "",
    "school_phone": "",
    "logo": "",
    "academic_year": "2026-2027",
    "term": "Annual",
    "max_marks_per_subject": 100,
    "pass_percentage": 33,
    "grade_rules": [
        [90, "A+"], [80, "A"], [70, "B"], [60, "C"],
        [50, "D"], [33, "E"], [0, "F"],
    ],
    "show_position": True,
    "show_section": True,
    "nonnumeric_mode": "absent",
    "active_template": "classic",
    "pdf_engine": "auto",
    "max_upload_mb": 20,
    "keep_output_days": 14,
}

TERMS = ["First Term", "Second Term", "Third Term", "Mid Term", "Annual"]

def load_settings():
    settings = dict(DEFAULT_SETTINGS)
    if os.path.isfile(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as handle:
                settings.update(json.load(handle) or {})
        except (OSError, ValueError):
            pass
    return settings

def save_settings(settings):
    with open(SETTINGS_FILE, "w", encoding="utf-8") as handle:
        json.dump(settings, handle, indent=2, ensure_ascii=False)

def load_secret_key():
    if os.path.isfile(SECRET_FILE):
        try:
            with open(SECRET_FILE, "r", encoding="utf-8") as handle:
                key = handle.read().strip()
            if key:
                return key
        except OSError:
            pass
    key = os.urandom(32).hex()
    with open(SECRET_FILE, "w", encoding="utf-8") as handle:
        handle.write(key)
    return key
