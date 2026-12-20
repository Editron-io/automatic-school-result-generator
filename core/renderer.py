"""Jinja2 rendering of report card templates."""

import datetime
import os

from jinja2 import FileSystemLoader
from jinja2.sandbox import SandboxedEnvironment

from config import BASE_DIR, CARDS_DIR, THEMES_DIR

_env = SandboxedEnvironment(
    loader=FileSystemLoader([CARDS_DIR, THEMES_DIR]),
    autoescape=True, trim_blocks=True, lstrip_blocks=True,
)

def list_templates():
    names = []
    if os.path.isdir(CARDS_DIR):
        for name in sorted(os.listdir(CARDS_DIR)):
            if name.endswith(".html"):
                names.append(name[:-5])
    return names

def read_template(name):
    path = os.path.join(CARDS_DIR, f"{name}.html")
    if not os.path.isfile(path):
        raise FileNotFoundError(f"Template '{name}' not found.")
    with open(path, "r", encoding="utf-8") as handle:
        return handle.read()

def write_template(name, content):
    path = os.path.join(CARDS_DIR, f"{name}.html")
    with open(path, "w", encoding="utf-8") as handle:
        handle.write(content)

def read_theme(name):
    path = os.path.join(THEMES_DIR, f"{name}.css")
    if not os.path.isfile(path):
        return ""
    with open(path, "r", encoding="utf-8") as handle:
        return handle.read()

def write_theme(name, content):
    os.makedirs(THEMES_DIR, exist_ok=True)
    path = os.path.join(THEMES_DIR, f"{name}.css")
    with open(path, "w", encoding="utf-8") as handle:
        handle.write(content)

def build_context(student, settings, academic_year, term, theme_css):
    return {
        "school": {
            "name": settings.get("school_name", ""),
            "campus": settings.get("campus_name", ""),
            "address": settings.get("school_address", ""),
            "phone": settings.get("school_phone", ""),
            "logo": (settings.get("logo") or "").strip(),
        },
        "meta": {
            "academic_year": academic_year, "term": term,
            "generated_on": datetime.date.today().strftime("%d %B %Y"),
        },
        "student": student,
        "options": {
            "show_position": bool(settings.get("show_position", True)),
            "show_section": bool(settings.get("show_section", True)),
        },
        "theme_css": theme_css,
    }

def render_template_string(html, context):
    return _env.from_string(html).render(**context)

def render_card(template_name, context):
    return _env.get_template(f"{template_name}.html").render(**context)

def inject_preview_base(html):
    marker = "<head>"
    base = '<head>\n<base href="/">'
    position = html.lower().find(marker)
    if position == -1:
        return f'<base href="/">\n{html}'
    return html[:position] + base + html[position + len(marker):]

def sample_student():
    subjects = [
        {"name": "English", "obtained": 78, "maximum": 100, "percentage": 78.0,
         "grade": "B", "pass": True, "status": "ok", "raw": 78},
        {"name": "Mathematics", "obtained": 91, "maximum": 100, "percentage": 91.0,
         "grade": "A+", "pass": True, "status": "ok", "raw": 91},
        {"name": "Science", "obtained": 84, "maximum": 100, "percentage": 84.0,
         "grade": "A", "pass": True, "status": "ok", "raw": 84},
        {"name": "Islamiat", "obtained": 62, "maximum": 75, "percentage": 82.67,
         "grade": "A", "pass": True, "status": "ok", "raw": 62},
        {"name": "Social Studies", "obtained": None, "maximum": 75, "percentage": None,
         "grade": "—", "pass": False, "status": "absent", "raw": "A"},
    ]
    total_obtained = round(sum(s["obtained"] for s in subjects if s["obtained"] is not None), 2)
    total_maximum = round(sum(s["maximum"] for s in subjects), 2)
    percentage = round(total_obtained / total_maximum * 100, 2) if total_maximum else 0
    return {
        "name": "Ayesha Khan", "roll_no": "12", "father_name": "Muhammad Khan",
        "class_name": "Play Group", "section": "Tracing",
        "remarks": "A hard-working and well-behaved student. Keep it up.",
        "subjects": subjects, "total_obtained": total_obtained,
        "total_maximum": total_maximum, "percentage": percentage,
        "grade": "A", "position": 3, "result": "PASS", "uses_sheet_totals": False,
    }
