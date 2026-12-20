"""Wiser Result Generator — universal Excel to report cards."""

import io
import json
import os
import traceback

from flask import (
    Flask, flash, redirect, render_template, request, send_file, session, url_for,
)
from werkzeug.utils import secure_filename

from config import (
    LOGO_DIR, SETTINGS_FILE, TERMS, UPLOAD_DIR,
    load_secret_key, load_settings, save_settings,
)
from core import storage
from core.calculations import process_classes
from core.excel_reader import (
    VALID_EXTENSIONS, build_classes, guess_roles, mapping_to_roles,
    prepare_sheets, roles_to_mapping,
)
from core.export_manager import generate_all
from core.profiles import fingerprint, load_profile, save_profile
from core.renderer import (
    build_context, inject_preview_base, list_templates,
    read_template, read_theme, render_template_string, sample_student,
    write_template, write_theme,
)
from core.validation import validate_classes

app = Flask(__name__)
app.secret_key = load_secret_key()

settings = load_settings()
app.config["MAX_CONTENT_LENGTH"] = int(settings.get("max_upload_mb", 20)) * 1024 * 1024

ALLOWED = VALID_EXTENSIONS

FORMAT_LABELS = {
    "pdf": "PDF",
    "word": "Word (.docx)",
    "both": "PDF + Word (.docx)",
}

def refresh_settings():
    global settings
    settings = load_settings()
    app.config["MAX_CONTENT_LENGTH"] = int(settings.get("max_upload_mb", 20)) * 1024 * 1024
    return settings

def sheet_roles_payload(sheets, saved_profile=None):
    saved_profile = saved_profile or {}
    saved_labels = saved_profile.get("_class_labels") or {}
    sheet_roles = []
    class_labels = {}
    for sheet in sheets:
        hints = sheet.get("max_hints") or {}
        roles = guess_roles(sheet["headers"], hints)
        stored = saved_profile.get(sheet["name"])
        if stored:
            roles = mapping_to_roles(roles, stored)
        sheet_roles.append({
            "name": sheet["name"],
            "headers": sheet["headers"],
            "header_row": sheet["header_row"],
            "roles": roles,
            "sample": [[("" if c is None else str(c)) for c in row] for row in sheet["sample"]],
        })
        class_labels[sheet["name"]] = saved_labels.get(sheet["name"]) or sheet["name"]
    return sheet_roles, class_labels

@app.route("/", methods=["GET"])
def index():
    refresh_settings()
    return render_template("index.html", settings=settings, terms=TERMS,
                           templates=list_templates())

@app.route("/upload", methods=["POST"])
def upload():
    refresh_settings()
    uploaded = request.files.get("excel_file")
    if not uploaded or not uploaded.filename:
        flash("Please choose a spreadsheet file.", "error")
        return redirect(url_for("index"))
    extension = os.path.splitext(uploaded.filename)[1].lower()
    if extension not in ALLOWED:
        flash("Unsupported file type. Use .xlsx, .xlsm, .xls or .csv.", "error")
        return redirect(url_for("index"))
    filename = secure_filename(uploaded.filename) or f"upload{extension}"
    saved_path = os.path.join(UPLOAD_DIR, storage.new_job_id() + "_" + filename)
    uploaded.save(saved_path)
    try:
        sheets = prepare_sheets(saved_path)
    except Exception as error:
        flash(f"Could not read the file: {error}", "error")
        return redirect(url_for("index"))
    if not sheets:
        flash("No data tables found. Make sure the sheet has a header row with "
              "column names such as Name, Roll No, and subject names.", "error")
        return redirect(url_for("index"))
    key = fingerprint(sheets)
    saved_profile = load_profile(key) or {}
    sheet_roles, class_labels = sheet_roles_payload(sheets, saved_profile)
    session["upload_path"] = saved_path
    session["profile_key"] = key
    session["sheet_roles"] = [
        {"name": item["name"], "roles": item["roles"]} for item in sheet_roles
    ]
    matched_profile = any(saved_profile.get(sheet["name"]) for sheet in sheets)
    return render_template("mapping.html", sheets=sheet_roles, class_labels=class_labels,
                           settings=settings, terms=TERMS,
                           matched_profile=matched_profile,
                           original_name=uploaded.filename)

@app.route("/generate", methods=["POST"])
def generate():
    refresh_settings()
    upload_path = session.get("upload_path")
    if not upload_path or not os.path.isfile(upload_path):
        flash("Your upload expired. Please upload the file again.", "error")
        return redirect(url_for("index"))
    try:
        raw_mapping = json.loads(request.form.get("mapping", "{}"))
        class_labels = json.loads(request.form.get("class_labels", "{}") or "{}")
    except ValueError:
        flash("The column mapping could not be read.", "error")
        return redirect(url_for("index"))
    if not isinstance(class_labels, dict):
        class_labels = {}
    output_format = request.form.get("output_format", "pdf")
    academic_year = (request.form.get("academic_year") or "").strip()
    term = (request.form.get("term") or "").strip()
    nonnumeric_mode = request.form.get("nonnumeric_mode", "absent")
    if nonnumeric_mode not in ("absent", "skip"):
        nonnumeric_mode = "absent"
    if output_format not in ("pdf", "word", "both"):
        flash("Choose PDF, Word, or both.", "error")
        return redirect(url_for("index"))
    if not academic_year or not term:
        flash("Academic year and term are required.", "error")
        return redirect(url_for("index"))
    try:
        sheets = prepare_sheets(upload_path)
    except Exception as error:
        flash(f"Could not read the file: {error}", "error")
        return redirect(url_for("index"))
    mappings = {}
    for sheet in sheets:
        roles = raw_mapping.get(sheet["name"]) or guess_roles(sheet["headers"], sheet.get("max_hints"))
        mappings[sheet["name"]] = roles_to_mapping(roles)
    classes = build_classes(
        sheets, mappings,
        default_max=settings.get("max_marks_per_subject", 100),
        nonnumeric_mode=nonnumeric_mode,
        class_labels=class_labels,
    )
    if not classes:
        flash("No students found. Check that a column is set to Name and that "
              "the rows contain student data.", "error")
        return redirect(url_for("index"))
    errors, warnings = validate_classes(classes)
    if errors:
        sheet_roles, effective_labels = sheet_roles_payload(
            sheets, {"_class_labels": class_labels}
        )
        return render_template("mapping.html", sheets=sheet_roles,
                               class_labels=effective_labels, settings=settings,
                               terms=TERMS, matched_profile=True,
                               original_name=os.path.basename(upload_path),
                               errors=errors[:40], warnings=warnings[:40],
                               form={"output_format": output_format,
                                     "academic_year": academic_year,
                                     "term": term,
                                     "nonnumeric_mode": nonnumeric_mode})
    processed = process_classes(classes, settings)
    job_id = storage.new_job_id()
    job_dir = storage.new_job_dir(job_id)
    try:
        result = generate_all(processed, settings, academic_year, term, job_dir, output_format)
    except Exception as error:
        traceback.print_exc()
        flash(f"Generation failed: {error}", "error")
        return redirect(url_for("index"))
    profile_payload = dict(mappings)
    profile_payload["_class_labels"] = class_labels
    save_profile(session.get("profile_key") or "default", profile_payload)
    return render_template("results.html", success=True, settings=settings,
                           total_students=result["total_students"],
                           total_files=result.get("total_files", result["total_students"]),
                           total_classes=result["total_classes"],
                           output_format=output_format,
                           format_label=FORMAT_LABELS.get(output_format, output_format.upper()),
                           academic_year=academic_year, term=term,
                           zip_path=result["zip_path"], job_id=job_id,
                           warnings=warnings[:40])

@app.route("/download")
def download():
    path = request.args.get("path", "")
    if not path or not storage.is_inside_output(path):
        return "Invalid download path.", 400
    if not os.path.isfile(path):
        return "File not found.", 404
    return send_file(os.path.realpath(path), as_attachment=True,
                     download_name=os.path.basename(path))

@app.route("/designer", methods=["GET"])
def designer():
    refresh_settings()
    names = list_templates()
    active = settings.get("active_template") or (names[0] if names else "classic")
    selected = request.args.get("template", active)
    if selected not in names:
        selected = names[0] if names else "classic"
    return render_template("designer.html", settings=settings, templates=names,
                           selected=selected, template_html=read_template(selected),
                           theme_css=read_theme(selected), active=active)

@app.route("/designer/save", methods=["POST"])
def designer_save():
    refresh_settings()
    name = (request.form.get("template") or "").strip().lower()
    name = "".join(ch for ch in name if ch.isalnum() or ch in "-_")
    if not name:
        flash("Template name is required.", "error")
        return redirect(url_for("designer"))
    html = request.form.get("template_html", "")
    css = request.form.get("theme_css", "")
    if "<html" not in html.lower():
        flash("The template must be a complete HTML document.", "error")
        return redirect(url_for("designer", template=name))
    write_template(name, html)
    write_theme(name, css)
    current = load_settings()
    current["active_template"] = name
    save_settings(current)
    flash(f"Design '{name}' saved and set as active.", "success")
    return redirect(url_for("designer", template=name))

@app.route("/designer/activate", methods=["POST"])
def designer_activate():
    name = (request.form.get("template") or "").strip()
    current = load_settings()
    if name in list_templates():
        current["active_template"] = name
        save_settings(current)
        flash(f"Active design set to '{name}'.", "success")
    return redirect(url_for("designer", template=name))

@app.route("/preview", methods=["POST"])
def preview():
    refresh_settings()
    html = request.form.get("template_html", "")
    css = request.form.get("theme_css", "")
    if not html.strip():
        return "<p>Template is empty.</p>", 400
    context = build_context(sample_student(), settings, "2026-2027", "Annual Examination", css)
    try:
        rendered = render_template_string(html, context)
    except Exception as error:
        return f"<pre style='color:#b00;padding:16px;font:13px monospace'>{error}</pre>"
    return inject_preview_base(rendered)

@app.route("/settings", methods=["GET", "POST"])
def settings_page():
    refresh_settings()
    if request.method == "POST":
        current = load_settings()
        current["school_name"] = request.form.get("school_name", "").strip()
        current["campus_name"] = request.form.get("campus_name", "").strip()
        current["school_address"] = request.form.get("school_address", "").strip()
        current["school_phone"] = request.form.get("school_phone", "").strip()
        current["academic_year"] = request.form.get("academic_year", "").strip()
        current["show_position"] = request.form.get("show_position") == "on"
        current["show_section"] = request.form.get("show_section") == "on"
        current["pdf_engine"] = request.form.get("pdf_engine", "auto")
        nn = request.form.get("nonnumeric_mode", "absent")
        current["nonnumeric_mode"] = nn if nn in ("absent", "skip") else "absent"
        try:
            current["max_marks_per_subject"] = int(request.form.get("max_marks_per_subject", 100))
        except ValueError:
            current["max_marks_per_subject"] = 100
        try:
            current["pass_percentage"] = float(request.form.get("pass_percentage", 33))
        except ValueError:
            current["pass_percentage"] = 33
        rules = []
        for line in request.form.get("grade_rules", "").splitlines():
            line = line.strip()
            if not line:
                continue
            parts = line.replace("=", " ").replace(":", " ").split()
            if len(parts) < 2:
                continue
            try:
                threshold = float(parts[0])
            except ValueError:
                continue
            rules.append([threshold, parts[1]])
        if rules:
            current["grade_rules"] = sorted(rules, key=lambda item: item[0], reverse=True)
        logo_file = request.files.get("logo")
        if logo_file and logo_file.filename:
            extension = os.path.splitext(logo_file.filename)[1].lower()
            if extension in (".png", ".jpg", ".jpeg", ".gif", ".webp"):
                logo_path = os.path.join(LOGO_DIR, "logo" + extension)
                logo_file.save(logo_path)
                current["logo"] = f"static/uploads/logo{extension}"
        save_settings(current)
        refresh_settings()
        flash("Settings saved.", "success")
        return redirect(url_for("settings_page"))
    return render_template("settings.html", settings=settings, terms=TERMS,
                           settings_file=SETTINGS_FILE,
                           rules_text="\n".join(
                               f"{int(t) if float(t).is_integer() else t} {g}"
                               for t, g in settings.get("grade_rules", [])
                           ))

@app.route("/settings/clear", methods=["POST"])
def settings_clear():
    refresh_settings()
    storage.cleanup_old(keep_days=0)
    flash("Old uploads and generated outputs cleared.", "success")
    return redirect(url_for("settings_page"))

@app.route("/sample")
def sample():
    from openpyxl import Workbook
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Class 5"
    sheet.append(["Sr No", "Roll No", "Student Name", "Father Name", "Class", "Remarks",
                  "English", "Mathematics", "Science", "Islamiat", "Social Studies"])
    for row in [
        [1, 12, "Ayesha Khan", "Muhammad Khan", "Class 5", "Excellent effort", 78, 91, 84, 62, 55],
        [2, 13, "Bilal Ahmed", "Ahmed Ali", "Class 5", "Good progress", 66, 74, 70, 58, 61],
        [3, 14, "Fatima Noor", "Noor Muhammad", "Class 5", "Needs more practice in Maths", 81, 55, 77, 65, 70],
    ]:
        sheet.append(row)
    sheet.append([])
    sheet.append(["", "", "Note: Islamiat and Social Studies are out of 75 in this sheet; "
                          "set their maximum marks on the mapping screen."])
    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return send_file(buffer, as_attachment=True, download_name="sample_marks.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.errorhandler(413)
def too_large(_error):
    limit = settings.get("max_upload_mb", 20)
    flash(f"That file is too large. The limit is {limit} MB.", "error")
    return redirect(url_for("index"))

if __name__ == "__main__":
    storage.cleanup_old(keep_days=int(settings.get("keep_output_days", 14)))
    print("Wiser Result Generator is starting...")
    print("Open http://127.0.0.1:5000 in your browser.")
    app.run(host="127.0.0.1", port=5000, debug=False)
