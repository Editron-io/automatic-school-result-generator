# Wiser Result Generator — Universal Edition

A local, single-user web app for a school office: **upload any Excel marks file → get one
report card per student, as PDF or Word, zipped by class.**

Unlike a fixed-format tool, this one **learns each school's spreadsheet layout**: it
auto-detects the header row and column meanings, shows you a mapping screen to confirm,
and remembers that mapping for next term.

## What it does

- **Universal Excel ingestion** — `.xlsx`, `.xlsm`, `.xls`, `.csv`; multiple sheets; title/merged
  rows above the header; merged header cells; formula cells (cached values).
- **Column mapping screen** — every column gets a dropdown: Ignore / Roll / Name / Father /
  Class / Section / Remarks / Subject. Per-subject max marks supported.
- **Remembers formats** — the mapping is saved against a fingerprint of the headers and
  re-applied automatically next time.
- **One file per child** — `output/<job>/<Class>/<Roll>_<Name>.pdf`, plus a `_summary.csv`
  and a ZIP of everything. Duplicate names are auto-suffixed, so nobody overwrites anybody.
- **Report card design is a template** — HTML + CSS, editable in the browser at `/designer`
  with live preview. Change the whole look without touching Python.
- **Settings page** — school name, campus, logo, grade rules, pass mark, position on/off.
- **Validation** — duplicate rolls, missing/invalid marks, marks above per-subject max,
  negative marks, with clear row references.

## Install

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
python app.py
```

Open http://127.0.0.1:5000.

## Daily use

1. **Upload** the marks workbook.
2. **Confirm columns** on the mapping screen (only the first time per format).
3. Pick **PDF** or **Word**, academic year, term → **Generate**.
4. **Download** the ZIP. Each child has their own file.

Use **Download sample Excel** on the home page if you want to see the expected shape.

## Changing the report card design (no code)

Go to **Designer**:

- Left: the HTML template. Right: the CSS.
- **Preview** renders a sample student instantly.
- **Save** writes it and makes it the active design.

Available template variables:

```
school.name, school.campus, school.address, school.phone, school.logo
meta.academic_year, meta.term, meta.generated_on
student.name, student.roll_no, student.father_name,
student.class_name, student.section, student.remarks
student.subjects           -> list of {name, obtained, maximum, percentage, grade, pass}
student.total_obtained, student.total_maximum
student.percentage, student.grade, student.position, student.result
options.show_position
theme_css                  -> put inside <style>{{ theme_css|safe }}</style>
```

Example subject loop:

```
{% for s in student.subjects %}
<tr>
  <td>{{ s.name }}</td>
  <td class="center">{{ s.maximum }}</td>
  <td class="center">{{ s.obtained }}</td>
  <td class="center">{{ s.percentage }}%</td>
  <td class="center">{{ s.grade }}</td>
</tr>
{% endfor %}
```

## PDF engines

`config.SETTINGS["pdf_engine"]` = `auto` | `weasyprint` | `xhtml2pdf`.

- **xhtml2pdf** is installed by default and works everywhere with zero system dependencies.
- **WeasyPrint** gives far better CSS support (flexbox, modern layout) but on Windows needs
GTK libraries. If it is importable it is used automatically under `auto`.

For maximum design freedom, install WeasyPrint (see their docs for the Windows GTK runtime).

## Word export

Word gets the same content and tables, but Word ignores CSS — expect Word's own styling.
PDF is the design-accurate format.

## Folder layout

```
app.py                Flask routes
config.py             paths + default settings
core/excel_reader.py  universal Excel/CSV reading + column guessing
core/profiles.py      remembered column mappings
core/validation.py    data checks
core/calculations.py  totals, grades, positions
core/renderer.py      Jinja2 card rendering
core/pdf_engine.py    HTML -> PDF (WeasyPrint / xhtml2pdf)
core/docx_engine.py   HTML -> DOCX
core/export_manager.py naming, dedupe, summary CSV, ZIP
core/storage.py       job folders + cleanup
templates/cards/      report card designs (editable in browser)
static/themes/        report card CSS
data/                 uploads, outputs, settings, saved mappings
```

## Security note

This is a **local tool**. It binds to `127.0.0.1` and has no login. Do not expose it to the
internet as-is: run it on the office machine, or put it behind a VPN/reverse proxy with
authentication if it must be reachable.

</BDS:create_file>

<BDS:create_file fileName="ResultGenrator/requirements.txt">

```text
Flask>=3.0
openpyxl>=3.1
Jinja2>=3.1
xhtml2pdf>=0.2.11
python-docx>=1.1
htmldocx>=0.0.6
beautifulsoup4>=4.12
xlrd>=2.0.1
weasyprint>=61.0 ; platform_system != "Windows"

