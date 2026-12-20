"""Universal spreadsheet reader.

Handles .xlsx/.xlsm (openpyxl), .xls (xlrd) and .csv. Never assumes a fixed
layout: finds the header row, guesses what each column means, reads the
max-marks row above the header, and leaves the final decision to the mapping
screen. Supports "Total Max" / "Total Obtained" roles, section-divider rows
("Ist term", "Tracing"), and treating _ / - / A as absent or skipped marks.
Also supports "Subject (Grade Only)" columns for text-based grading.
"""

import csv
import os
import re

try:
    from openpyxl import load_workbook
except ImportError:
    load_workbook = None

try:
    import xlrd
except ImportError:
    xlrd = None

FIELD_ALIASES = {
    "roll": ["roll no", "roll number", "rollno", "roll", "reg no", "reg number",
             "registration no", "registration number", "admission no", "adm no",
             "student id", "id no", "id"],
    "name": ["student name", "students name", "name of student", "name",
             "student", "pupil name", "full name", "candidate name"],
    "father": ["father name", "fathers name", "father", "f name", "fname",
               "guardian name", "guardian", "parent name", "parent"],
    "class": ["class", "class name", "grade", "grade name", "standard", "std"],
    "section": ["section", "sec", "division", "div"],
    "remarks": ["remarks", "remark", "teacher remarks", "comments", "comment",
                "note", "notes", "teacher comment"],
    "total_max": ["total marks", "total max", "max total", "maximum total",
                  "total maximum", "total maximum marks", "max marks total",
                  "out of", "total out of"],
    "total_obtained": ["obt marks", "obtained marks", "marks obtained", "obt mark",
                       "obtained total", "total obtained", "obtained"],
}

IGNORE_HINTS = [
    "sr", "sr no", "s no", "serial", "serial no", "no",
    "total", "grand total", "total marks", "obtained total",
    "percentage", "percent", "pct", "marks percentage", "% tage", "%tage",
    "tage", "percentage marks", "obt marks", "obtained marks",
    "grade", "position", "rank", "result", "status", "pass fail",
    "attendance", "present", "absent",
    "dob", "date of birth", "gender", "sex",
    "contact", "phone", "mobile", "address", "email", "fee", "discount",
]

GRADE_ONLY_HINTS = [
    "handwriting", "behavior", "behaviour", "conduct", "co curricular", 
    "co-curricular", "activity", "activities", "discipline", "moral", 
    "sports", "drawing", "art", "physical", "health", "reading", "recitation"
]

FIELD_ORDER = ["roll", "name", "father", "class", "section", "remarks",
               "total_max", "total_obtained"]

VALID_EXTENSIONS = {".xlsx", ".xlsm", ".xls", ".csv"}

SECTION_TOKENS = {"total", "totals", "grand total", "grand totals",
                  "sum", "sums", "average", "averages"}

ABSENT_TOKENS = {"_", "-", "–", "—", "a", "ab", "x", "abs", "absent",
                 "n/a", "na", "nil", "none"}

def norm(value):
    if value is None:
        return ""
    text = str(value).strip().lower().replace("&", "and")
    text = re.sub(r"[^a-z0-9%]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()

def _score(text, alias):
    if not text or not alias:
        return 0.0
    if text == alias:
        return 1.0
    if len(alias) < 3:
        return 0.0
    if text.startswith(alias):
        return 0.85
    if alias in text:
        return 0.75
    if len(text) >= 3 and text in alias:
        return 0.55
    return 0.0

def _is_number(value):
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return True
    if isinstance(value, str):
        try:
            float(value.strip())
            return True
        except ValueError:
            return False
    return False

def _to_float(value):
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("%", "")
    if not text:
        return None
    try:
        return float(text)
    except ValueError:
        return None

def classify_marks(raw, nonnumeric_mode="absent", is_grade_only=False):
    if is_grade_only:
        if raw is None or (isinstance(raw, str) and not raw.strip()):
            return {"raw": "", "value": None, "status": "blank"}
        return {"raw": str(raw).strip(), "value": None, "status": "grade_only"}
        
    if raw is None:
        return {"raw": raw, "value": None, "status": "blank"}
    if isinstance(raw, str) and not raw.strip():
        return {"raw": raw, "value": None, "status": "blank"}
    number = _to_float(raw)
    if number is not None:
        return {"raw": raw, "value": number, "status": "ok"}
    text = str(raw).strip().lower()
    if text in ABSENT_TOKENS:
        status = "skip" if nonnumeric_mode == "skip" else "absent"
        return {"raw": raw, "value": None, "status": status}
    return {"raw": raw, "value": None, "status": "invalid"}

def _fill_merged(grid, merged_ranges, get_value):
    for r1, c1, r2, c2 in merged_ranges:
        value = get_value(r1, c1)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if r < len(grid) and c < len(grid[r]):
                    grid[r][c] = value

def _grid_from_openpyxl(path):
    workbook = load_workbook(path, data_only=True)
    sheets = []
    for sheet in workbook.worksheets:
        grid = [[cell.value for cell in row] for row in sheet.iter_rows()]
        if not grid:
            continue
        merged = [(rng.min_row - 1, rng.min_col - 1, rng.max_row - 1, rng.max_col - 1)
                  for rng in sheet.merged_cells.ranges]
        _fill_merged(grid, merged, lambda r, c: grid[r][c])
        sheets.append({"name": sheet.title, "grid": grid})
    return sheets

def _grid_from_xlrd(path):
    if xlrd is None:
        raise RuntimeError("Reading .xls files requires the xlrd package.")
    book = xlrd.open_workbook(path, formatting_info=False)
    sheets = []
    for sheet in book.sheets():
        grid = [sheet.row_values(r) for r in range(sheet.nrows)]
        if not grid:
            continue
        merged = [(r1, c1, r2 - 1, c2 - 1)
                  for r1, r2, c1, c2 in getattr(sheet, "merged_cells", [])]
        _fill_merged(grid, merged, lambda r, c: grid[r][c])
        sheets.append({"name": sheet.name, "grid": grid})
    return sheets

def _grid_from_csv(path):
    last_error = None
    for encoding in ("utf-8-sig", "utf-16", "cp1252", "latin-1"):
        try:
            with open(path, "r", encoding=encoding, newline="") as handle:
                sample = handle.read(4096)
                handle.seek(0)
                try:
                    dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
                except csv.Error:
                    dialect = csv.excel
                grid = [row for row in csv.reader(handle, dialect)]
            name = os.path.splitext(os.path.basename(path))[0]
            return [{"name": name, "grid": grid}]
        except (UnicodeDecodeError, OSError) as error:
            last_error = error
            continue
    raise RuntimeError(f"Could not read CSV file: {last_error}")

def read_grids(path):
    extension = os.path.splitext(path)[1].lower()
    if extension in (".xlsx", ".xlsm"):
        if load_workbook is None:
            raise RuntimeError("openpyxl is required to read Excel files.")
        return _grid_from_openpyxl(path)
    if extension == ".xls":
        return _grid_from_xlrd(path)
    if extension == ".csv":
        return _grid_from_csv(path)
    raise ValueError(f"Unsupported file type: {extension}")

def _all_aliases():
    aliases = []
    for values in FIELD_ALIASES.values():
        aliases.extend(values)
    aliases.extend(IGNORE_HINTS)
    return aliases

def _row_header_score(row):
    aliases = _all_aliases()
    score = 0.0
    filled = 0
    for value in row:
        if value is None:
            continue
        text = norm(value)
        if not text:
            continue
        filled += 1
        best = max((_score(text, alias) for alias in aliases), default=0.0)
        if best >= 0.85:
            score += 2.0
        elif best >= 0.55:
            score += 1.0
        if isinstance(value, str):
            score += 0.05
    if filled < 2:
        return -1.0
    return score

def detect_header_row(grid, search_limit=20):
    best_index = 0
    best_score = -1.0
    for index, row in enumerate(grid[:search_limit]):
        score = _row_header_score(row)
        if score > best_score:
            best_score = score
            best_index = index
    return best_index, best_score

def _build_headers(grid, header_row):
    headers = [str(cell).strip() if cell is not None else "" for cell in grid[header_row]]
    data_start = header_row + 1
    if data_start >= len(grid):
        return headers, data_start
    next_row = grid[data_start]
    looks_numeric = any(_is_number(cell) for cell in next_row if cell is not None)
    next_text = [norm(cell) for cell in next_row if cell is not None and str(cell).strip()]
    if not looks_numeric and next_text and _row_header_score(next_row) < 1.0:
        for index in range(min(len(headers), len(next_row))):
            sub = next_row[index]
            if sub is None or str(sub).strip() == "":
                continue
            sub_text = str(sub).strip()
            headers[index] = (f"{headers[index]} {sub_text}".strip()
                              if headers[index] else sub_text)
        data_start += 1
    while headers and not headers[-1]:
        headers.pop()
    return headers, data_start

def _detect_max_row(grid, header_row):
    if header_row <= 0:
        return {}
    row = grid[header_row - 1]
    hints = {}
    numeric = 0
    for index, value in enumerate(row):
        number = _to_float(value)
        if number is not None and number > 0:
            hints[index] = number
            numeric += 1
    if numeric < 2:
        return {}
    return hints

def prepare_sheets(path):
    raw_sheets = read_grids(path)
    prepared = []
    for sheet in raw_sheets:
        grid = sheet["grid"]
        if not grid or not any(row for row in grid):
            continue
        header_row, score = detect_header_row(grid)
        if score <= 0:
            continue
        headers, data_start = _build_headers(grid, header_row)
        if not headers:
            continue
        max_hints = _detect_max_row(grid, header_row)
        rows = []
        for row in grid[data_start:]:
            if not any(cell is not None and str(cell).strip() != "" for cell in row):
                continue
            rows.append(list(row) + [None] * (len(headers) - len(row)))
        if not rows:
            continue
        prepared.append({
            "name": sheet["name"],
            "headers": headers,
            "header_row": header_row + 1,
            "rows": rows,
            "sample": rows[:3],
            "max_hints": max_hints,
        })
    return prepared

def guess_roles(headers, max_hints=None):
    max_hints = max_hints or {}
    roles = []
    for index, header in enumerate(headers):
        hint = max_hints.get(index)
        roles.append({
            "col": index,
            "role": "ignore",
            "subject_name": (header or f"Subject {index + 1}").strip(),
            "max": hint if hint else 100,
        })
    taken = set()
    for field in FIELD_ORDER:
        best_score = 0.0
        best_index = None
        for index, header in enumerate(headers):
            if index in taken:
                continue
            text = norm(header)
            if not text:
                continue
            for alias in FIELD_ALIASES[field]:
                score = _score(text, alias)
                if score > best_score:
                    best_score = score
                    best_index = index
        if best_index is not None and best_score >= 0.55:
            roles[best_index]["role"] = field
            taken.add(best_index)
    if "roll" not in {roles[i]["role"] for i in taken}:
        for index, header in enumerate(headers):
            if index in taken:
                continue
            text = norm(header)
            if text in ("sr", "sr no", "s no", "serial", "serial no", "no"):
                roles[index]["role"] = "roll"
                taken.add(index)
                break
    for index, header in enumerate(headers):
        if index in taken:
            continue
        text = norm(header)
        if not text:
            roles[index]["role"] = "ignore"
            continue
        if any(_score(text, hint) >= 0.75 for hint in IGNORE_HINTS):
            roles[index]["role"] = "ignore"
        elif any(_score(text, hint) >= 0.75 for hint in GRADE_ONLY_HINTS):
            roles[index]["role"] = "subject_grade_only"
        else:
            roles[index]["role"] = "subject"
            
    seen = {}
    for item in roles:
        if item["role"] not in ("subject", "subject_grade_only"):
            continue
        name = item["subject_name"]
        key = name.strip().lower()
        if key in seen:
            seen[key] += 1
            item["subject_name"] = f"{name} ({seen[key]})"
        else:
            seen[key] = 1
    return roles

def roles_to_mapping(roles):
    mapping = {
        "roll": None, "name": None, "father": None, "class": None,
        "section": None, "remarks": None,
        "total_max": None, "total_obtained": None, "subjects": [],
    }
    for item in roles:
        role = item["role"]
        if role in ("ignore", "subject", "subject_grade_only"):
            continue
        if mapping.get(role) is None:
            mapping[role] = item["col"]
            
    for item in roles:
        if item["role"] not in ("subject", "subject_grade_only"):
            continue
        mapping["subjects"].append({
            "col": item["col"],
            "name": item.get("subject_name") or f"Subject {item['col'] + 1}",
            "max": item.get("max") or 100,
            "grade_only": item["role"] == "subject_grade_only"
        })
    return mapping

def mapping_to_roles(roles, mapping):
    roles = [dict(item) for item in roles]
    for field in FIELD_ORDER:
        column = mapping.get(field)
        if column is None:
            continue
        for item in roles:
            if item["col"] == column:
                item["role"] = field
    subject_columns = {s["col"]: s for s in mapping.get("subjects", [])}
    for item in roles:
        if item["col"] in subject_columns:
            stored = subject_columns[item["col"]]
            if stored.get("grade_only"):
                item["role"] = "subject_grade_only"
            else:
                item["role"] = "subject"
            item["subject_name"] = stored.get("name") or item["subject_name"]
            item["max"] = stored.get("max") or 100
        elif item["role"] in ("subject", "subject_grade_only"):
            item["role"] = "ignore"
    return roles

def build_classes(prepared_sheets, mappings, default_max=100,
                  nonnumeric_mode="absent", class_labels=None):
    classes = {}
    class_labels = class_labels or {}
    for sheet in prepared_sheets:
        mapping = mappings.get(sheet["name"])
        if not mapping:
            continue
        name_col = mapping.get("name")
        if name_col is None:
            continue
        default_class = (class_labels.get(sheet["name"]) or sheet["name"]).strip() or sheet["name"]
        section_label = ""
        for offset, row in enumerate(sheet["rows"]):
            def cell(column):
                if column is None or column >= len(row):
                    return None
                return row[column]
            filled = [i for i, v in enumerate(row) if v is not None and str(v).strip() != ""]
            if len(filled) == 1 and filled[0] in (0, 1) and filled[0] != name_col:
                label = str(row[filled[0]]).strip()
                if label and norm(label) not in SECTION_TOKENS:
                    section_label = label
                continue
            student_name = cell(name_col)
            if student_name is None or str(student_name).strip() == "":
                continue
            first_text = norm(row[0]) if row else ""
            if first_text in SECTION_TOKENS:
                continue
            class_column = mapping.get("class")
            class_name = (str(cell(class_column)).strip()
                          if class_column is not None and cell(class_column) not in (None, "")
                          else default_class)
            section_column = mapping.get("section")
            if section_column is not None and cell(section_column) not in (None, ""):
                section = str(cell(section_column)).strip()
            else:
                section = section_label
                
            subjects = {}
            for subject in mapping.get("subjects", []):
                value = cell(subject["col"])
                is_grade_only = subject.get("grade_only", False)
                info = classify_marks(value, nonnumeric_mode, is_grade_only)
                subjects[subject["name"]] = {
                    "raw": value, "obtained": info["value"],
                    "max": subject.get("max") or default_max,
                    "status": info["status"],
                    "grade_only": is_grade_only
                }
            total_max_raw = cell(mapping.get("total_max"))
            total_obtained_raw = cell(mapping.get("total_obtained"))
            record = {
                "name": str(student_name).strip(),
                "roll_no": cell(mapping.get("roll")),
                "father_name": cell(mapping.get("father")),
                "section": section,
                "remarks": cell(mapping.get("remarks")),
                "class_name": class_name,
                "sheet": sheet["name"],
                "excel_row": sheet["header_row"] + offset + 1,
                "subjects": subjects,
                "total_max": _to_float(total_max_raw),
                "total_obtained": _to_float(total_obtained_raw),
                "total_max_raw": total_max_raw,
                "total_obtained_raw": total_obtained_raw,
            }
            for key in ("roll_no", "father_name", "remarks"):
                value = record[key]
                record[key] = "" if value is None else str(value).strip()
            classes.setdefault(class_name, []).append(record)
    return [{"class_name": name, "students": students}
            for name, students in classes.items()]
