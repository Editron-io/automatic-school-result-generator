"""Data checks that run before any report card is generated.

When the sheet supplies authoritative Total Max / Total Obtained columns,
per-subject anomalies become warnings instead of blocking errors.
"""

def validate_classes(classes):
    errors = []
    warnings = []
    for class_data in classes:
        class_name = class_data["class_name"]
        seen_rolls = {}
        for student in class_data["students"]:
            row = student["excel_row"]
            name = student["name"]
            roll = str(student["roll_no"] or "").strip()
            has_totals = (student.get("total_max") is not None
                          and student.get("total_obtained") is not None)
            if roll:
                if roll in seen_rolls:
                    errors.append(f"{class_name} (row {row}): duplicate roll number "
                                  f"'{roll}' — also used by {seen_rolls[roll]}.")
                else:
                    seen_rolls[roll] = name
            else:
                warnings.append(f"{class_name} (row {row}): {name} has no roll number.")
            if not student["subjects"]:
                errors.append(f"{class_name} (row {row}): {name} has no subject columns mapped.")
                continue
            if has_totals:
                tm = float(student["total_max"])
                to = float(student["total_obtained"])
                if to > tm:
                    warnings.append(f"{class_name} (row {row}): {name} — obtained total "
                                    f"{to:g} exceeds total max {tm:g}.")
            for subject, data in student["subjects"].items():
                status = data.get("status") or "ok"
                maximum = data.get("max") or 100
                obtained = data.get("obtained")
                raw = data.get("raw")
                if status in ("absent", "skip"):
                    continue
                def record(message):
                    if has_totals:
                        warnings.append(message)
                    else:
                        errors.append(message)
                if status == "blank" or (status == "ok" and obtained is None):
                    shown = "" if raw is None else str(raw).strip()
                    if shown == "":
                        record(f"{class_name} (row {row}): {name} — missing marks for {subject}.")
                    else:
                        record(f"{class_name} (row {row}): {name} — invalid marks '{shown}' for {subject}.")
                    continue
                if status == "invalid":
                    shown = "" if raw is None else str(raw).strip()
                    record(f"{class_name} (row {row}): {name} — invalid marks '{shown}' for {subject}.")
                    continue
                if obtained < 0:
                    record(f"{class_name} (row {row}): {name} — negative marks in {subject}.")
                elif obtained > maximum:
                    record(f"{class_name} (row {row}): {name} — {subject} marks "
                           f"{obtained:g} exceed the maximum of {maximum:g}.")
    return errors, warnings
