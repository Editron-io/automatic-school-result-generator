"""Totals, percentages, grades and class positions.

Uses authoritative Total Max / Total Obtained columns when present; otherwise
sums the per-subject values. Positions are ranked per (class, section) so
sub-groups such as "Ist term" and "Tracing" each get their own 1st, 2nd, 3rd.
"""

def get_grade(percentage, grade_rules):
    for threshold, grade in sorted(grade_rules, key=lambda item: item[0], reverse=True):
        if percentage >= threshold:
            return grade
    return "F"

def calculate_student(student, settings):
    grade_rules = settings.get("grade_rules") or [[0, "F"]]
    pass_percentage = float(settings.get("pass_percentage", 33))
    subjects = []
    sum_obtained = 0.0
    sum_maximum = 0.0
    
    for name, data in student["subjects"].items():
        if data.get("status") == "grade_only":
            subjects.append({
                "name": name, 
                "maximum": None, 
                "obtained": None,
                "raw": data.get("raw"), 
                "status": "grade_only",
                "percentage": None, 
                "grade": data.get("raw") if data.get("raw") else "—", 
                "pass": True
            })
            continue

        maximum = float(data.get("max") or 100)
        obtained = data.get("obtained")
        status = data.get("status") or ("ok" if obtained is not None else "blank")
        entry = {
            "name": name, "maximum": round(maximum, 2),
            "obtained": None, "raw": data.get("raw"), "status": status,
            "percentage": None, "grade": "—", "pass": False,
        }
        if status == "ok" and obtained is not None:
            v = float(obtained)
            pct = (v / maximum * 100) if maximum else 0.0
            entry["obtained"] = round(v, 2)
            entry["percentage"] = round(pct, 2)
            entry["grade"] = get_grade(pct, grade_rules)
            entry["pass"] = pct >= pass_percentage
            sum_obtained += v
            sum_maximum += maximum
        subjects.append(entry)
        
    total_maximum = student.get("total_max")
    total_maximum = float(total_maximum) if total_maximum is not None else sum_maximum
    total_obtained = student.get("total_obtained")
    total_obtained = float(total_obtained) if total_obtained is not None else sum_obtained
    percentage = (total_obtained / total_maximum * 100) if total_maximum else 0.0
    
    return {
        "name": student["name"], "roll_no": student["roll_no"],
        "father_name": student["father_name"],
        "class_name": student["class_name"],
        "section": student.get("section", ""),
        "remarks": student["remarks"], "subjects": subjects,
        "total_obtained": round(total_obtained, 2),
        "total_maximum": round(total_maximum, 2),
        "percentage": round(percentage, 2),
        "grade": get_grade(percentage, grade_rules),
        "result": "PASS" if percentage >= pass_percentage else "FAIL",
        "position": None,
        "uses_sheet_totals": (
            student.get("total_max") is not None
            and student.get("total_obtained") is not None
        ),
    }

def assign_positions(classes):
    for class_data in classes:
        order = []
        groups = {}
        for student in class_data["students"]:
            key = student.get("section") or ""
            if key not in groups:
                groups[key] = []
                order.append(key)
            groups[key].append(student)
        for key in order:
            students = groups[key]
            students.sort(key=lambda item: item["total_obtained"], reverse=True)
            previous = None
            position = 0
            for index, student in enumerate(students, start=1):
                if student["total_obtained"] != previous:
                    position = index
                    previous = student["total_obtained"]
                student["position"] = position
        class_data["students"] = [s for key in order for s in groups[key]]
    return classes

def process_classes(classes, settings):
    processed = []
    for class_data in classes:
        students = [calculate_student(s, settings) for s in class_data["students"]]
        processed.append({"class_name": class_data["class_name"], "students": students})
    return assign_positions(processed)
