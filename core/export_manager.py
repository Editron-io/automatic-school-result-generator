"""Per-student file generation, naming, summary CSV and ZIP."""

import csv
import os
import re
import zipfile

from core.docx_engine import html_to_docx
from core.pdf_engine import html_to_pdf
from core.renderer import build_context, read_theme, render_card

def safe_name(value, fallback="Unknown"):
    text = str(value or "").strip() or fallback
    text = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", text)
    text = re.sub(r"\s+", "_", text)
    text = re.sub(r"_+", "_", text).strip("._")
    return text[:80] or fallback

def _unique(name, used):
    candidate = name
    counter = 2
    while candidate.lower() in used:
        stem, ext = os.path.splitext(name)
        candidate = f"{stem}_{counter}{ext}"
        counter += 1
    used.add(candidate.lower())
    return candidate

def generate_all(classes, settings, academic_year, term, job_dir, output_format):
    template_name = settings.get("active_template") or "classic"
    theme_css = read_theme(template_name)
    engine = settings.get("pdf_engine", "auto")
    formats = ["pdf", "word"] if output_format == "both" else [output_format]
    used = {".pdf": set(), ".docx": set()}
    generated = []
    student_count = 0
    
    for class_data in classes:
        class_dir = os.path.join(job_dir, safe_name(class_data["class_name"], "Class"))
        os.makedirs(class_dir, exist_ok=True)
        
        for student in class_data["students"]:
            student_count += 1
            context = build_context(student, settings, academic_year, term, theme_css)
            html = render_card(template_name, context)
            base = f"{safe_name(student['roll_no'], 'NA')}_{safe_name(student['name'])}"
            
            if "pdf" in formats:
                filename = _unique(base + ".pdf", used[".pdf"])
                path = os.path.join(class_dir, filename)
                html_to_pdf(html, path, engine=engine)
                generated.append(path)
                
            if "word" in formats:
                filename = _unique(base + ".docx", used[".docx"])
                path = os.path.join(class_dir, filename)
                html_to_docx(html, path, context) # Passed context here
                generated.append(path)
                
    summary_path = os.path.join(job_dir, "_summary.csv")
    _write_summary(classes, summary_path)
    zip_path = os.path.join(job_dir, f"report_cards_{output_format}.zip")
    
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as archive:
        for file_path in generated + [summary_path]:
            archive.write(file_path, os.path.relpath(file_path, job_dir))
            
    return {
        "zip_path": zip_path,
        "total_students": student_count,
        "total_files": len(generated),
        "total_classes": len(classes),
        "job_dir": job_dir,
    }

def _write_summary(classes, path):
    with open(path, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(["Class", "Section", "Roll No", "Student Name", "Father Name",
                         "Total Obtained", "Total Maximum", "Percentage",
                         "Grade", "Position", "Result"])
        for class_data in classes:
            for student in class_data["students"]:
                writer.writerow([
                    student["class_name"], student.get("section", ""),
                    student["roll_no"], student["name"], student["father_name"],
                    f'{student["total_obtained"]:g}',
                    f'{student["total_maximum"]:g}',
                    f'{student["percentage"]:.2f}',
                    student["grade"], student.get("position") or "",
                    student["result"],
                ])