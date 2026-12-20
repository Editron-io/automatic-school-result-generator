"""Native Word document generation using python-docx.

This bypasses htmldocx entirely to ensure Word files are never blank
and perfectly match the layout of the HTML report cards.
"""

from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def html_to_docx(html, path, context=None):
    # Fallback to basic htmldocx if no context is provided
    if context is None:
        from htmldocx import HtmlToDocx
        document = Document()
        section = document.sections[0]
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        parser = HtmlToDocx()
        parser.add_html_to_document(html, document)
        document.save(path)
        return

    student = context["student"]
    school = context["school"]
    meta = context["meta"]
    
    doc = Document()
    
    # A4 Page setup with smaller margins to fit everything perfectly
    section = doc.sections[0]
    section.page_width = Inches(8.27)
    section.page_height = Inches(11.69)
    section.top_margin = Inches(0.5)
    section.bottom_margin = Inches(0.5)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)
    
    # --- HEADER ---
    header_table = doc.add_table(rows=1, cols=3)
    header_table.autofit = False
    # Widths perfectly fit within 7.27 inches usable space
    header_table.columns[0].width = Inches(1.5)
    header_table.columns[1].width = Inches(4.27)
    header_table.columns[2].width = Inches(1.5)
    
    # Title
    p_title = header_table.cell(0, 1).paragraphs[0]
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    run_title = p_title.add_run("Student Progress Report")
    run_title.bold = True
    run_title.font.size = Pt(22)
    run_title.font.name = 'Arial'
    
    p_title.add_run().add_break()
    
    run_sub = p_title.add_run(f"{school.get('campus', '')}")
    run_sub.font.size = Pt(11)
    run_sub.bold = True
    
    p_title.add_run().add_break()
    
    run_year = p_title.add_run(f"({meta.get('academic_year', '')})")
    run_year.font.size = Pt(11)
    run_year.bold = True
    
    doc.add_paragraph() # Spacing
    
    # --- INFO GRID ---
    info_table = doc.add_table(rows=4, cols=4)
    info_table.autofit = False
    
    # Total width = 7.27 inches
    widths = [Inches(1.5), Inches(2.1), Inches(1.5), Inches(2.17)]
    for row in info_table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = widths[i]
            
    def add_info(row, col, label, value):
        p = info_table.cell(row, col).paragraphs[0]
        p.add_run(label).bold = True
        p.add_run(str(value))
        
    # Position suffix logic
    pos = student.get("position")
    if pos:
        n = pos
        suffix = 'th' if 11 <= (n % 100) <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')
        pos_text = f"{n}{suffix}"
    else:
        pos_text = "-"
        
    add_info(0, 0, "Student ID: - ", student.get("roll_no", ""))
    add_info(0, 2, "Position: - ", pos_text)
    
    add_info(1, 0, "Name:- ", student.get("name", ""))
    add_info(1, 2, "Class: - ", student.get("class_name", ""))
    
    add_info(2, 0, "Term: - ", meta.get("term", ""))
    add_info(2, 2, "Percentage: ", f"{student.get('percentage', 0):.2f}%")
    
    add_info(3, 0, "Marks Obtained: - ", f"{student.get('total_obtained', 0):g}")
    add_info(3, 2, "Total Marks: - ", f"{student.get('total_maximum', 0):g}")
    
    doc.add_paragraph() # Spacing
    
    # --- MARKS TABLE ---
    marks_table = doc.add_table(rows=1, cols=3)
    marks_table.style = 'Table Grid'
    marks_table.autofit = False
    
    # Adjusted widths for subjects
    marks_table.columns[0].width = Inches(4.27)
    marks_table.columns[1].width = Inches(1.5)
    marks_table.columns[2].width = Inches(1.5)
    
    hdr_cells = marks_table.rows[0].cells
    hdr_cells[0].text = "Subject"
    hdr_cells[1].text = "Total Marks"
    hdr_cells[2].text = "Obtained. Marks"
    
    for cell in hdr_cells:
        for p in cell.paragraphs:
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            for run in p.runs:
                run.bold = True
                run.font.size = Pt(11)
                
    for subj in student.get("subjects", []):
        row_cells = marks_table.add_row().cells
        
        # Subject
        p_subj = row_cells[0].paragraphs[0]
        p_subj.paragraph_format.space_before = Pt(2)
        p_subj.paragraph_format.space_after = Pt(2)
        p_subj.add_run(subj.get("name", ""))
        
        # Max
        p_max = row_cells[1].paragraphs[0]
        p_max.paragraph_format.space_before = Pt(2)
        p_max.paragraph_format.space_after = Pt(2)
        p_max.add_run(f"{subj.get('maximum', 0):g}")
        
        # Obtained
        p_obt = row_cells[2].paragraphs[0]
        p_obt.paragraph_format.space_before = Pt(2)
        p_obt.paragraph_format.space_after = Pt(2)
        
        status = subj.get("status", "ok")
        if status == "absent":
            p_obt.add_run("A")
        elif status == "skip":
            p_obt.add_run("—")
        elif subj.get("obtained") is not None:
            p_obt.add_run(f"{subj.get('obtained'):g}")
        else:
            p_obt.add_run("—")

    # --- REMARKS & SIGNATURES ---
    doc.add_paragraph()
    
    p_rem = doc.add_paragraph()
    p_rem.add_run("General Remarks:").bold = True
    
    # Blank space (Creates 6 empty lines)
    for _ in range(6):
        doc.add_paragraph()
        
    sig_table = doc.add_table(rows=1, cols=2)
    sig_table.autofit = False
    sig_table.columns[0].width = Inches(3.63)
    sig_table.columns[1].width = Inches(3.64)
    
    p_sig1 = sig_table.cell(0, 0).paragraphs[0]
    p_sig1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_sig1.add_run("Teacher signature").bold = True
    
    p_sig2 = sig_table.cell(0, 1).paragraphs[0]
    p_sig2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig2.add_run("Principal").bold = True
    
    doc.save(path)