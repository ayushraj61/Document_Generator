# word_helpers.py
import os
import csv
import copy
import pandas as pd
from io import BytesIO
from datetime import datetime

from django.conf import settings
from django.http import HttpResponse
from django.shortcuts import render, redirect

from docx import Document
from docx.shared import Pt, Inches, Cm, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL
from docx.image.exceptions import UnrecognizedImageError
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls






def insert_page_number(cell):
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = paragraph.add_run()
    
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')

    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = "PAGE"

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')

    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')

    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_initial_report_structure(doc, obj):
    sections = doc.sections
    for section in sections:
        section.left_margin = Cm(2)
        section.right_margin = Cm(2)

    # Logos Table
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    try:
        tbl.cell(0, 0).paragraphs[0].add_run().add_picture('static/images/railway_logo.png', width=Inches(1.25), height=Inches(1))
        tbl.cell(0, 1).paragraphs[0].add_run().add_picture('static/images/rdso_logo.png', width=Inches(4), height=Inches(1))
        tbl.cell(0, 2).paragraphs[0].add_run().add_picture('static/images/goi_logo.png', width=Inches(1.25), height=Inches(1))
    except UnrecognizedImageError:
        pass

    # Headers
    doc.add_paragraph('केवल कार्यालय प्रयोग हेतु').alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph('For Official use only').alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph('परीक्षण निदेषालय').alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph('TESTING DIRECTORATE').alignment = WD_ALIGN_PARAGRAPH.CENTER

    para = doc.add_paragraph(
        f"OSCILLATION TRIAL OF {obj.get('typecoach', '')} UPTO MAXIMUM TEST SPEED OF 180 KMPH AS PER 3rd REPORT OF STANDING CRITERIA COMMITTEE OVER {obj.get('testsection', '')} SECTION OF {obj.get('zone', '')} RAILWAY ON TRACK MAINTAINED AS PER PROVISIONS OF INDIAN RAILWAYS PERMANENT WAY MANUAL, JUNE-2020, CONTAINING TRACK GEOMETRY STANDARDS UNDER PARA 522."
    )
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.runs[0].bold = True

    # Insert image from pictestrack
    pict = obj.get('pictestrack', None)
    if pict:
       try:
           doc.add_picture(pict.file, width=Inches(7), height=Inches(3))
       except UnrecognizedImageError:
           pass

    doc.add_paragraph('रिपोर्ट सं.-अ.अ.मा.सं./2024/टी.जी./एम.टी.- 2190/एफ / रिवी.-0/संषोधन-कुछ नही').alignment = WD_ALIGN_PARAGRAPH.CENTER

    try:
        formatted_date = datetime.strptime(obj.get('Datedosc', ''), "%Y-%m-%d").strftime("%d-%m-%Y")
    except Exception:
        formatted_date = ""

    doc.add_paragraph(f"दिनांक {formatted_date}").alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"REPORT NO. RDSO/2024/TG/MT-{obj.get('mt', '')}  2190 / F Rev.-0 / Amendment – Nil").alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"Dated {formatted_date}").alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Signature table
    table = doc.add_table(rows=3, cols=4, style='Table Grid')
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.rows[0].height = Cm(2)
    table.rows[0].height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    table.cell(1, 0).text = "Executive Director"
    table.cell(1, 1).text = "Director/JD"
    table.cell(1, 2).text = "DD/ARE"
    table.cell(1, 3).text = "SSRE/JRE"
    table.cell(2, 0).text = "(Approved)"
    table.cell(2, 1).text = "(Reviewed)"
    table.cell(2, 2).text = "(Checked)"
    table.cell(2, 3).text = "(Prepared)"

    doc.add_page_break()

    # FORWARD
    doc.add_paragraph('FORWARD').alignment = WD_ALIGN_PARAGRAPH.CENTER
    para = doc.add_paragraph(
        'This report is based on tests conducted by the Testing Directorate of RDSO. Although every care has been taken for recording data accurately and analyzing it objectively, the views expressed in this report are subject to modifications in the light of fresh data from time to time. Further, they do not necessarily represent the views of the Ministry of Railways (Railway Board), Government of India.'
    )
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    para = doc.add_paragraph(
        'This report is the property of RDSO and is meant essentially for official use. It may not be loaned, reproduced in part or full, or quoted as an authority without prior written permission of the Director General, RDSO, Lucknow.'
    )
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    # Signatures
    table = doc.add_table(rows=2, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.cell(0, 0).text = obj.get('ed_name', '')
    table.cell(1, 0).text = "Executive Director/Testing"
    table.cell(0, 1).text = obj.get('dir_name', '')
    table.cell(1, 1).text = "Director/Testing"

    # PRÁKKATHAN
    doc.add_paragraph('प्राक्कथन').alignment = WD_ALIGN_PARAGRAPH.CENTER
    para = doc.add_paragraph(
        'यह रिपोर्ट अ0 अ0 मा0 सं0 के परीक्षण निदेषालय द्वारा किये गये परीक्षणों पर आधारित है। यद्यपि आकड़ो के अभिलेखन एवं विष्लेषण में अत्यन्त सावधानी बरती गई है, फिर भी इस रिपोर्ट में प्रस्तुत साक्ष्य समय - समय पर प्राप्त नये आकड़ो की रोषनी में संषोधनीय हैं तथा ये आवशयक रूप से भारत सरकार, रेल मंत्रालय, रेल संगठन के विचार नहीं है।'
    )
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para = doc.add_paragraph(
        'यह रिपोर्ट अ0 अ0 मा0 सं0 की सम्पत्ति है तथा विषेष रूप से सरकारी उपयोग के लिये बनायी गई है। यह रिपोर्ट महानिदेशक, अ0 अ0 मा0 सं0, लखनऊ की अनुमति के बिना न तो उधार दी जा सकती है और न ही आंशिक या पूर्ण रूप से कहीं अधिकृत रूप से उद्धृत की जा सकती है'
    )
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    table = doc.add_table(rows=2, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.cell(0, 0).text = obj.get('edhindi', '')
    table.cell(1, 0).text = "कार्यकारी निदेशक/परीक्षण"
    table.cell(0, 1).text = obj.get('dirhindi', '')
    table.cell(1, 1).text = "निदेशक/परीक्षण/ओ0टी0-III"

    # Footer
    footer = doc.sections[0].footer
    table = footer.add_table(1, 3, Inches(6))
    table.style = 'TableGrid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.cell(0, 0).text = "Testing Directorate"
    table.cell(0, 1).text = "Report No. MT-   /F "
    table.cell(0, 2).text = "Page   "
    insert_page_number(table.cell(0, 2)) 

    doc.add_page_break()

    # Abbreviations
    doc.add_paragraph('ABBREVIATIONS / TERMS USED').alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph('The following abbreviations have been used in this Report:')
    abbrs = [
        ("AC", "Air-Conditioning"),
        ("Avg.", "Average"),
        ("(BG)", "(Broad Gauge)"),
        ("(BR)", "(Bogie Rotation in Degrees (o))"),
        ("(DN Line)", "(Down Line Track)"),
        ("(g)", "(Engineering unit of Acceleration)"),
        ("(kg or KG)", "(Kilogram)"),
        ("(KMPH or Kmph)", "(Kilometer per Hour)"),
        ("(KOTA)", "(KOTA)"),
        ("(KPTN)", "(Station Yard Keshorai Patan)"),
        ("(LCR)", "(Long Confirmatory Run)"),
        ("(LHB)", "(Linke-hofmann-Busch)"),
        ("(LM)", "(Lateral Movement)"),
        ("(LRI)", "(Lateral Ride Index)"),
        ("(MEP)", "(Station Yard Mahidpur Road)"),
        ("(MM or mm)", "(Millimeter)"),
        ("(NAD)", "(Nagda Jn.)"),
        ("(NR)", "(Not recorded)"),
        ("(OHE)", "(Over Head Equipment)"),
        ("(PSD)", "(Primary Spring Deflection)"),
        ("(RI)", "(Ride Index)"),
        ("(SSD)", "(Secondary Spring Deflection)"),
        ("(ST)", "(Straight Section)"),
        ("(SVA)", "(Station Yard Suwasra)"),
        ("(SWM)", "(Sawai Madhopur Jn.)"),
        ("(SY)", "(Station Yard)"),
        ("(T or t)", "(Ton or Tonne)"),
        ("(UP Line)", "(Up Line Track)"),
        ("(VRI)", "(Vertical Ride Index)")
    ]
    table = doc.add_table(rows=0, cols=2, style='TableGrid')
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for abbr, full in abbrs:
        row = table.add_row().cells
        row[0].text = abbr
        row[1].text = full

    doc.add_page_break()


def add_hyperlink(paragraph, url, text):
    # This just adds underlined text to simulate a hyperlink
    run = paragraph.add_run(text)
    run.font.underline = True
    return run

def annexure_url(name):
    return f"http://example.com/{name}"  # Placeholder for actual links (not functional in .docx)





def add_test_summary_and_annexures(doc):
    def add_para(text, bold=False, italic=False, size=9, align='left', after=3):
        para = doc.add_paragraph()
        run = para.add_run(text)
        run.bold = bold
        run.italic = italic
        run.font.size = Pt(size)
        para.alignment = getattr(WD_ALIGN_PARAGRAPH, align.upper())
        para.paragraph_format.space_after = Pt(after)
        return para

    add_para("Detailed oscillation trial of LHB 3-Tier Sleeper Non-AC Coach fitted with pneumatic suspension (160 KN capacity) at the secondary stage upto max. test speed of 180kmph as per 3rd report of Standing Criteria Committee over NAD-KOTA-SWM section of WCR.", italic=True, size=9, after=2)

    add_para("OSCILLATION TRIAL OF LHB 3-TIER SLEEPER NON-AC COACH (LWSCNAA) FITTED WITH PNEUMATIC SUSPENSION (160 KN CAPACITY) AT THE SECONDARY STAGE ON FIAT BOGIES UPTO MAXIMUM TEST SPEED OF 180 KMPH AS PER 3RD REPORT OF STANDING CRITERIA COMMITTEE OVER NAGDA – KOTA – SAWAI MADHOPUR (NAD-KOTA-SWM) SECTION OF WEST CENTRAL RAILWAY ON TRACK MAINTAINED AS PER PROVISIONS OF INDIAN RAILWAYS PERMANENT WAY MANUAL, JUNE-2020, CONTAINING TRACK GEOMETRY STANDARDS UNDER PARA 522.", bold=True, size=9, align='justify', after=2)

    p1 = doc.add_paragraph("1.0 INTRODUCTION: As per Speed Certificate & Test Scheme attached at ")
    add_hyperlink(p1, annexure_url("Annexure-1"), "Annexure-1")
    p1.add_run(" & ")
    add_hyperlink(p1, annexure_url("Annexure-4"), "Annexure-4")

    p2 = doc.add_paragraph("2.0 TEST OBJECTIVE: As per Test Scheme attached at ")
    add_hyperlink(p2, annexure_url("Annexure-4"), "Annexure-4")

    p3 = doc.add_paragraph("3.0 DESIGN FEATURES: As per ")
    add_hyperlink(p3, annexure_url("Annexure-5"), "Annexure-5")

    add_para("4.0 TEST PROCEDURE AND ALLIED PARTICULARS:", bold=True, size=9)
    add_para("Oscillation Trials of LHB 3-Tier Sleeper Non-AC Coach (LWSCNAA-217207) were conducted with wear adopted wheel profile over NAD – KOTA – SWM section of West Central Railway, up to the maximum test speed of 180 Kmph.", size=9)

    add_para("List of Documents / Annexures:", bold=True, size=9)
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "S.No"
    hdr_cells[1].text = "Description"
    hdr_cells[2].text = "Annexure"

    annexures = [
        ("Annexure-1", "Speed Certificate"),
        ("Annexure-2", "Joint Safety Certificate"),
        ("Annexure-3", "GM Sanction"),
        ("Annexure-4", "RDSO Test Scheme"),
        ("Annexure-5", "Design & Layout Drawings"),
        ("Annexure-6", "Test Stretch Note"),
        ("Annexure-7", "Loading Certificate"),
        ("Annexure-8", "ON/OFF Load Calculation"),
    ]

    for i, (annexure, desc) in enumerate(annexures, 1):
        row = table.add_row().cells
        row[0].text = str(i)
        row[1].text = desc
        add_hyperlink(row[2].paragraphs[0], annexure_url(annexure), annexure)

    add_para("4.1 Test Train:", bold=True, size=9)
    add_para("Test formation: Test Coach LWSCNAA-217207, Oscillograph Car LWOGCARAC-245587, LRDAC-164727, WAP5-30179 →", size=9)
    add_para("NAD End ————————→ DLI End", align='center', size=8)
    add_para("Direction of Run", align='center', size=8)

    add_para("4.2 Test Section:", bold=True, size=9)
    add_para("NAD-KOTA-SWM section of WCR as per Para 522 of IRPWM.", size=9)

    add_para("4.3 Test Stretch:", bold=True, size=9)
    add_para("Test stretch as per TM&M Directorate Note (Annexure-6).", size=9)
    doc.add_page_break()



def add_manual_table_of_contents(doc):
    def add_line(text, bold=False, size=9, underline=False, space_after=0):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.bold = bold
        run.font.size = Pt(size)
        run.underline = underline
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_after = Pt(space_after)

    # Title
    p_title = doc.add_paragraph("TABLE OF CONTENTS")
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_title = p_title.runs[0]
    run_title.bold = True
    run_title.font.size = Pt(11)

    toc_items = [
        ("ABBREVIATIONS / TERMS USED", 3),
        ("REPORT SUMMARY", 5),
        ("1.0    INTRODUCTION:", 6),
        ("2.0    TEST OBJECTIVE:", 6),
        ("3.0    DESIGN FEATURES:", 6),
        ("4.0    TEST PROCEDURE ALLIED PARTICULARS:", 6),
        ("  4.1    Test Train", 6),
        ("  4.2    Test Section:", 6),
        ("  4.3    Test Stretch:", 6),
        ("  4.4    Test Period:", 6),
        ("  4.5    Test Series & Instrumentation:", 6),
        ("  4.6    Test Speed:", 7),
        ("  4.7    Loading Particulars:", 7),
        ("5.0    CRITERIA FOR ASSESSMENT:", 7),
        ("6.0    DISCUSSION ON TEST RESULTS:", 8),
        ("  6.1    RIDING BEHAVIOUR:", 8),
        ("  6.2    WEDGE TEST:", 9),
        ("  6.3    Buffer/ Coupler Height:", 9),
        ("7.0    RIDING OVER BRIDGE:", 10),
        ("8.0    CONCLUSION:", 10),
        ("9.0    LIST OF DATA SHEETS:", 11),
        ("  9.1    DATA SHEET NO. 1", 11),
        ("  9.2    DATA SHEET NO. 2", 11),
        ("  9.3    DATA SHEET NO. 3", 12),
        ("  9.4    DATA SHEET NO. 4", 13),
        ("  9.5    DATA SHEET NO. 5", 14),
        ("  9.6    DATA SHEET NO. 6", 15),
        ("10.0   GRAPHS OF WEDGE TEST IN LOADED/EMPTY CONDITION:", 16),
        ("  10.1   Graph-1 (Bouncing in Loaded Condition)", 16),
        ("  10.2   Graph-2 (Pitching in Loaded Condition)", 16),
        ("  10.3   Graph-3 (Rolling in Loaded Condition)", 16),
        ("  10.4   Graph-4 (Bouncing in Empty Condition)", 17),
        ("  10.5   Graph-5 (Pitching in Empty Condition)", 17),
        ("  10.6   Graph-6 (Rolling in Empty Condition)", 17),
        ("11.0   LIST OF ANNEXURES", 18),
        ("  11.1   ANNEXURE 1 (Speed Certificate)", 18),
        ("  11.2   ANNEXURE 2 (Joint Safety Certificate)", 19),
        ("  11.3   ANNEXURE 3 (GM Sanction)", 20),
        ("  11.4   ANNEXURE 4 (RDSO Test Scheme)", 21),
        ("  11.5   ANNEXURE 5 (Design Data & Layout Drawing)", 22),
        ("  11.6   ANNEXURE 6 (Test stretch)", 23),
        ("  11.7   ANNEXURE 7 (Loading Certificate)", 24),
        ("  11.8   ANNEXURE 8 (Calc. of ON/OFF Loading)", 25),
        ("12.0   CREDITS:", 26)
    ]

    for title, page in toc_items:
        add_line(f"{title.ljust(70, '.')} {page}", bold="." not in title.strip(), size=9)

    doc.add_page_break()

def add_report_summary_page(doc, obj):
    

    # Heading (Hindi + English)
    p1 = doc.add_paragraph()
    run_hindi = p1.add_run("fjiksVZ lkjka’k")  # Hindi: रिपोर्ट सारांश
    run_hindi.bold = True
    run_hindi.font.size = Pt(14)
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p2 = doc.add_paragraph("REPORT SUMMARY")
    run_eng = p2.runs[0]
    run_eng.bold = True
    run_eng.font.size = Pt(12)
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Table
    table = doc.add_table(rows=14, cols=3)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    col_widths = [Inches(0.5), Inches(2.5), Inches(4.5)]

    for row in table.rows:
        for i, cell in enumerate(row.cells):
            cell.width = col_widths[i]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            for para in cell.paragraphs:
                para.paragraph_format.space_after = Pt(2)
                para.paragraph_format.space_before = Pt(2)

    def set_cell(row, col, text, bold=False, size=10):
        cell = table.cell(row, col)
        para = cell.paragraphs[0]
        run = para.add_run(text)
        run.font.size = Pt(size)
        run.bold = bold
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    set_cell(0, 0, "1", True)
    set_cell(0, 1, "Report Number", True)
    set_cell(0, 2, f"RDSO/2024/TG/MT-MT-{obj['mt']}/F, Rev – 0, Amendment –NIL Dated: {obj['Datedosc']}")

    set_cell(1, 0, "2", True)
    set_cell(1, 1, "Title", True)
    set_cell(1, 2, obj['titlename'])

    set_cell(2, 0, "3", True)
    set_cell(2, 1, "File reference", True)
    set_cell(2, 2, f"RM2/C/{obj['fileref']}")

    set_cell(3, 0, "4", True)
    set_cell(3, 1, "Trial conducted by", True)
    set_cell(3, 2, f"Unit OT-{obj['mt']}")

    set_cell(4, 0, "5", True)
    set_cell(4, 1, "Nature of trials", True)
    set_cell(4, 2, "Oscillation Trials")

    set_cell(5, 0, "6", True)
    set_cell(5, 1, "Test Site", True)
    set_cell(5, 2, f"{obj['testsection']} section of {obj['zone']} Railway")

    set_cell(6, 0, "7", True)
    set_cell(6, 1, "Test period", True)
    set_cell(6, 2, f"{obj['testdatefrom']} to {obj['testdateto']}")

    set_cell(7, 0, "8", True)
    set_cell(7, 1, "Expenditure", True)
    set_cell(7, 2, f"Rs. {obj['expenditure']}/-(Approx.)")

    set_cell(8, 0, "9", True)
    set_cell(8, 1, "Sponsor Directorate", True)
    set_cell(8, 2, "Carriage Directorate")

    set_cell(9, 0, "10", True)
    set_cell(9, 1, "Test Vehicle", True)
    set_cell(9, 2, obj['testvechile'])

    set_cell(10, 0, "11", True)
    set_cell(10, 1, "Design features", True)
    set_cell(10, 2, "As per Annexure-5")

    set_cell(11, 0, "12", True)
    set_cell(11, 1, "Test objective", True)
    set_cell(11, 2, f"To assess the speed potential, riding quality & stability of coach up to maximum test speed of {obj['trialspeed']} Kmph over {obj['testsection']} section of {obj['zone']} Railway on track maintained as per provision of Indian railway permanent way manual June-2020, containing track geometry standard under para 522")

    set_cell(12, 0, "13", True)
    set_cell(12, 1, "Result", True)

    # Merge Result cell for description
    result_cell = table.cell(12, 2)
    result_cell.merge(table.cell(13, 2))
    para = result_cell.paragraphs[0]
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT

    result_text = (
    f"The prototype {obj['testvechile']} exhibited riding and stability characteristics within limits as follows:\n\n"
    + "Series".ljust(35) + "     Up to maximum speed\n"
    + "Loaded Inflated Series\n"
    + "Loaded Deflated Series\n"
    + "Empty Inflated Series\n"
    + "Empty Deflated Series\n\n"
    + "The assessment of the riding and stability characteristics of the test coach is based on the criterion given in the "
    + "“Third Report of Standing Criteria Committee Rev-1” with latest minutes issued."
)

    para.add_run(result_text).font.size = Pt(9)
    doc.add_page_break()


def add_riding_behaviour_page(doc):
    from docx.shared import Mm
    from docx.oxml.ns import nsdecls
    from docx.oxml import parse_xml

    def set_cell(cell, text, bold=False, align=None, font_size=9):
        cell.text = str(text) if text is not None else ""
        p = cell.paragraphs[0]
        run = p.runs[0] if p.runs else p.add_run()
        run.font.bold = bold
        run.font.size = Pt(font_size)
        if align:
            p.alignment = align

    def set_vertical_cell(cell, text, bold=False, align=None, font_size=9):
        cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:textDirection {nsdecls("w")} w:val="btLr"/>'))
        cell._element.getparent().getparent().attrib.update({'height': str(8000)})
        cell.text = str(text) if text is not None else ""
        p = cell.paragraphs[0]
        run = p.runs[0] if p.runs else p.add_run()
        run.font.bold = bold
        run.font.size = Pt(font_size)
        if align:
            p.alignment = align

    # Set up A4 page
    section = doc.sections[-1]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Mm(12)
    section.right_margin = Mm(12)
    section.top_margin = Mm(0)
    section.bottom_margin = Mm(0)

    # Headings
    doc.add_paragraph('6.0 DISCUSSION ON TEST RESULTS:', style='Heading 1')
    doc.add_paragraph('6.1 RIDING BEHAVIOUR:', style='Heading 2')
    doc.add_paragraph('Empty and Loaded series in Inflated Secondary Spring condition:')
    doc.add_paragraph('(A)LOADED SERIES')

    def create_riding_table(title):
        table = doc.add_table(rows=18, cols=7)
        table.style = 'Table Grid'

        table.columns[0].width = Mm(45)
        table.columns[1].width = Mm(40)
        table.columns[2].width = Mm(20)
        table.columns[3].width = Mm(15)
        table.columns[4].width = Mm(75)
        table.columns[5].width = Mm(15)
        table.columns[6].width = Mm(75)

        table.rows[0]._element.attrib.update({'height': str(2000)})
        table.rows[3]._element.attrib.update({'height': str(8000)})

        set_cell(table.rows[0].cells[0].merge(table.rows[0].cells[6]), "MAXIMUM VALUES DETAILED RUN IN EMPTY AND LOADED CONDITION", True, WD_ALIGN_PARAGRAPH.CENTER, 10)

        param_cell = table.cell(1, 0).merge(table.cell(3, 1))
        set_cell(param_cell, "Parameters", True, WD_ALIGN_PARAGRAPH.CENTER)

        limit_cell = table.cell(1, 2).merge(table.cell(3, 2))
        set_vertical_cell(limit_cell, "Limit Values", True, WD_ALIGN_PARAGRAPH.CENTER, 9)

        series_labels = {
            "loaded": ["LOADED INFLATED (SERIES-1)", "LOADED DEFLATED (SERIES-2)"],
            "empty": ["EMPTY INFLATED (SERIES-3)", "EMPTY DEFLATED (SERIES-4)"]
        }
        if "loaded" in title.lower():
            left_series, right_series = series_labels["loaded"]
        else:
            left_series, right_series = series_labels["empty"]

        set_cell(table.cell(1, 3).merge(table.cell(1, 4)), left_series, True, WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(table.cell(1, 5).merge(table.cell(1, 6)), right_series, True, WD_ALIGN_PARAGRAPH.CENTER)

        set_cell(table.cell(2, 3).merge(table.cell(2, 4)), "Coach No.", True, WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(table.cell(2, 5).merge(table.cell(2, 6)), "Coach No.", True, WD_ALIGN_PARAGRAPH.CENTER)

        set_vertical_cell(table.cell(3, 3), "Value", True, WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(table.cell(3, 4), "Location (Speed)", True, WD_ALIGN_PARAGRAPH.CENTER)
        set_vertical_cell(table.cell(3, 5), "Value", True, WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(table.cell(3, 6), "Location (Speed)", True, WD_ALIGN_PARAGRAPH.CENTER)

        data = [
            ("Vertical Riding", "Max \"g\"", "0.35", "", "", "", ""),
            ("Vertical Riding", "Avg. RI", "3.5", "", "", "", ""),
            ("Lateral Riding", "Max \"g\"", "0.35", "", "", "", ""),
            ("Lateral Riding", "Avg. RI", "3.5", "", "", "", ""),
            ("Max Primary Spring Deflection", "On Loading", "", "", "", "", ""),
            ("", "mm", "-", "", "", "", ""),
            ("", "%", "-", "", "", "", ""),
            ("", "Off loading", "", "", "", "", ""),
            ("", "mm", "-", "", "", "", ""),
            ("", "%", "-", "", "", "", ""),
            ("Max Secondary Spring Deflection", "On Loading (In mm)", "-", "", "", "", ""),
            ("", "Off loading (in mm)", "-", "", "", "", ""),
            ("Bogie Rotation", "In degree", "-", "", "", "", ""),
            ("Lateral Movement", "In mm", "-", "", "", "", ""),
        ]

        row = 4
        for idx, (param, subparam, lim, e_val, e_loc, l_val, l_loc) in enumerate(data):
            tr = table.row_cells(row + idx)
            if param:
                set_cell(tr[0], param)
            set_cell(tr[1], subparam)
            set_cell(tr[2], lim)
            set_cell(tr[3], e_val)
            set_cell(tr[4], e_loc)
            set_cell(tr[5], l_val)
            set_cell(tr[6], l_loc)

        merge_pairs = [
            (4, 5), (6, 7), (8, 9), (10, 11),
            (4, 6), (9, 15), (4, 7), (8, 10)
        ]
        for start, end in merge_pairs:
            try:
                table.cell(start, 0).merge(table.cell(end, 0))
            except:
                pass

        return table

    create_riding_table("(A)LOADED SERIES")
    doc.add_paragraph('')
    doc.add_paragraph('(B)EMPTY SERIES')
    create_riding_table("(B)EMPTY SERIES")
    doc.add_paragraph('Refer Data Sheet No. 1')

    doc.add_page_break()

def add_test_period_page(doc, context, images, image_names):
    from PIL import Image
    import io

    def mm_to_twips(mm):
        return int(mm * 56.7)

    def set_column_width_mm(cell, width_mm):
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        tcW = OxmlElement('w:tcW')
        tcW.set(qn('w:type'), 'dxa')
        tcW.set(qn('w:w'), str(mm_to_twips(width_mm)))
        tcPr.append(tcW)

    def resize_image_for_docx(img_data, max_width_cm, max_height_cm):
        max_width_px = int(max_width_cm * 37.8)
        max_height_px = int(max_height_cm * 37.8)
        image = Image.open(io.BytesIO(img_data))
        image.thumbnail((max_width_px, max_height_px))
        output_stream = io.BytesIO()
        image.save(output_stream, format='PNG')
        output_stream.seek(0)
        return output_stream

    
    doc.add_heading('4.4 Test Period:', level=1)

    # --- Extract fields ---
    from datetime import datetime
    start_date_raw = context.get('start_date')
    end_date_raw = context.get('end_date')
    day_or_night = context.get('day_or_night') or '_______'
    weather = context.get('weather') or '_______'

    try:
        start_date = datetime.strptime(start_date_raw, '%Y-%m-%d').strftime('%d-%m-%Y') if start_date_raw else '_______'
    except (ValueError, TypeError):
        start_date = '_______'

    try:
        end_date = datetime.strptime(end_date_raw, '%Y-%m-%d').strftime('%d-%m-%Y') if end_date_raw else '_______'
    except (ValueError, TypeError):
        end_date = '_______'

    # --- Main Paragraph ---
    para = doc.add_paragraph()
    para.add_run("Test period was from ")
    para.add_run(start_date)
    para.add_run(" to ")
    para.add_run(end_date)
    para.add_run(". The trials were conducted during ")
    para.add_run(day_or_night)
    para.add_run(" time. The weather was ")
    para.add_run(weather)
    para.add_run(" during the trial period.")

    doc.add_heading('4.5 Test Series & Instrumentation:', level=1)
    doc.add_paragraph("The trials were conducted as per following series mentioned in Para 4.0 of Test Scheme (Annexure-4)")

    # --- Series Table ---
    series_table = doc.add_table(rows=4, cols=5)
    series_table.style = 'Table Grid'
    headers = ['Test Series', 'Loading\ncondition', 'Stock name', 'Secondary\nSuspension', 'Max. Pay load\n(t)']
    series_data = [
        ['2nd', 'Empty inflated', 'LWSCNAA', '160kN', 'Empty'],
        ['4th', 'Loaded inflated', 'LWSCNAA', '160kN', '20.57'],
        ['6th', 'Loaded inflated', 'LWSCNAA', '160kN', '6.4']
    ]

    for i, text in enumerate(headers):
        cell = series_table.rows[0].cells[i]
        cell.text = text
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    for idx, row_data in enumerate(series_data):
        row = series_table.rows[idx + 1].cells
        for col, text in enumerate(row_data):
            row[col].text = text
            row[col].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # --- Note Paragraph ---
    note = doc.add_paragraph()
    note.add_run("Note: ").bold = True
    note.add_run("If the results are satisfactory in series 4").font.superscript = None
    note.add_run("th").font.superscript = True
    note.add_run(" no need to conduct trials of 6").font.superscript = None
    note.add_run("th").font.superscript = True
    note.add_run(" series, else, trials as per series 6").font.superscript = None
    note.add_run("th").font.superscript = True
    note.add_run(" shall also be conducted.")

    # --- Image Table ---
    doc.add_paragraph()
    img_table = doc.add_table(rows=1, cols=4)
    img_table.style = 'Table Grid'
    img_width_cm = 5
    img_height_cm = 4

    for idx in range(4):
        img_cell = img_table.cell(0, idx)
        set_column_width_mm(img_cell, img_width_cm * 10)
        if idx < len(images) and images[idx]:
            try:
                resized = resize_image_for_docx(images[idx], img_width_cm, img_height_cm)
                run = img_cell.paragraphs[0].add_run()
                run.add_picture(resized, width=Cm(img_width_cm), height=Cm(img_height_cm))
            except Exception:
                img_cell.text = "Invalid Image"
        else:
            img_cell.text = "No Image"

    # --- Caption Table ---
    doc.add_paragraph()
    cap_table = doc.add_table(rows=1, cols=4)
    cap_table.style = 'Table Grid'
    for idx in range(4):
        cell = cap_table.cell(0, idx)
        set_column_width_mm(cell, img_width_cm * 15)
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        caption = image_names[idx] if idx < len(image_names) and image_names[idx] else f"Figure {idx + 1}"
        run = para.add_run(caption)
        run.font.size = Pt(9)
        run.bold = True

    # --- Instrumentation Table ---
    doc.add_paragraph("The details of Instrumentation set-up are given below. All channels were recorded with a sampling rate of 100Hz.The test has been carried out under tare and loaded conditions as per Para 4.0 of Test Scheme (Annexure-4)")
    inst_table = doc.add_table(rows=7, cols=3)
    inst_table.style = 'Table Grid'
    headers = ['S.No.', 'Description of Parameter measured', 'Transducers Used']
    widths = [20, 90, 80]
    data = [
        ['1', 'Vertical & Lateral acceleration at floor level\nin coach above trailing bogie center pivot', 'Accelerometer\n(±4g mems type)'],
        ['2', 'Primary spring deflection', 'Optical Displacement Sensor\n(±100 mm)'],
        ['3', 'Secondary spring deflection', ''],
        ['4', 'Coach Body Lateral Displacement/Bolster\nSwing', ''],
        ['5', 'Bogie Rotation', ''],
        ['6', 'Speed', 'Optical Speed Sensor (50-\n2000mm)\n\nGPS (5Hz)']
    ]

    for i, text in enumerate(headers):
        cell = inst_table.rows[0].cells[i]
        cell.text = text
        set_column_width_mm(cell, widths[i])
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i, row_data in enumerate(data):
        row = inst_table.rows[i + 1].cells
        for j in range(3):
            val = row_data[j] if j < len(row_data) else ''
            row[j].text = val
            set_column_width_mm(row[j], widths[j])
            row[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Merge transducer cells
    merged = inst_table.cell(2, 2)
    for r in range(3, 6):
        merged.merge(inst_table.cell(r, 2))
    merged.text = "Optical Displacement Sensor\n(±100 mm)"
    merged.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Final paragraph
    doc.add_paragraph("The data from the sensors was acquired on Data Acquisition System based on Lab VIEW platform provided by M/s Nexus. The acquired primary & secondary spring data were filtered during processing using High pass filter of 0.4 Hz and acceleration are processed with Band pass filter of 0.4 to 10 Hz. The method used for evaluation of Ride Index was as per 3rd report of standing criteria committee with latest revision/amendment.")
    doc.add_page_break()


def set_cell(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT, font_size=10):
    paragraph = cell.paragraphs[0]
    run = paragraph.add_run(text)
    run.bold = bold
    run.font.size = Pt(font_size)
    paragraph.alignment = align

def set_vertical_cell(cell, text, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, font_size=10):
    set_cell(cell, text, bold, align, font_size)
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    text_direction = OxmlElement('w:textDirection')
    text_direction.set(qn('w:val'), 'btLr')  # Bottom to Top, Left to Right
    tcPr.append(text_direction)


def add_wedge_test_page(doc, test_vehicle):
    # ✅ Page Break before section
    

    # ✅ Set margins
    section = doc.sections[-1]
    section.top_margin = Mm(10)
    section.bottom_margin = Mm(10)
    section.left_margin = Mm(12)
    section.right_margin = Mm(12)

    # 1️⃣ Heading (C)
    heading = doc.add_paragraph()
    run = heading.add_run("(C) Long Confirmatory run")
    run.bold = True
    run.font.size = Pt(14)
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # 2️⃣ Table - Max Values Confirmatory Run
    table = doc.add_table(rows=8, cols=11)
    table.style = 'Table Grid'
    for i, width in enumerate([18, 10, 13, 13, 13, 13, 13, 13, 13, 13, 10]):
        table.columns[i].width = Mm(width)

    row0 = table.rows[0].cells
    row0[0].merge(row0[9])
    set_cell(row0[0], "Maximum Values recorded during long Confirmatory Run", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(row0[10], "Table-2", True, WD_ALIGN_PARAGRAPH.CENTER)

    series_cell = table.cell(1, 0).merge(table.cell(3, 0))
    set_cell(series_cell, "Series", True, WD_ALIGN_PARAGRAPH.CENTER)
    speed_cell = table.cell(1, 1).merge(table.cell(3, 1))
    set_vertical_cell(speed_cell, "Speed \n(in kmph)", True, WD_ALIGN_PARAGRAPH.CENTER)

    row1 = table.rows[1].cells
    row1[2].merge(row1[5])
    set_cell(row1[2], "After application of 99.85 & 0.15 percentile statistical correction", True, WD_ALIGN_PARAGRAPH.CENTER)
    row1[6].merge(row1[9])
    set_cell(row1[6], "Without application of 99.85 & 0.15 percentile statistical correction", True, WD_ALIGN_PARAGRAPH.CENTER)
    table.cell(1, 10).merge(table.cell(3, 10))
    set_cell(table.cell(1, 10), "Refer Data Sheet", True, WD_ALIGN_PARAGRAPH.CENTER)

    row2 = table.rows[2].cells
    headers = ["Vertical Riding", "Lateral Riding", "Vertical Riding", "Lateral Riding"]
    cols = [2, 4, 6, 8]
    for header, col in zip(headers, cols):
        row2[col].merge(row2[col + 1])
        set_cell(row2[col], header, True, WD_ALIGN_PARAGRAPH.CENTER)

    row3 = table.rows[3].cells
    for col in range(2, 10):
        set_cell(row3[col], "Max. 'g'" if col % 2 == 0 else "avg RI", True, WD_ALIGN_PARAGRAPH.CENTER)

    data_rows = [
        ["Loaded Inflated", "", '', '', '', '', '', '', '', '', "2"],
        ["Loaded deflated", "", '', '', '', '', '', '', '', '', "3"],
        ["Empty Inflated", "", '', '', '', '', '', '', '', '', "4"],
        ["Empty deflated", "", '', '', '', '', '', '', '', '', "5"],
    ]

    for i, row_data in enumerate(data_rows):
        row = table.rows[i + 4]
        for j, val in enumerate(row_data):
            set_cell(row.cells[j], val, False, WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph()

    # 3️⃣ Section Title
    heading = doc.add_paragraph()
    run = heading.add_run("6.2 WEDGE TEST")
    run.bold = True
    run.font.size = Pt(14)
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT

    doc.add_paragraph(
        f"Wedge test was conducted to calculate the Natural Frequency of suspension in Bouncing, Pitching and Rolling modes. "
        f"All variants of {test_vehicle} were allowed to climb over 18 mm high wedge, one by one. The wheels were "
        f"dropped from the wedge and coach is allowed to oscillate freely till it came to halt. The oscillations were recorded. "
        f"Natural frequencies in various modes and calculated damping factor are given below:\n\n"
        f"Taking the actual values of X1 and X2 from the wedge test acceleration traces, the damping factor can be calculated."
    )

    doc.add_paragraph()

    # 4️⃣ Insert Image
    image1_path = "/Users/ayushraj/freshdjango/static/images/oscillation_graph.png"
    image_table = doc.add_table(rows=1, cols=1)
    image_table.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if os.path.exists(image1_path):
        image_table.cell(0, 0).paragraphs[0].add_run().add_picture(image1_path, width=Mm(100))
    else:
        image_table.cell(0, 0).text = "Oscillation image not found."

    doc.add_paragraph()

    # 5️⃣ Frequency & Damping Table
    table = doc.add_table(rows=9, cols=7)
    table.style = 'Table Grid'
    for i in range(7):
        table.columns[i].width = Mm(28)

    row0 = table.rows[0].cells
    set_cell(row0[0], "Test series", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(row0[1], "Condition", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(row0[2], "Mode", True, WD_ALIGN_PARAGRAPH.CENTER)
    row0[3].merge(row0[6])
    set_cell(row0[3], "Natural Frequency of Prototype coach in Hz and Damping Factor", True, WD_ALIGN_PARAGRAPH.CENTER)

    row1 = table.rows[1].cells
    row1[3].merge(row1[4])
    set_cell(row1[3], "Frequency (Hz)", True, WD_ALIGN_PARAGRAPH.CENTER)
    row1[5].merge(row1[6])
    set_cell(row1[5], "Damping Factor", True, WD_ALIGN_PARAGRAPH.CENTER)

    row2 = table.rows[2].cells
    set_cell(row2[3], "Design Value", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(row2[4], "Experimental Value", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(row2[5], "Design Value", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(row2[6], "Experimental Value", True, WD_ALIGN_PARAGRAPH.CENTER)

    table.cell(0, 0).merge(table.cell(2, 0))
    table.cell(0, 1).merge(table.cell(2, 1))
    table.cell(0, 2).merge(table.cell(2, 2))

    set_cell(table.cell(3, 0).merge(table.cell(5, 0)), "Series 1 & 2", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(table.cell(3, 1).merge(table.cell(5, 1)), "Loaded Inflated", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(table.cell(6, 0).merge(table.cell(8, 0)), "Series 3 & 4", True, WD_ALIGN_PARAGRAPH.CENTER)
    set_cell(table.cell(6, 1).merge(table.cell(8, 1)), "Empty Inflated", True, WD_ALIGN_PARAGRAPH.CENTER)

    modes = ["Bouncing", "Pitching", "Rolling"]
    for i in range(3):
        set_cell(table.cell(3 + i, 2), modes[i], False, WD_ALIGN_PARAGRAPH.CENTER)
        set_cell(table.cell(6 + i, 2), modes[i], False, WD_ALIGN_PARAGRAPH.CENTER)

    doc.add_paragraph('Note: The Graph of Wedge Test shown in Graphs-(1–6)')

    doc.add_page_break()

def add_speed_test_page(doc, images):
    doc.add_paragraph().add_run().add_break()  # Page break if needed

    # Title paragraph
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    title_run = title.add_run(
        "Detailed oscillation trial of LHB 3-Tier Sleeper Non-AC Coach fitted with pneumatic suspension "
        "(160 kN capacity) at the secondary stage upto max. test speed of 180kmph as per 3rd report of "
        "Standing Criteria Committee over NAD-KOTA-SWM section of WCR.")
    title_run.bold = True
    title_run.font.size = Pt(7)

    # Brown horizontal line
    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '24')  # Thickness
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), '8B4513')  # Brown
    pBdr.append(bottom)
    pPr.append(pBdr)

    # 4.6 Test Speed
    doc.add_paragraph().add_run("4.6    Test Speed:").bold = True
    doc.add_paragraph("The trial was conducted as per the Test Scheme(Annexure-4)")

    # 4.7 Loading Particulars
    doc.add_paragraph().add_run("4.7    Loading Particulars:").bold = True
    doc.add_paragraph("Loading Certificate is attached at Annexure-7")

    # Add side-by-side images
    if images:
        table = doc.add_table(rows=1, cols=2)
        table.autofit = False
        for idx, img in enumerate(images):
            if img:
                cell = table.cell(0, idx)
                p = cell.paragraphs[0]
                run = p.add_run()
                run.add_picture(img, width=Inches(3))

    # Caption
    fig_caption = doc.add_paragraph()
    fig_caption.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fig_caption.add_run("Fig.(5) Loading of test vehicle").italic = True

    # 5.0 CRITERIA FOR ASSESSMENT
    doc.add_paragraph().add_run("5.0    CRITERIA FOR ASSESSMENT:").bold = True
    doc.add_paragraph(
        "Oscillation trials shall be carried out as per Standard criteria for assessment of Stability of Rolling Stock "
        "Carriage on Indian Railway laid down by Standing Criteria Committee (3rd report) along with latest amendment, "
        "for evolving riding quality and speed potential of test coach under empty and loaded conditions, Indian Railways. "
        "Criteria for assessment for stability/riding is as under:"
    )

    criteria = [
        "Ride Index shall not be greater than 3.5; as given in 3rd Report of Standing Criteria Committee for acceptance of vehicle.",
        "The values of acceleration recorded, as near as possible to the bogie pivot, shall be limited to 0.30g both in vertical and lateral directions. A peak value up to 0.35g may be permitted, if the records do not indicate a resonant tendency in the region of peak value.",
        "A general indication of stable running characteristics of the carriage as evidenced by the movement of the bogie on straight and curved track, and by the accelerometer readings and instantaneous wheel load variations/spring deflections."
    ]
    for idx, point in enumerate(criteria, 1):
        doc.add_paragraph(f"({idx})    {point}")
    doc.add_page_break()

def add_conclusion_page(doc, test_vehicle):
    def add_bold_black_heading(text, level):
        heading = doc.add_heading(text, level)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in heading.runs:
            run.bold = True
            run.font.color.rgb = RGBColor(0, 0, 0)
            run.font.size = Pt(13)

    # --- 6.2 Buffer/Coupler Height Section ---
    add_bold_black_heading('6.2 Buffer/Coupler Height:', 1)
    doc.add_paragraph('Buffer height of test coach was measured at trailing end from rail level as per details given below:')

    # Create buffer/coupler height table
    table = doc.add_table(rows=3, cols=4)
    table.style = 'Table Grid'

    headers = ['Series', 'Condition', 'Buffer/Coupler Height', 'Location']
    header_cells = table.rows[0].cells
    for i, text in enumerate(headers):
        cell = header_cells[i]
        para = cell.paragraphs[0]
        para.clear()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run(text)
        run.bold = True

    # Data rows
    data = [
        ['2nd', 'Empty inflated', '1100 mm', 'KPTN Station'],
        ['4th', 'Loaded inflated', '1090 mm', 'MEP Station']
    ]
    for i, row_data in enumerate(data):
        cells = table.rows[i + 1].cells
        for j, value in enumerate(row_data):
            para = cells[j].paragraphs[0]
            para.clear()
            para.add_run(value)
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # --- 7.0 RIDING OVER BRIDGE Section ---
    add_bold_black_heading('7.0 RIDING OVER BRIDGE:', 1)
    bridge_para = doc.add_paragraph()
    bridge_para.add_run(
        "No Resonance tendency was observed on any instrumented variant coach in Empty and loaded with inflated and "
        "deflated condition, while passing over the bridges and other hard spots like culvert, level crossing, "
        "Points and Crossings etc. during the trial."
    )

    doc.add_paragraph()

    # --- 8.0 CONCLUSION Section ---
    add_bold_black_heading('8.0 CONCLUSION:', 1)
    intro_para = doc.add_paragraph()
    intro_para.add_run(
        f"The prototype {test_vehicle} exhibited riding and stability characteristics within limits as follows:"
    )

    # Conclusion table
    table = doc.add_table(rows=5, cols=2)
    table.style = 'Table Grid'

    # Set headers with light blue background
    table.cell(0, 0).text = ""
    table.cell(0, 1).text = ""
    headers = ["Series", "Up to maximum speed"]
    for i, text in enumerate(headers):
        cell = table.cell(0, i)
        para = cell.paragraphs[0]
        para.clear()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run(text)
        run.bold = True

        # Light blue background
        shading_elm = parse_xml(r'<w:shd {} w:fill="E6EEF7"/>'.format(
            'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        ))
        cell._tc.get_or_add_tcPr().append(shading_elm)

    # Table rows
    series_data = [
        "Loaded Inflated Series",
        "Loaded Deflated Series",
        "Empty Inflated Series",
        "Empty Deflated Series"
    ]
    for i, series in enumerate(series_data, start=1):
        table.cell(i, 0).text = series
        table.cell(i, 0).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
        table.cell(i, 1).text = ""
        table.cell(i, 1).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()

    # Assessment paragraph
    assessment = doc.add_paragraph()
    assessment.add_run(
        'The assessment of the riding and stability characteristics of the test coach is based on the criteria given in the '
        '"Third Report of Standing Criteria Committee Rev-1" with latest minutes issued.'
    )

    doc.add_page_break()

def add_wedge_graphs_page(doc, image_dict):
    """Adds section 10.0 graphs (Bouncing, Pitching, Rolling) to a single page."""
    doc.add_paragraph().add_run().add_break()  # Page break before the section

    # --- 10.0 Heading ---
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run("10.0 GRAPHS OF WEDGE TEST IN LOADED/EMPTY CONDITION:")
    run.bold = True
    run.font.size = Pt(13)

    # Helper to insert a labeled graph section
    def insert_graph(label, image_key):
        doc.add_paragraph().add_run(label).bold = True

        if image_key in image_dict and image_dict[image_key]:
            try:
                doc.add_picture(image_dict[image_key], width=Inches(5.5))
            except Exception:
                doc.add_paragraph("[Error loading image]")
        else:
            doc.add_paragraph("[No image provided]")

    # --- Graphs 10.1 to 10.3 ---
    insert_graph("10.1 Graph-1 (Bouncing in Loaded Condition)", "wedge_graph1")
    doc.add_paragraph()
    insert_graph("10.2 Graph-2 (Pitching in Loaded Condition)", "wedge_graph2")
    doc.add_paragraph()
    insert_graph("10.3 Graph-3 (Rolling in Loaded Condition)", "wedge_graph3")

    doc.add_paragraph().add_run().add_break()  # Page break after the section

def add_wedge_graphs_page_2(doc, wedge_images):
    doc.add_page_break()
    doc.add_paragraph("10.0 GRAPHS OF WEDGE TEST IN LOADED/EMPTY CONDITION:", style='Heading 1')

    # Graph 4
    doc.add_paragraph("10.4 Graph-4 (Bouncing in Empty Condition)", style='Heading 2')
    if 'wedge_graph4' in wedge_images:
        run = doc.add_paragraph().add_run()
        run.add_picture(wedge_images['wedge_graph4'], width=Inches(5.5))
    doc.add_paragraph()

    # Graph 5
    doc.add_paragraph("10.5 Graph-5 (Pitching in Empty Condition)", style='Heading 2')
    if 'wedge_graph5' in wedge_images:
        run = doc.add_paragraph().add_run()
        run.add_picture(wedge_images['wedge_graph5'], width=Inches(5.5))
    doc.add_paragraph()

    # Graph 6
    doc.add_paragraph("10.6 Graph-6 (Rolling in Empty Condition)", style='Heading 2')
    if 'wedge_graph6' in wedge_images:
        run = doc.add_paragraph().add_run()
        run.add_picture(wedge_images['wedge_graph6'], width=Inches(5.5))

    doc.add_page_break()



def add_annexure_pages(doc, annexure_images):
    

    # --- 11.0 LIST OF ANNEXURES ---
    doc.add_paragraph("11.0 LIST OF ANNEXURES", style='Heading 1')

    # --- 11.1 Speed Certificate ---
    doc.add_paragraph("11.1 ANNEXURE 1 (Speed Certificate)", style='Heading 2')
    
    if 'annexure_speed_certificate' in annexure_images:
        run = doc.add_paragraph().add_run()
        run.add_picture(annexure_images['annexure_speed_certificate'], width=Inches(6))
        doc.add_page_break()

    # --- 11.2 Joint Safety Certificate ---
    doc.add_paragraph("11.2 ANNEXURE 2 (Joint Safety Certificate)", style='Heading 2')
    if 'annexure_joint_safety' in annexure_images:
        run = doc.add_paragraph().add_run()
        run.add_picture(annexure_images['annexure_joint_safety'], width=Inches(6))

    # --- 11.3 to 11.8: Remaining Annexures with Page Breaks ---
    annexure_map = {
        'annexure_gm_sanction': "11.3 ANNEXURE 3 (GM Sanction)",
        'annexure_test_scheme': "11.4 ANNEXURE 4 (RDSO Test Scheme)",
        'annexure_design_data': "11.5 ANNEXURE 5 (Design Data & its Layout Drawing)",
        'annexure_test_stretch': "11.6 ANNEXURE 6 (Test Stretch)",
        'annexure_loading_certificate': "11.7 ANNEXURE 7 (Loading Certificate)",
        'annexure_on_off_loading': "11.8 ANNEXURE 8 (Calculation of Percentage ON and OFF Loading by Carriage Dte.)"
    }

    for key, title in annexure_map.items():
        doc.add_page_break()
        doc.add_paragraph(title, style='Heading 2')
        if key in annexure_images:
            run = doc.add_paragraph().add_run()
            run.add_picture(annexure_images[key], width=Inches(6))

def add_credits_page(doc, unit_name):
    doc.add_page_break()

    # 12.0 Heading
    p = doc.add_paragraph()
    run = p.add_run("12.0 CREDITS:")
    run.bold = True
    run.font.size = Pt(12)
    
    # Description line
    para = doc.add_paragraph()
    para.add_run(
        f"This report is based on the trials conducted by the team of {unit_name} under guidance "
        f"of Shri <name of controlling officers> and the following staffs:"
    )

    # Table with 9 rows (1 header + 8 data)
    table = doc.add_table(rows=9, cols=3)
    table.style = 'Table Grid'

    widths = [Inches(1), Inches(3), Inches(2.5)]
    for i, width in enumerate(widths):
        for row in table.rows:
            row.cells[i].width = width

    headers = ["Sl. No.", "Team Members", "Designation"]
    for i, text in enumerate(headers):
        cell = table.cell(0, i)
        para = cell.paragraphs[0]
        run = para.add_run(text)
        run.bold = True
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for i in range(1, 9):
        table.cell(i, 0).text = str(i)
        table.cell(i, 0).paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph()
    doc.add_paragraph(
        f"And other artisan staff of  {unit_name} of Testing Directorate."
    )

    doc.add_page_break()

def _create_table_1(doc, sections_data_t1,coach_no):
    header_rows = 5
    section_title_rows = len(sections_data_t1)
    data_rows_count = sum(len(s.get('data', [])) for s in sections_data_t1)
    max_value_row = 1 if data_rows_count > 0 else 0
    n_rows = header_rows + section_title_rows + data_rows_count + max_value_row
    n_cols = 18
    table = doc.add_table(rows=n_rows, cols=n_cols)
    table.style = 'Table Grid'
    table.columns[0].width = Inches(0.7)
    for i in range(1, n_cols):
        table.columns[i].width = Inches(0.55)

    def format_cell(cell, text, bold=False, align_center=True, font_size=6):
        cell.text = text
        p = cell.paragraphs[0]
        if align_center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        for run in p.runs:
            run.font.size = Pt(font_size)
            run.font.name = 'Arial'
            run.bold = bold

    def format_cell_vertical(cell, text, bold=False, font_size=6):
        format_cell(cell, text, bold, True, font_size)
        tc = cell._element
        tcPr = tc.get_or_add_tcPr()
        textDirection = OxmlElement('w:textDirection')
        textDirection.set(qn('w:val'), 'btLr')
        tcPr.append(textDirection)

    table.cell(0, 0).merge(table.cell(0, n_cols - 1))
    format_cell(table.cell(0, 0), "DETAILED RUN IN INFLATED AIR SPRINGS CONDITION", bold=True, font_size=12)
    table.cell(1, 0).merge(table.cell(1, 10))
    format_cell(table.cell(1, 0), "Empty", bold=True, font_size=10)
    table.cell(1, 11).merge(table.cell(1, 17))
    format_cell(table.cell(1, 11), "LOADED", bold=True, font_size=10)
    table.cell(2, 0).merge(table.cell(2, 10))
    format_cell(table.cell(2, 0), f"Coach No. {coach_no}", font_size=9)
    table.cell(2, 11).merge(table.cell(2, 17))
    format_cell(table.cell(2, 11), f"Coach No. {coach_no}", font_size=9)
    table.cell(3, 0).merge(table.cell(4, 0))
    format_cell_vertical(table.cell(3, 0), "Speed (Kmph)", bold=True, font_size=8)
    table.cell(3, 1).merge(table.cell(3, 2))
    format_cell(table.cell(3, 1), "Vertical Riding", bold=True, font_size=8)
    table.cell(3, 3).merge(table.cell(3, 4))
    format_cell(table.cell(3, 3), "Lateral Riding", bold=True, font_size=8)
    table.cell(3, 5).merge(table.cell(3, 6))
    format_cell(table.cell(3, 5), "Primary Spring", bold=True, font_size=8)
    table.cell(3, 7).merge(table.cell(3, 8))
    format_cell(table.cell(3, 7), "Secondary Spring", bold=True, font_size=8)
    table.cell(3, 9).merge(table.cell(4, 9))
    format_cell_vertical(table.cell(3, 9), "Bogie Rotation (deg)", bold=True, font_size=8)
    table.cell(3, 10).merge(table.cell(4, 10))
    format_cell_vertical(table.cell(3, 10), "Lateral Movement (mm)", bold=True, font_size=8)
    table.cell(3, 11).merge(table.cell(3, 12))
    format_cell(table.cell(3, 11), "Vertical Riding", bold=True, font_size=8)
    table.cell(3, 13).merge(table.cell(3, 14))
    format_cell(table.cell(3, 13), "Lateral Riding", bold=True, font_size=8)
    table.cell(3, 15).merge(table.cell(3, 16))
    format_cell(table.cell(3, 15), "Primary Spring", bold=True, font_size=8)
    table.cell(3, 17).merge(table.cell(4, 17))
    format_cell_vertical(table.cell(3, 17), "Secondary Spring", bold=True, font_size=8)

    sub_headers_positions = [(1, "Max 'g'"), (2, "Avg RI"), (3, "Max 'g'"), (4, "Avg RI"),
                             (5, "On Loading (mm)"), (6, "Off Loading (mm)"),
                             (7, "On Loading (mm)"), (8, "Off Loading (mm)"),
                             (11, "Max 'g'"), (12, "Avg RI"), (13, "Max 'g'"), (14, "Avg RI"),
                             (15, "On Loading (mm)"), (16, "Off Loading (mm)")]
    for col_idx, header in sub_headers_positions:
        format_cell_vertical(table.cell(4, col_idx), header, bold=True, font_size=6)

    table.rows[3].height = Inches(1.0)
    table.rows[4].height = Inches(1.2)

    current_row = 5
    all_data_values = []
    data_row_positions = {}
    for section in sections_data_t1:
        table.cell(current_row, 0).merge(table.cell(current_row, n_cols - 1))
        format_cell(table.cell(current_row, 0), section['title'], bold=True, font_size=9)
        current_row += 1
        for data_row in section['data']:
            all_data_values.append(data_row)
            data_row_positions[tuple(data_row)] = current_row
            for col_idx, value in enumerate(data_row):
                format_cell(table.cell(current_row, col_idx), str(value), font_size=8)
            current_row += 1

    if data_rows_count > 0:
        max_values = ['Max']
        max_positions = {}
        for col_idx in range(1, n_cols):
            column_values = [float(row[col_idx]) for row in all_data_values
                             if col_idx < len(row) and row[col_idx] and row[col_idx].replace('.', '', 1).isdigit()]
            if column_values:
                max_val = max(column_values)
                max_values.append(str(max_val))
                for row_data in all_data_values:
                    if col_idx < len(row_data) and row_data[col_idx] and float(row_data[col_idx]) == max_val:
                        max_positions[(data_row_positions[tuple(row_data)], col_idx)] = True
                        break
            else:
                max_values.append('')

        for (row_pos, col_pos), _ in max_positions.items():
            format_cell(table.cell(row_pos, col_pos), table.cell(row_pos, col_pos).text, bold=True, font_size=8)
        for i, value in enumerate(max_values):
            format_cell(table.cell(current_row, i), value, bold=(i == 0), font_size=8)

    for i, row in enumerate(table.rows):
        if i in [3, 4]:
            continue
        row.height = Inches(0.25)
        for cell in row.cells:
            tc_pr = cell._element.get_or_add_tcPr()
            tc_mar = OxmlElement('w:tcMar')
            for margin_type in ['w:top', 'w:left', 'w:bottom', 'w:right']:
                margin = OxmlElement(margin_type)
                margin.set(qn('w:w'), '50')
                margin.set(qn('w:type'), 'dxa')
                tc_mar.append(margin)
            tc_pr.append(tc_mar)
    doc.add_page_break()
import copy
from docx.shared import Inches

def create_table_1(doc, sections_data, coach_no):
    """
    Adds Table 1 (Detailed Run in Inflated Air Springs Condition) twice, each on a new page with correct margins.
    """
    for _ in range(2):
        section = doc.add_section(0)  # New page
        section.orientation = 0  # Portrait
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.left_margin = Inches(0.3)
        section.right_margin = Inches(0.3)
        section.top_margin = Inches(0.3)
        section.bottom_margin = Inches(0.3)

        _create_table_1(doc, copy.deepcopy(sections_data), coach_no)

    

def _create_datasheet_common(doc, datasheet_data, coach_no, sheet_no, heading_no, page_break=True):
    if not datasheet_data or not datasheet_data.get('rows'):
        return

    if page_break:
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # --- Heading ---
    p1 = doc.add_paragraph()
    p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run1 = p1.add_run(f"{heading_no}   DATA SHEET NO. {sheet_no}")
    run1.bold = True
    run1.font.size = Pt(16)

    # --- Subheading Paragraph ---
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run2 = p2.add_run(
        "        LONG RUN CONFIRMATORY IN LHB 3-TIER SLEEPER NON-AC COACH (LWSCNAA) EMPTY INFLATED CONDITION "
        "AFTER APPLICATION WITH   &    WITHOUT 99.85 & 0.15 PERCENTILE STATISTICAL CORRECTION"
    )
    run2.bold = True
    run2.font.size = Pt(11)

    table = doc.add_table(rows=8, cols=12)
    table.style = 'Table Grid'

    def format(cell, text, bold=True, size=8):
        cell.text = str(text)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.runs[0] if p.runs else p.add_run()
        run.font.name = 'Arial'
        run.bold = bold
        run.font.size = Pt(size)

    format(table.cell(0, 0).merge(table.cell(0, 11)), f"DATA SHEET NO. {sheet_no}", bold=True, size=12)
    format(table.cell(1, 0).merge(table.cell(1, 11)), "LONG RUN IN INFLATED AIR SPRINGS EMPTY CONDITION", bold=True, size=9)
    format(table.cell(2, 0).merge(table.cell(2, 11)), f"Test Coach No. {coach_no}", bold=True, size=10)

    format(table.cell(3, 0).merge(table.cell(6, 1)), "Kilometre")
    format(table.cell(7, 0), "From")
    format(table.cell(7, 1), "To")
    format(table.cell(3, 2).merge(table.cell(7, 2)), "Speed\n(Kmph)")

    format(table.cell(3, 3).merge(table.cell(3, 6)), "After application of 99.85 & 0.15 percentile statistical correction", size=7)
    format(table.cell(4, 3).merge(table.cell(4, 4)), "Vertical Riding")
    format(table.cell(4, 5).merge(table.cell(4, 6)), "Lateral Riding")
    format(table.cell(5, 3).merge(table.cell(7, 3)), "Max 'g'")
    format(table.cell(5, 4).merge(table.cell(7, 4)), "Avg RI")
    format(table.cell(5, 5).merge(table.cell(7, 5)), "Max 'g'")
    format(table.cell(5, 6).merge(table.cell(7, 6)), "Avg RI")

    format(table.cell(3, 7).merge(table.cell(3, 10)), "Without application of 99.85 & 0.15 percentile statistical correction", size=7)
    format(table.cell(4, 7).merge(table.cell(4, 8)), "Vertical Riding")
    format(table.cell(4, 9).merge(table.cell(4, 10)), "Lateral Riding")
    format(table.cell(5, 7).merge(table.cell(7, 7)), "Max 'g'")
    format(table.cell(5, 8).merge(table.cell(7, 8)), "Avg RI")
    format(table.cell(5, 9).merge(table.cell(7, 9)), "Max 'g'")
    format(table.cell(5,10).merge(table.cell(7,10)), "Avg RI")

    format(table.cell(3, 11).merge(table.cell(7, 11)), "Remarks")

    for row_data in datasheet_data['rows']:
        row = table.add_row().cells
        for i, val in enumerate(row_data):
            format(row[i], val or '', bold=False)

def _create_datasheet_3(doc, data, coach_no):
    _create_datasheet_common(doc, data, coach_no, sheet_no=2, heading_no="9.2", page_break=False)

def _create_datasheet_4(doc, data, coach_no):
    _create_datasheet_common(doc, data, coach_no, sheet_no=3, heading_no="9.3", page_break=True)

def _create_datasheet_5(doc, data, coach_no):
    _create_datasheet_common(doc, data, coach_no, sheet_no=4, heading_no="9.4", page_break=True)

def _create_datasheet_6(doc, data, coach_no):
    _create_datasheet_common(doc, data, coach_no, sheet_no=5, heading_no="9.5", page_break=True)
