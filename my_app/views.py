from django.http import HttpResponse
from django.shortcuts import render, redirect
from django.conf import settings
from docx import Document
from docx.shared import Pt, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from io import BytesIO
from datetime import datetime
import copy
import os
import pandas as pd
import csv
import io
from django.shortcuts import render, redirect
from io import BytesIO

# custom helpers
from .word_helpers import (
    add_initial_report_structure,
    add_test_summary_and_annexures,
    add_manual_table_of_contents,
    add_report_summary_page,
    add_riding_behaviour_page,
    add_test_period_page,
    add_wedge_test_page,
    add_speed_test_page,
    add_conclusion_page,
    add_wedge_graphs_page,
    add_wedge_graphs_page_2,
    add_annexure_pages,
    add_credits_page,
    _create_table_1,
    _create_datasheet_3,  
    _create_datasheet_4,
    _create_datasheet_5,
    _create_datasheet_6,

)


# --- Default data for Table 1 (from your file) ---
DEFAULT_SECTIONS_DATA = [
    {'title': '1 Deg. Curve (km722-723)', 'data': [[''] * 18]},
    {'title': '2 Deg. Curve (km752-753)', 'data': [[''] * 18]},
    {'title': 'Station Yard SVA (km773-775)', 'data': [[''] * 18 for _ in range(4)]},
    {'title': 'Straight (km776-777)', 'data': [[''] * 18 for _ in range(4)]},
]


# --- Default data for Tables 3–6 ---
DEFAULT_DATASHEET_3_DATA = {'page_break': True, 'rows': [[''] * 12 for _ in range(40)]}
DEFAULT_DATASHEET_4_DATA = {'page_break': True, 'rows': [[''] * 12 for _ in range(40)]}
DEFAULT_DATASHEET_5_DATA = {'page_break': True, 'rows': [[''] * 12 for _ in range(40)]}
DEFAULT_DATASHEET_6_DATA = {'page_break': True, 'rows': [[''] * 12 for _ in range(40)]}


def download_doc_page(request):
    """Redirects to data entry form (since this is now the homepage)."""
    request.session.flush()  # clears all session data
    return redirect('data_entry_form')




def data_entry_form(request):
    """Shows the data entry form only, no data processing."""
    return render(request, 'data_entry.html')





from django.http import HttpResponse
from django.conf import settings
from docx import Document
from datetime import datetime
import os
from .models import TestReport  # Import your model

def generate_doc(request):
    if request.method != 'POST':
        return HttpResponse("<h2 style='color:red; text-align:center;'>Invalid Access. Please fill the form first.</h2>")

    doc = Document()

    # Step 1: Validate required fields
    required_post_fields = [
        'typecoach', 'coachno', 'testsection', 'zone', 'mt', 'Datedosc', 'ed_name', 'dir_name',
        'edhindi', 'dirhindi', 'titlename', 'fileref', 'testsite', 'testdatefrom',
        'testdateto', 'expenditure', 'testvechile', 'trialspeed',
        'day_or_night', 'weather', 'caption1', 'caption2', 'caption3', 'caption4', 'unit_name',
    ]
    for field in required_post_fields:
        if not request.POST.get(field):
            return HttpResponse(f"<h2 style='color:red; text-align:center;'>Missing field: <code>{field}</code>.</h2>")

    required_file_fields = [
        'pictestrack', 'speed_image1', 'speed_image2',
        'image1', 'image2', 'image3', 'image4',
        'wedge_graph1', 'wedge_graph2', 'wedge_graph3',
        'wedge_graph4', 'wedge_graph5', 'wedge_graph6',
        'annexure_speed_certificate', 'annexure_joint_safety',
        'annexure_gm_sanction', 'annexure_test_scheme',
        'annexure_design_data', 'annexure_test_stretch',
        'annexure_loading_certificate', 'annexure_on_off_loading'
    ]
    for field in required_file_fields:
        if field not in request.FILES:
            return HttpResponse(f"<h2 style='color:red; text-align:center;'>Missing file: <code>{field}</code>.</h2>")

    # ✅ Step 1.5: Check file extensions (JPG only)
    for field, uploaded_file in request.FILES.items():
        if not uploaded_file.name.lower().endswith(('.jpg', '.jpeg')):
            return HttpResponse(f"""
                <h2 style='color:red; text-align:center;'>Only JPG/JPEG files are allowed.<br>Invalid file: <code>{uploaded_file.name}</code></h2>
            """)

    # Step 2: Prepare objects and images
    obj = {
        'typecoach': request.POST.get('typecoach'),
        'coachno': request.POST.get('coachno'),
        'testsection': request.POST.get('testsection'),
        'zone': request.POST.get('zone'),
        'mt': request.POST.get('mt'),
        'Datedosc': request.POST.get('Datedosc'),
        'ed_name': request.POST.get('ed_name'),
        'dir_name': request.POST.get('dir_name'),
        'edhindi': request.POST.get('edhindi'),
        'dirhindi': request.POST.get('dirhindi'),
        'titlename': request.POST.get('titlename'),
        'fileref': request.POST.get('fileref'),
        'testsite': request.POST.get('testsite'),
        'testdatefrom': request.POST.get('testdatefrom'),
        'testdateto': request.POST.get('testdateto'),
        'expenditure': request.POST.get('expenditure'),
        'testvechile': request.POST.get('testvechile'),
        'trialspeed': request.POST.get('trialspeed'),
        'unit_name': request.POST.get('unit_name'),
        'pictestrack': request.FILES.get('pictestrack')
    }

    speed_images = [request.FILES['speed_image1'], request.FILES['speed_image2']]
    wedge_images = {f'wedge_graph{i}': request.FILES[f'wedge_graph{i}'] for i in range(1, 7)}
    annexure_images = {
        'annexure_speed_certificate': request.FILES['annexure_speed_certificate'],
        'annexure_joint_safety': request.FILES['annexure_joint_safety'],
        'annexure_gm_sanction': request.FILES['annexure_gm_sanction'],
        'annexure_test_scheme': request.FILES['annexure_test_scheme'],
        'annexure_design_data': request.FILES['annexure_design_data'],
        'annexure_test_stretch': request.FILES['annexure_test_stretch'],
        'annexure_loading_certificate': request.FILES['annexure_loading_certificate'],
        'annexure_on_off_loading': request.FILES['annexure_on_off_loading']
    }

    # Save to PostgreSQL database (images as BinaryField)
    TestReport.objects.create(
        typecoach=obj['typecoach'],
        coachno=obj['coachno'],
        testsection=obj['testsection'],
        zone=obj['zone'],
        mt=obj['mt'],
        Datedosc=obj['Datedosc'],
        ed_name=obj['ed_name'],
        dir_name=obj['dir_name'],
        edhindi=obj['edhindi'],
        dirhindi=obj['dirhindi'],
        titlename=obj['titlename'],
        fileref=obj['fileref'],
        testsite=obj['testsite'],
        testdatefrom=obj['testdatefrom'],
        testdateto=obj['testdateto'],
        expenditure=obj['expenditure'],
        testvechile=obj['testvechile'],
        trialspeed=obj['trialspeed'],
        unit_name=obj['unit_name'],
        day_or_night=request.POST.get('day_or_night'),
        weather=request.POST.get('weather'),
        caption1=request.POST.get('caption1'),
        caption2=request.POST.get('caption2'),
        caption3=request.POST.get('caption3'),
        caption4=request.POST.get('caption4'),
        pictestrack=request.FILES['pictestrack'].read(),
        speed_image1=request.FILES['speed_image1'].read(),
        speed_image2=request.FILES['speed_image2'].read(),
        image1=request.FILES['image1'].read(),
        image2=request.FILES['image2'].read(),
        image3=request.FILES['image3'].read(),
        image4=request.FILES['image4'].read(),
        wedge_graph1=request.FILES['wedge_graph1'].read(),
        wedge_graph2=request.FILES['wedge_graph2'].read(),
        wedge_graph3=request.FILES['wedge_graph3'].read(),
        wedge_graph4=request.FILES['wedge_graph4'].read(),
        wedge_graph5=request.FILES['wedge_graph5'].read(),
        wedge_graph6=request.FILES['wedge_graph6'].read(),
        annexure_speed_certificate=request.FILES['annexure_speed_certificate'].read(),
        annexure_joint_safety=request.FILES['annexure_joint_safety'].read(),
        annexure_gm_sanction=request.FILES['annexure_gm_sanction'].read(),
        annexure_test_scheme=request.FILES['annexure_test_scheme'].read(),
        annexure_design_data=request.FILES['annexure_design_data'].read(),
        annexure_test_stretch=request.FILES['annexure_test_stretch'].read(),
        annexure_loading_certificate=request.FILES['annexure_loading_certificate'].read(),
        annexure_on_off_loading=request.FILES['annexure_on_off_loading'].read(),
    )

    # Step 3: Build report
    add_initial_report_structure(doc, obj)
    add_manual_table_of_contents(doc)
    add_report_summary_page(doc, obj)
    add_test_summary_and_annexures(doc)

    context = {
        'start_date': obj['testdatefrom'],
        'end_date': obj['testdateto'],
        'day_or_night': request.POST.get('day_or_night'),
        'weather': request.POST.get('weather')
    }

    images = []
    captions = []
    for i in range(1, 5):
       uploaded_file = request.FILES.get(f'image{i}')
       image_stream = BytesIO()
       for chunk in uploaded_file.chunks():
         image_stream.write(chunk)
       image_stream.seek(0)
       images.append(image_stream.getvalue())
       captions.append(request.POST.get(f'caption{i}', f'Figure {i}'))

    add_test_period_page(doc, context, images, captions)
    add_speed_test_page(doc, speed_images)
    add_riding_behaviour_page(doc)
    add_wedge_test_page(doc, obj['testvechile'])
    add_conclusion_page(doc, obj['testvechile'])

    _create_table_1(doc, DEFAULT_SECTIONS_DATA.copy(), obj['coachno'])
    _create_table_1(doc, DEFAULT_SECTIONS_DATA.copy(), obj['coachno'])

    for i, data in enumerate([
        DEFAULT_DATASHEET_3_DATA.copy(),
        DEFAULT_DATASHEET_4_DATA.copy(),
        DEFAULT_DATASHEET_5_DATA.copy(),
        DEFAULT_DATASHEET_6_DATA.copy()
    ], start=3):
        section = doc.add_section(0)
        section.orientation = 0
        section.page_width = Inches(8.27)
        section.page_height = Inches(11.69)
        section.left_margin = Inches(0.3)
        section.right_margin = Inches(0.3)
        section.top_margin = Inches(0.3)
        section.bottom_margin = Inches(0.3)

        if i == 3:
            _create_datasheet_3(doc, data, obj['coachno'])
        elif i == 4:
            _create_datasheet_4(doc, data, obj['coachno'])
        elif i == 5:
            _create_datasheet_5(doc, data, obj['coachno'])
        elif i == 6:
            _create_datasheet_6(doc, data, obj['coachno'])

    add_wedge_graphs_page(doc, wedge_images)
    add_wedge_graphs_page_2(doc, wedge_images)
    add_annexure_pages(doc, annexure_images)
    add_credits_page(doc, obj['unit_name'])

    # Step 4: Save DOC
    filename = f"report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    folder_path = os.path.join(settings.MEDIA_ROOT, 'word_docs')
    os.makedirs(folder_path, exist_ok=True)
    file_path = os.path.join(folder_path, filename)
    doc.save(file_path)

    return HttpResponse(f"""
        <div style="font-family: Arial, sans-serif; text-align: center; margin-top: 50px; color: #333;">
            <h2 style="color: #4CAF50;">Document Generated Successfully!</h2>
            <p style="margin: 20px 0;">
                <a href="/media/word_docs/{filename}" target="_blank"
                   style="display: inline-block; padding: 12px 25px; background-color: #007bff; color: white; text-decoration: none; border-radius: 5px; font-weight: bold;">
                   Download: {filename}
                </a>
            </p>
            <p><a href="/data-entry/" style="color: #007bff;">&#8592; Back to Data Entry</a></p>
        </div>
    """)
