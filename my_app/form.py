from django import forms
from .models import TestReport

class TestReportForm(forms.ModelForm):
    class Meta:
        model = TestReport
        fields = '__all__'
        widgets = {
            'Datedosc': forms.DateInput(attrs={'type': 'date'}),
            'testdatefrom': forms.DateInput(attrs={'type': 'date'}),
            'testdateto': forms.DateInput(attrs={'type': 'date'}),
        }
        labels = {
            'typecoach': 'Coach Type',
            'coachno': 'Coach Number',
            'testsection': 'Test Section',
            'zone': 'Zone',
            'mt': 'MT Number',
            'Datedosc': 'Date of OSC',
            'ed_name': 'ED Name',
            'dir_name': 'Director Name',
            'edhindi': 'ED Name (Hindi)',
            'dirhindi': 'Director Name (Hindi)',
            'titlename': 'Title',
            'fileref': 'File Reference',
            'testsite': 'Test Site',
            'testdatefrom': 'Test Date From',
            'testdateto': 'Test Date To',
            'expenditure': 'Expenditure',
            'testvechile': 'Test Vehicle',
            'trialspeed': 'Trial Speed',
            'day_or_night': 'Day/Night',
            'weather': 'Weather',
            'caption1': 'Caption for Image 1',
            'caption2': 'Caption for Image 2',
            'caption3': 'Caption for Image 3',
            'caption4': 'Caption for Image 4',
            'pictestrack': 'Pictestrack Image',
            'image1': 'Image 1',
            'image2': 'Image 2',
            'image3': 'Image 3',
            'image4': 'Image 4',
            'speed_image1': 'Speed Test Image 1',
            'speed_image2': 'Speed Test Image 2',
            'wedge_graph1': 'Wedge Graph 1 (Bouncing Loaded)',
            'wedge_graph2': 'Wedge Graph 2 (Pitching Loaded)',
            'wedge_graph3': 'Wedge Graph 3 (Rolling Loaded)',
            'wedge_graph4': 'Wedge Graph 4 (Bouncing Empty)',
            'wedge_graph5': 'Wedge Graph 5 (Pitching Empty)',
            'wedge_graph6': 'Wedge Graph 6 (Rolling Empty)',
            'annexure_speed_certificate': 'Annexure 1 (Speed Certificate)',
            'annexure_joint_safety': 'Annexure 2 (Joint Safety Certificate)',
            'annexure_3': 'Annexure 3 (GM Sanction)',
            'annexure_4': 'Annexure 4 (RDSO Test Scheme)',
            'annexure_5': 'Annexure 5 (Design Data)',
            'annexure_6': 'Annexure 6 (Test Stretch)',
            'annexure_7': 'Annexure 7 (Loading Certificate)',
            'annexure_8': 'Annexure 8 (ON/OFF Load Calc)',
            'unit_name': 'Unit Name (For Final Page)'
        }
