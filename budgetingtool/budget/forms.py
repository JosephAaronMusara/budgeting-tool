from django import forms
from .models import Employee, Department, Site


class ExcelUploadForm(forms.Form):
    """Form for uploading Excel file"""
    site_name = forms.CharField(
        label='Site Name',
        max_length=100,
        required=True,
        help_text='Name of the site/location for this upload',
        widget=forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'Enter site name (e.g., Head Office, Branch 1)'})
    )
    
    excel_file = forms.FileField(
        label='Upload Excel File',
        required=True,
        help_text='Upload an Excel file with employee data (.xlsx or .xls)',
        widget=forms.FileInput(attrs={'accept': '.xlsx,.xls', 'class': 'form-control'})
    )

    def clean_excel_file(self):
        file = self.cleaned_data.get('excel_file')
        if file:
            if not file.name.endswith(('.xlsx', '.xls')):
                raise forms.ValidationError('Please upload a valid Excel file (.xlsx or .xls)')
        return file


class EmployeeForm(forms.ModelForm):
    """Form for Employee model"""
    class Meta:
        model = Employee
        fields = ['personnel_number', 'department', 'grade', 'band', 'basic', 
                  'overtime', 'shift_allow', 'bonus', 'pension', 'nssa', 'nec']
        widgets = {
            'personnel_number': forms.TextInput(attrs={'class': 'form-control'}),
            'department': forms.Select(attrs={'class': 'form-control'}),
            'grade': forms.Select(attrs={'class': 'form-control'}),
            'band': forms.TextInput(attrs={'class': 'form-control'}),
            'basic': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.01'}),
            'overtime': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.01'}),
            'shift_allow': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.01'}),
            'bonus': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.01'}),
            'pension': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.01'}),
            'nssa': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.01'}),
            'nec': forms.NumberInput(attrs={'class': 'form-control', 'step': '0.01'}),
        }


class DepartmentFilterForm(forms.Form):
    """Form for filtering reports by department"""
    department = forms.ModelChoiceField(
        queryset=Department.objects.all(),
        required=False,
        empty_label="All Departments",
        widget=forms.Select(attrs={'class': 'form-control'})
    )
