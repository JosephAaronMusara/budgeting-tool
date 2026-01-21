import pandas as pd
from decimal import Decimal
from django.core.files.base import ContentFile
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from .models import Employee, Department, EmployeeAvailability
import io


def process_excel_file(file):
    """
    Process uploaded Excel file and populate database with employee data
    
    Args:
        file: Django UploadedFile object
        
    Returns:
        dict: Status message and any errors
    """
    try:
        # Read Excel file
        df = pd.read_excel(file)
        
        # Validate required columns
        required_columns = [
            'Personnel Number', 'Department', 'Grade', 'Band', 'Basic',
            'Overtime', 'Shift Allow', 'Bonus', 'Pension', 'NSSA', 'NEC'
        ]
        month_columns = ['April', 'May', 'June', 'July', 'August', 'September',
                        'October', 'November', 'December', 'January', 'February', 'March']
        
        for col in required_columns:
            if col not in df.columns:
                return {'success': False, 'message': f'Missing required column: {col}'}
        
        for col in month_columns:
            if col not in df.columns:
                return {'success': False, 'message': f'Missing month column: {col}'}
        
        # Clear existing data
        Employee.objects.all().delete()
        Department.objects.all().delete()
        
        employee_count = 0
        errors = []
        
        # Process each row
        for idx, row in df.iterrows():
            try:
                # Get or create department
                dept_name = str(row['Department']).strip()
                department, _ = Department.objects.get_or_create(name=dept_name)
                
                # Create employee
                employee = Employee.objects.create(
                    personnel_number=str(row['Personnel Number']).strip(),
                    department=department,
                    grade=str(row['Grade']).upper().strip()[0],  # Get first character (A, B, C, etc.)
                    band=str(row['Band']).strip(),
                    basic=Decimal(str(row['Basic'])),
                    overtime=Decimal(str(row['Overtime'])) if pd.notna(row['Overtime']) else Decimal('0'),
                    shift_allow=Decimal(str(row['Shift Allow'])) if pd.notna(row['Shift Allow']) else Decimal('0'),
                    bonus=Decimal(str(row['Bonus'])) if pd.notna(row['Bonus']) else Decimal('0'),
                    pension=Decimal(str(row['Pension'])) if pd.notna(row['Pension']) else Decimal('0'),
                    nssa=Decimal(str(row['NSSA'])) if pd.notna(row['NSSA']) else Decimal('0'),
                    nec=Decimal(str(row['NEC'])) if pd.notna(row['NEC']) else Decimal('0'),
                )
                
                # Create availability record
                availability_data = {
                    'april': int(row.get('April', 0)) if pd.notna(row.get('April')) else 0,
                    'may': int(row.get('May', 0)) if pd.notna(row.get('May')) else 0,
                    'june': int(row.get('June', 0)) if pd.notna(row.get('June')) else 0,
                    'july': int(row.get('July', 0)) if pd.notna(row.get('July')) else 0,
                    'august': int(row.get('August', 0)) if pd.notna(row.get('August')) else 0,
                    'september': int(row.get('September', 0)) if pd.notna(row.get('September')) else 0,
                    'october': int(row.get('October', 0)) if pd.notna(row.get('October')) else 0,
                    'november': int(row.get('November', 0)) if pd.notna(row.get('November')) else 0,
                    'december': int(row.get('December', 0)) if pd.notna(row.get('December')) else 0,
                    'january': int(row.get('January', 0)) if pd.notna(row.get('January')) else 0,
                    'february': int(row.get('February', 0)) if pd.notna(row.get('February')) else 0,
                    'march': int(row.get('March', 0)) if pd.notna(row.get('March')) else 0,
                }
                
                EmployeeAvailability.objects.create(
                    employee=employee,
                    **availability_data
                )
                
                employee_count += 1
                
            except Exception as e:
                errors.append(f"Row {idx + 2}: {str(e)}")
        
        return {
            'success': True,
            'message': f'Successfully imported {employee_count} employees',
            'employee_count': employee_count,
            'errors': errors
        }
        
    except Exception as e:
        return {'success': False, 'message': f'Error processing file: {str(e)}'}


def generate_report_excel(department):
    """
    Generate comprehensive Excel report for a department with both Salaried and Wages
    One file with multiple sheets showing budget by salary component and month
    
    Args:
        department: Department object
        
    Returns:
        bytes: Excel file content
    """
    # Get employees for this department by type
    salaried_employees = Employee.objects.filter(
        department=department,
        employee_type='SALARIED'
    ).select_related('availability').order_by('personnel_number')
    
    wages_employees = Employee.objects.filter(
        department=department,
        employee_type='WAGES'
    ).select_related('availability').order_by('personnel_number')
    
    # Create workbook
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet
    
    # Define styles
    header_fill = PatternFill(start_color="2E5090", end_color="2E5090", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    total_fill = PatternFill(start_color="D3D3D3", end_color="D3D3D3", fill_type="solid")
    total_font = Font(bold=True)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    currency_format = '#,##0.00'
    
    months = ['April', 'May', 'June', 'July', 'August', 'September',
              'October', 'November', 'December', 'January', 'February', 'March']
    
    salary_components = [
        ('Basic Salary', 'basic'),
        ('Overtime', 'overtime'),
        ('Shift Allowance', 'shift_allow'),
        ('Bonus', 'bonus'),
        ('Pension', 'pension'),
        ('NSSA', 'nssa'),
        ('NEC', 'nec'),
    ]
    
    def create_budget_sheet(sheet_name, employees_list):
        """Create a budget sheet for given employees"""
        ws = wb.create_sheet(sheet_name)
        
        # Set column widths
        ws.column_dimensions['A'].width = 20
        for col in range(2, 14):  # Months
            ws.column_dimensions[chr(64 + col)].width = 14
        ws.column_dimensions['N'].width = 14  # Total
        
        # Title
        ws.merge_cells('A1:N1')
        title_cell = ws['A1']
        title_cell.value = f"{department.name} - {sheet_name}"
        title_cell.font = Font(bold=True, size=14)
        title_cell.alignment = Alignment(horizontal='center')
        
        # Header row
        row = 3
        ws.cell(row=row, column=1).value = "Description"
        ws.cell(row=row, column=1).fill = header_fill
        ws.cell(row=row, column=1).font = header_font
        
        for col_idx, month in enumerate(months, 2):
            cell = ws.cell(row=row, column=col_idx)
            cell.value = month
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
        
        total_cell = ws.cell(row=row, column=14)
        total_cell.value = "Total"
        total_cell.fill = header_fill
        total_cell.font = header_font
        total_cell.alignment = Alignment(horizontal='center')
        
        # Data rows for each salary component
        data_row = 4
        row_mapping = {}  # To store row numbers for each component
        
        for comp_name, comp_field in salary_components:
            row_mapping[comp_name] = data_row
            ws.cell(row=data_row, column=1).value = comp_name
            ws.cell(row=data_row, column=1).font = Font(bold=True)
            
            # Calculate monthly totals for this component
            monthly_totals = []
            for month in months:
                month_lower = month.lower()
                total = sum(
                    float(getattr(emp, comp_field, 0)) * getattr(emp.availability, month_lower, 0)
                    for emp in employees_list
                )
                monthly_totals.append(total)
                
                cell = ws.cell(row=data_row, column=months.index(month) + 2)
                cell.value = total
                cell.number_format = currency_format
                cell.border = border
                cell.alignment = Alignment(horizontal='right')
            
            # Total for this component
            total_cell = ws.cell(row=data_row, column=14)
            total_cell.value = sum(monthly_totals)
            total_cell.number_format = currency_format
            total_cell.border = border
            total_cell.font = Font(bold=True)
            total_cell.alignment = Alignment(horizontal='right')
            
            data_row += 1
        
        # Grand Total row
        grand_total_row = data_row + 1
        ws.cell(row=grand_total_row, column=1).value = "GRAND TOTAL"
        ws.cell(row=grand_total_row, column=1).fill = total_fill
        ws.cell(row=grand_total_row, column=1).font = total_font
        
        for col_idx in range(2, 15):
            cell = ws.cell(row=grand_total_row, column=col_idx)
            # Sum all components for this month
            cell.value = f"=SUM({chr(64+col_idx)}4:{chr(64+col_idx)}{grand_total_row-1})"
            cell.fill = total_fill
            cell.font = total_font
            cell.number_format = currency_format
            cell.border = border
            cell.alignment = Alignment(horizontal='right')
        
        return ws
    
    # Create sheets if employees exist
    if salaried_employees.exists():
        create_budget_sheet("Salaried", salaried_employees)
    
    if wages_employees.exists():
        create_budget_sheet("Wages", wages_employees)
    
    # Create Summary sheet
    if salaried_employees.exists() or wages_employees.exists():
        summary_ws = wb.create_sheet("Summary", 0)
        
        summary_ws.column_dimensions['A'].width = 25
        summary_ws.column_dimensions['B'].width = 20
        summary_ws.column_dimensions['C'].width = 20
        summary_ws.column_dimensions['D'].width = 20
        
        # Title
        summary_ws.merge_cells('A1:D1')
        title = summary_ws['A1']
        title.value = f"{department.name} - Budget Summary"
        title.font = Font(bold=True, size=14)
        title.alignment = Alignment(horizontal='center')
        
        # Summary data
        row = 3
        headers = ['Description', 'Salaried', 'Wages', 'Total']
        for col_idx, header in enumerate(headers, 1):
            cell = summary_ws.cell(row=row, column=col_idx)
            cell.value = header
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center')
        
        row = 4
        
        # Employee count
        summary_ws.cell(row=row, column=1).value = "Number of Employees"
        summary_ws.cell(row=row, column=2).value = salaried_employees.count()
        summary_ws.cell(row=row, column=3).value = wages_employees.count()
        summary_ws.cell(row=row, column=4).value = f"=B{row}+C{row}"
        row += 1
        
        # For each salary component
        for comp_name, comp_field in salary_components:
            summary_ws.cell(row=row, column=1).value = comp_name
            
            sal_total = sum(float(getattr(e, comp_field, 0)) for e in salaried_employees)
            wage_total = sum(float(getattr(e, comp_field, 0)) for e in wages_employees)
            
            for col_idx, value in enumerate([sal_total, wage_total], 2):
                cell = summary_ws.cell(row=row, column=col_idx)
                cell.value = value
                cell.number_format = currency_format
                cell.alignment = Alignment(horizontal='right')
            
            cell = summary_ws.cell(row=row, column=4)
            cell.value = f"=B{row}+C{row}"
            cell.number_format = currency_format
            cell.alignment = Alignment(horizontal='right')
            
            row += 1
        
        # Grand Total
        grand_row = row + 1
        summary_ws.cell(row=grand_row, column=1).value = "GRAND TOTAL (All Components)"
        summary_ws.cell(row=grand_row, column=1).font = Font(bold=True)
        
        for col_idx in range(2, 5):
            cell = summary_ws.cell(row=grand_row, column=col_idx)
            cell.value = f"=SUM({chr(64+col_idx)}4:{chr(64+col_idx)}{row-1})"
            cell.fill = total_fill
            cell.font = total_font
            cell.number_format = currency_format
            cell.alignment = Alignment(horizontal='right')
    
    # Return workbook object
    return wb



def get_summary_data(department=None):
    """
    Get summary data for dashboard
    
    Args:
        department: Optional Department object to filter by
        
    Returns:
        dict: Summary statistics
    """
    query = Employee.objects.select_related('department')
    
    if department:
        query = query.filter(department=department)
    
    salaried = query.filter(employee_type='SALARIED')
    wages = query.filter(employee_type='WAGES')
    
    return {
        'total_employees': query.count(),
        'salaried_count': salaried.count(),
        'wages_count': wages.count(),
        'total_basic_salaried': sum(float(e.basic) for e in salaried),
        'total_basic_wages': sum(float(e.basic) for e in wages),
        'departments': Department.objects.count(),
    }
