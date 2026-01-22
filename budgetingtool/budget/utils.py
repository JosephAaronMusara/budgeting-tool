import pandas as pd
from decimal import Decimal
from django.core.files.base import ContentFile
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from .models import Employee, Department, EmployeeAvailability
import io


def process_excel_file(file, site=None):
    """
    Process uploaded Excel file and populate database with employee data
    
    Args:
        file: Django UploadedFile object
        site: Site object for multi-site support (creates employees for this site)
        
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
        
        # NOTE: Do NOT clear data - preserve history across sites
        
        employee_count = 0
        errors = []
        
        # Process each row
        for idx, row in df.iterrows():
            try:
                # Get or create department (linked to site if provided)
                dept_name = str(row['Department']).strip()
                
                if site:
                    department, _ = Department.objects.get_or_create(
                        name=dept_name,
                        site=site
                    )
                else:
                    department, _ = Department.objects.get_or_create(name=dept_name)
                
                personnel_num = str(row['Personnel Number']).strip()
                
                # Check if employee already exists (for this site)
                if site:
                    employee, created = Employee.objects.get_or_create(
                        personnel_number=personnel_num,
                        site=site,
                        defaults={
                            'department': department,
                            'grade': str(row['Grade']).upper().strip()[0],
                            'band': str(row['Band']).strip(),
                            'basic': Decimal(str(row['Basic'])),
                            'overtime': Decimal(str(row['Overtime'])) if pd.notna(row['Overtime']) else Decimal('0'),
                            'shift_allow': Decimal(str(row['Shift Allow'])) if pd.notna(row['Shift Allow']) else Decimal('0'),
                            'bonus': Decimal(str(row['Bonus'])) if pd.notna(row['Bonus']) else Decimal('0'),
                            'pension': Decimal(str(row['Pension'])) if pd.notna(row['Pension']) else Decimal('0'),
                            'nssa': Decimal(str(row['NSSA'])) if pd.notna(row['NSSA']) else Decimal('0'),
                            'nec': Decimal(str(row['NEC'])) if pd.notna(row['NEC']) else Decimal('0'),
                        }
                    )
                else:
                    # Legacy mode (no site) - for backward compatibility
                    employee, created = Employee.objects.get_or_create(
                        personnel_number=personnel_num,
                        defaults={
                            'department': department,
                            'grade': str(row['Grade']).upper().strip()[0],
                            'band': str(row['Band']).strip(),
                            'basic': Decimal(str(row['Basic'])),
                            'overtime': Decimal(str(row['Overtime'])) if pd.notna(row['Overtime']) else Decimal('0'),
                            'shift_allow': Decimal(str(row['Shift Allow'])) if pd.notna(row['Shift Allow']) else Decimal('0'),
                            'bonus': Decimal(str(row['Bonus'])) if pd.notna(row['Bonus']) else Decimal('0'),
                            'pension': Decimal(str(row['Pension'])) if pd.notna(row['Pension']) else Decimal('0'),
                            'nssa': Decimal(str(row['NSSA'])) if pd.notna(row['NSSA']) else Decimal('0'),
                            'nec': Decimal(str(row['NEC'])) if pd.notna(row['NEC']) else Decimal('0'),
                        }
                    )
                
                if created:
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
                else:
                    # Employee already exists for this site - skip
                    pass
                
            except Exception as e:
                errors.append(f"Row {idx + 2}: {str(e)}")
        
        site_name = site.name if site else "default"
        return {
            'success': True,
            'message': f'Successfully imported {employee_count} employees for site "{site_name}"',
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



def get_summary_data(department=None, site=None):
    """
    Get summary data for dashboard
    
    Args:
        department: Optional Department object to filter by
        site: Optional Site object to filter by
        
    Returns:
        dict: Summary statistics
    """
    query = Employee.objects.select_related('department')
    
    if site:
        query = query.filter(site=site)
    
    if department:
        query = query.filter(department=department)
    
    salaried = query.filter(employee_type='SALARIED')
    wages = query.filter(employee_type='WAGES')
    
    # Count departments
    if site:
        dept_count = site.departments.count()
    else:
        dept_count = Department.objects.count()
    
    return {
        'total_employees': query.count(),
        'salaried_count': salaried.count(),
        'wages_count': wages.count(),
        'total_basic_salaried': sum(float(e.basic) for e in salaried),
        'total_basic_wages': sum(float(e.basic) for e in wages),
        'departments': dept_count,
    }


def generate_combined_report_excel(site=None):
    """
    Generate a combined Excel report with all departments' budgets in one sheet
    Shows Salaried and Waged employees side-by-side when both exist for a department
    
    Args:
        site: Optional Site object to filter departments by
        
    Returns:
        Workbook: Excel workbook with all departments
    """
    from openpyxl.utils import get_column_letter
    from .models import Site
    
    # Create workbook
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet
    
    # Define styles
    header_fill = PatternFill(start_color="2E5090", end_color="2E5090", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    subheader_fill = PatternFill(start_color="1282A2", end_color="1282A2", fill_type="solid")
    subheader_font = Font(bold=True, color="FFFFFF", size=10)
    dept_header_fill = PatternFill(start_color="034078", end_color="034078", fill_type="solid")
    dept_header_font = Font(bold=True, color="FFFFFF", size=12)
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
    
    # Create single sheet for all departments
    if site:
        ws = wb.create_sheet(f"{site.name} - Departments", 0)
    else:
        ws = wb.create_sheet("All Departments", 0)
    
    # Get departments filtered by site if provided
    if site:
        all_departments = site.departments.all().prefetch_related('employees', 'employees__availability')
        multi_site_view = False  # Single site view
    else:
        all_departments = Department.objects.all().prefetch_related('employees', 'employees__availability')
        # Check if we have multiple sites
        site_count = Site.objects.count()
        multi_site_view = site_count > 1
    
    if not all_departments.exists():
        # Empty workbook
        ws['A1'] = "No departments found"
        return wb
    
    current_row = 1
    
    # Process each department
    for department in all_departments:
        # Get salaried and waged employees separately
        salaried = department.employees.filter(employee_type='SALARIED').select_related('availability').order_by('personnel_number')
        waged = department.employees.filter(employee_type='WAGES').select_related('availability').order_by('personnel_number')
        
        # Skip if no employees
        if not salaried.exists() and not waged.exists():
            continue
        
        has_both = salaried.exists() and waged.exists()
        
        # Department header with site name if multi-site view
        if has_both:
            merge_end = 'AD'  # Extra columns for side-by-side (columns A-N for sal, P-AD for waged)
        else:
            merge_end = 'N'
        
        ws.merge_cells(f'A{current_row}:{merge_end}{current_row}')
        dept_title = ws[f'A{current_row}']
        
        # Include site name in header if viewing all sites or multiple sites
        if multi_site_view and department.site:
            dept_title.value = f"{department.name} ({department.site.name}) - Budget Summary"
        else:
            dept_title.value = f"{department.name} - Budget Summary"
        
        dept_title.font = dept_header_font
        dept_title.fill = dept_header_fill
        dept_title.alignment = Alignment(horizontal='center')
        current_row += 1
        
        if has_both:
            # Side-by-side layout with subheaders
            # SALARIED SECTION (Columns A-N)
            ws.merge_cells(f'A{current_row}:N{current_row}')
            sal_header = ws[f'A{current_row}']
            sal_header.value = "SALARIED EMPLOYEES"
            sal_header.font = subheader_font
            sal_header.fill = subheader_fill
            sal_header.alignment = Alignment(horizontal='center')
            
            # WAGED SECTION (Columns P-AD)
            ws.merge_cells(f'P{current_row}:AD{current_row}')
            wage_header = ws[f'P{current_row}']
            wage_header.value = "WAGED EMPLOYEES"
            wage_header.font = subheader_font
            wage_header.fill = subheader_fill
            wage_header.alignment = Alignment(horizontal='center')
            current_row += 1
            # Column headers for SALARIED
            ws.cell(row=current_row, column=1).value = "Description"
            ws.cell(row=current_row, column=1).fill = header_fill
            ws.cell(row=current_row, column=1).font = header_font
            
            for col_idx, month in enumerate(months, 2):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.value = month
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center')
            
            sal_total_cell = ws.cell(row=current_row, column=14)
            sal_total_cell.value = "Total"
            sal_total_cell.fill = header_fill
            sal_total_cell.font = header_font
            sal_total_cell.alignment = Alignment(horizontal='center')
            
            # Column headers for WAGED (starting at column P=16)
            ws.cell(row=current_row, column=16).value = "Description"
            ws.cell(row=current_row, column=16).fill = header_fill
            ws.cell(row=current_row, column=16).font = header_font
            
            for col_idx, month in enumerate(months, 17):  # Starting at column Q
                cell = ws.cell(row=current_row, column=col_idx)
                cell.value = month
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center')
            
            wage_total_cell = ws.cell(row=current_row, column=29)
            wage_total_cell.value = "Total"
            wage_total_cell.fill = header_fill
            wage_total_cell.font = header_font
            wage_total_cell.alignment = Alignment(horizontal='center')
            
            current_row += 1
            
            # Set column widths for this layout
            ws.column_dimensions['A'].width = 20
            ws.column_dimensions['P'].width = 20
            for col in range(2, 14):
                ws.column_dimensions[get_column_letter(col)].width = 12
            for col in range(17, 29):
                ws.column_dimensions[get_column_letter(col)].width = 12
            ws.column_dimensions['N'].width = 12
            ws.column_dimensions['AD'].width = 12
            
            # Data rows for salary components
            sal_data_start = current_row
            wage_data_start = current_row
            
            for comp_name, comp_field in salary_components:
                # SALARIED data
                ws.cell(row=current_row, column=1).value = comp_name
                ws.cell(row=current_row, column=1).font = Font(bold=True)
                
                sal_monthly_totals = []
                for col_idx, month in enumerate(months, 2):
                    month_lower = month.lower()
                    total = sum(
                        float(getattr(emp, comp_field, 0)) * getattr(emp.availability, month_lower, 0)
                        for emp in salaried
                    )
                    sal_monthly_totals.append(total)
                    
                    cell = ws.cell(row=current_row, column=col_idx)
                    cell.value = total
                    cell.number_format = currency_format
                    cell.border = border
                    cell.alignment = Alignment(horizontal='right')
                
                sal_comp_total = ws.cell(row=current_row, column=14)
                sal_comp_total.value = sum(sal_monthly_totals)
                sal_comp_total.number_format = currency_format
                sal_comp_total.border = border
                sal_comp_total.font = Font(bold=True)
                sal_comp_total.alignment = Alignment(horizontal='right')
                
                # WAGED data (columns P+)
                ws.cell(row=current_row, column=16).value = comp_name
                ws.cell(row=current_row, column=16).font = Font(bold=True)
                
                wage_monthly_totals = []
                for col_idx, month in enumerate(months, 17):
                    month_lower = month.lower()
                    total = sum(
                        float(getattr(emp, comp_field, 0)) * getattr(emp.availability, month_lower, 0)
                        for emp in waged
                    )
                    wage_monthly_totals.append(total)
                    
                    cell = ws.cell(row=current_row, column=col_idx)
                    cell.value = total
                    cell.number_format = currency_format
                    cell.border = border
                    cell.alignment = Alignment(horizontal='right')
                
                wage_comp_total = ws.cell(row=current_row, column=29)
                wage_comp_total.value = sum(wage_monthly_totals)
                wage_comp_total.number_format = currency_format
                wage_comp_total.border = border
                wage_comp_total.font = Font(bold=True)
                wage_comp_total.alignment = Alignment(horizontal='right')
                
                current_row += 1
            
            # Grand totals row
            grand_total_row = current_row
            
            # Salaried grand total
            ws.cell(row=grand_total_row, column=1).value = f"{department.name} SALARIED TOTAL"
            ws.cell(row=grand_total_row, column=1).fill = total_fill
            ws.cell(row=grand_total_row, column=1).font = total_font
            
            for col_idx in range(2, 15):
                cell = ws.cell(row=grand_total_row, column=col_idx)
                col_letter = get_column_letter(col_idx)
                cell.value = f"=SUM({col_letter}{sal_data_start}:{col_letter}{grand_total_row-1})"
                cell.fill = total_fill
                cell.font = total_font
                cell.number_format = currency_format
                cell.border = border
                cell.alignment = Alignment(horizontal='right')
            
            # Waged grand total
            ws.cell(row=grand_total_row, column=16).value = f"{department.name} WAGED TOTAL"
            ws.cell(row=grand_total_row, column=16).fill = total_fill
            ws.cell(row=grand_total_row, column=16).font = total_font
            
            for col_idx in range(17, 30):
                cell = ws.cell(row=grand_total_row, column=col_idx)
                col_letter = get_column_letter(col_idx)
                cell.value = f"=SUM({col_letter}{wage_data_start}:{col_letter}{grand_total_row-1})"
                cell.fill = total_fill
                cell.font = total_font
                cell.number_format = currency_format
                cell.border = border
                cell.alignment = Alignment(horizontal='right')
            
            current_row += 2
        
        else:
            # Single type layout (only salaried or only waged)
            employees = salaried if salaried.exists() else waged
            emp_type = "SALARIED" if salaried.exists() else "WAGED"
            
            # Subheader showing type
            ws.merge_cells(f'A{current_row}:N{current_row}')
            type_header = ws[f'A{current_row}']
            type_header.value = emp_type + " EMPLOYEES"
            type_header.font = subheader_font
            type_header.fill = subheader_fill
            type_header.alignment = Alignment(horizontal='center')
            current_row += 1
            
            # Set column widths
            ws.column_dimensions['A'].width = 20
            for col in range(2, 14):
                ws.column_dimensions[get_column_letter(col)].width = 12
            ws.column_dimensions['N'].width = 12
            
            # Column headers
            ws.cell(row=current_row, column=1).value = "Description"
            ws.cell(row=current_row, column=1).fill = header_fill
            ws.cell(row=current_row, column=1).font = header_font
            
            for col_idx, month in enumerate(months, 2):
                cell = ws.cell(row=current_row, column=col_idx)
                cell.value = month
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center')
            
            total_cell = ws.cell(row=current_row, column=14)
            total_cell.value = "Total"
            total_cell.fill = header_fill
            total_cell.font = header_font
            total_cell.alignment = Alignment(horizontal='center')
            
            current_row += 1
            
            data_start_row = current_row
            
            for comp_name, comp_field in salary_components:
                ws.cell(row=current_row, column=1).value = comp_name
                ws.cell(row=current_row, column=1).font = Font(bold=True)
                
                monthly_totals = []
                for col_idx, month in enumerate(months, 2):
                    month_lower = month.lower()
                    total = sum(
                        float(getattr(emp, comp_field, 0)) * getattr(emp.availability, month_lower, 0)
                        for emp in employees
                    )
                    monthly_totals.append(total)
                    
                    cell = ws.cell(row=current_row, column=col_idx)
                    cell.value = total
                    cell.number_format = currency_format
                    cell.border = border
                    cell.alignment = Alignment(horizontal='right')
                
                comp_total = ws.cell(row=current_row, column=14)
                comp_total.value = sum(monthly_totals)
                comp_total.number_format = currency_format
                comp_total.border = border
                comp_total.font = Font(bold=True)
                comp_total.alignment = Alignment(horizontal='right')
                
                current_row += 1
            
            # Grand total row
            grand_total_row = current_row
            ws.cell(row=grand_total_row, column=1).value = f"{department.name} ({emp_type}) TOTAL"
            ws.cell(row=grand_total_row, column=1).fill = total_fill
            ws.cell(row=grand_total_row, column=1).font = total_font
            
            for col_idx in range(2, 15):
                cell = ws.cell(row=grand_total_row, column=col_idx)
                col_letter = get_column_letter(col_idx)
                cell.value = f"=SUM({col_letter}{data_start_row}:{col_letter}{grand_total_row-1})"
                cell.fill = total_fill
                cell.font = total_font
                cell.number_format = currency_format
                cell.border = border
                cell.alignment = Alignment(horizontal='right')
            
            current_row += 2
    
    return wb
