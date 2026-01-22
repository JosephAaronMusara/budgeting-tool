from django.shortcuts import render, redirect, get_object_or_404
from django.http import HttpResponse, JsonResponse
from django.views.decorators.http import require_http_methods
from django.contrib import messages
from django.db.models import Q, Sum
from .models import Employee, Department, Site
from .forms import ExcelUploadForm
from .utils import process_excel_file, generate_report_excel, get_summary_data, generate_combined_report_excel
import json
from datetime import datetime


def dashboard(request):
    """Dashboard view showing summary statistics"""
    # Get all sites for selector
    all_sites = Site.objects.all()
    
    # Get selected site from GET parameter
    site_id = request.GET.get('site_id')
    selected_site = None
    
    if site_id:
        try:
            selected_site = Site.objects.get(id=int(site_id))
            summary = get_summary_data(site=selected_site)
            departments = selected_site.departments.all()
        except (ValueError, Site.DoesNotExist):
            summary = get_summary_data()
            departments = Department.objects.all()
    else:
        summary = get_summary_data()
        departments = Department.objects.all()
    
    context = {
        'summary': summary,
        'departments': departments,
        'all_sites': all_sites,
        'selected_site': selected_site,
    }
    return render(request, 'budget/dashboard.html', context)


def upload_excel(request):
    """Handle Excel file upload"""
    if request.method == 'POST':
        form = ExcelUploadForm(request.POST, request.FILES)
        if form.is_valid():
            excel_file = request.FILES['excel_file']
            site_name = form.cleaned_data['site_name']
            
            # Get or create site
            site, created = Site.objects.get_or_create(name=site_name)
            
            result = process_excel_file(excel_file, site=site)
            
            if result['success']:
                messages.success(request, result['message'])
                return redirect('budget:dashboard')
            else:
                messages.error(request, result['message'])
    else:
        form = ExcelUploadForm()
    
    context = {'form': form}
    return render(request, 'budget/upload.html', context)


def employee_list(request):
    """List all employees with filtering"""
    # Get all sites for selector
    all_sites = Site.objects.all()
    
    # Get selected site from GET parameter
    site_id = request.GET.get('site_id')
    selected_site = None
    
    if site_id:
        try:
            selected_site = Site.objects.get(id=int(site_id))
            employees = Employee.objects.filter(site=selected_site).select_related('department', 'availability').order_by('department', 'band')
        except (ValueError, Site.DoesNotExist):
            employees = Employee.objects.select_related('department', 'availability').order_by('department', 'band')
    else:
        employees = Employee.objects.select_related('department', 'availability').order_by('department', 'band')
    
    # Filtering
    department_id = request.GET.get('department')
    grade = request.GET.get('grade')
    employee_type = request.GET.get('type')
    search = request.GET.get('search')
    
    # Convert department_id to int for comparison
    if department_id:
        try:
            department_id = int(department_id)
            employees = employees.filter(department_id=department_id)
        except (ValueError, TypeError):
            department_id = None
    
    if grade:
        employees = employees.filter(grade=grade)
    
    if employee_type:
        employees = employees.filter(employee_type=employee_type)
    
    if search:
        employees = employees.filter(
            Q(personnel_number__icontains=search) |
            Q(band__icontains=search)
        )
    
    # Filter departments by selected site for dropdown
    if selected_site:
        departments = selected_site.departments.all()
    else:
        departments = Department.objects.all()
    
    context = {
        'employees': employees,
        'departments': departments,
        'grades': Employee.GRADE_CHOICES,
        'types': Employee.EMPLOYEE_TYPE_CHOICES,
        'selected_department': department_id,
        'selected_grade': grade,
        'selected_type': employee_type,
        'search': search,
        'all_sites': all_sites,
        'selected_site': selected_site,
    }
    return render(request, 'budget/employee_list.html', context)


def employee_detail(request, personnel_number):
    """Display detailed information about an employee"""
    employee = get_object_or_404(Employee, personnel_number=personnel_number)
    availability = employee.availability
    all_sites = Site.objects.all()
    
    # Calculate total compensation
    total_compensation = (
        employee.basic + employee.overtime + employee.shift_allow +
        employee.bonus + employee.pension + employee.nssa + employee.nec
    )
    
    # Calculate monthly amounts based on availability
    months_present = availability.get_total_months_present()
    
    context = {
        'employee': employee,
        'availability': availability,
        'total_compensation': total_compensation,
        'months_present': months_present,
        'availability_dict': availability.get_availability_dict(),
        'all_sites': all_sites,
        'selected_site': employee.site,
    }
    return render(request, 'budget/employee_detail.html', context)


def department_detail(request, department_id):
    """Display department details with employees"""
    department = get_object_or_404(Department, id=department_id)
    all_sites = Site.objects.all()
    
    salaried = department.employees.filter(employee_type='SALARIED').select_related('availability')
    wages = department.employees.filter(employee_type='WAGES').select_related('availability')
    
    # Calculate summaries
    salaried_total = sum(float(e.basic) for e in salaried)
    wages_total = sum(float(e.basic) for e in wages)
    
    context = {
        'department': department,
        'salaried': salaried,
        'wages': wages,
        'salaried_total': salaried_total,
        'wages_total': wages_total,
        'total': salaried_total + wages_total,
        'all_sites': all_sites,
        'selected_site': department.site,
    }
    return render(request, 'budget/department_detail.html', context)


def generate_report(request, department_id):
    """Generate and download Excel report for entire department (all employee types)"""
    department = get_object_or_404(Department, id=department_id)
    all_sites = Site.objects.all()
    
    # Check if department has any employees
    employees_count = department.employees.count()
    if employees_count == 0:
        messages.warning(request, f'No employees in {department.name}')
        return redirect('budget:department_detail', department_id=department_id)
    
    try:
        # Generate comprehensive report (returns workbook object)
        workbook = generate_report_excel(department)
        
        # Convert workbook to bytes
        import io
        output = io.BytesIO()
        workbook.save(output)
        output.seek(0)
        excel_content = output.getvalue()
        
        # Create response
        response = HttpResponse(
            excel_content,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
        # Set filename
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        if department.site:
            filename = f"{department.site.name}_{department.name}_Budget_{timestamp}.xlsx"
        else:
            filename = f"{department.name}_Budget_{timestamp}.xlsx"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        
        return response
        
    except Exception as e:
        messages.error(request, f'Error generating report: {str(e)}')
        return redirect('budget:department_detail', department_id=department_id)


def bulk_download_reports(request):
    """Download all departments' budgets in one combined Excel file"""
    # Get all sites for selector
    all_sites = Site.objects.all()
    
    # Get selected site from GET parameter
    site_id = request.GET.get('site_id')
    selected_site = None
    
    if site_id:
        try:
            selected_site = Site.objects.get(id=int(site_id))
        except (ValueError, Site.DoesNotExist):
            selected_site = None
    
    try:
        # Generate combined report with optional site parameter
        workbook = generate_combined_report_excel(site=selected_site)
        
        # Convert workbook to bytes
        import io
        output = io.BytesIO()
        workbook.save(output)
        output.seek(0)
        excel_content = output.getvalue()
        
        # Create response
        response = HttpResponse(
            excel_content,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
        # Set filename
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        if selected_site:
            filename = f"{selected_site.name}_Budget_{timestamp}.xlsx"
        else:
            filename = f"All_Departments_Budget_{timestamp}.xlsx"
        response['Content-Disposition'] = f'attachment; filename="{filename}"'
        
        return response
        
    except Exception as e:
        messages.error(request, f'Error generating combined reports: {str(e)}')
        return redirect('budget:dashboard')


@require_http_methods(["GET"])
def api_department_stats(request, department_id):
    """API endpoint for department statistics"""
    department = get_object_or_404(Department, id=department_id)
    
    salaried = department.employees.filter(employee_type='SALARIED')
    wages = department.employees.filter(employee_type='WAGES')
    
    data = {
        'department': department.name,
        'site': department.site.name if department.site else None,
        'salaried': {
            'count': salaried.count(),
            'total_basic': float(salaried.aggregate(Sum('basic'))['basic__sum'] or 0),
        },
        'wages': {
            'count': wages.count(),
            'total_basic': float(wages.aggregate(Sum('basic'))['basic__sum'] or 0),
        },
    }
    
    return JsonResponse(data)


def reports_overview(request):
    """Show overview of all available reports"""
    # Get all sites for selector
    all_sites = Site.objects.all()
    
    # Get selected site from GET parameter
    site_id = request.GET.get('site_id')
    selected_site = None
    
    if site_id:
        try:
            selected_site = Site.objects.get(id=int(site_id))
            departments = selected_site.departments.all().prefetch_related('employees')
        except (ValueError, Site.DoesNotExist):
            departments = Department.objects.all().prefetch_related('employees')
    else:
        departments = Department.objects.all().prefetch_related('employees')
    
    report_data = []
    for dept in departments:
        salaried_count = dept.employees.filter(employee_type='SALARIED').count()
        wages_count = dept.employees.filter(employee_type='WAGES').count()
        
        report_data.append({
            'department': dept,
            'salaried_count': salaried_count,
            'wages_count': wages_count,
            'has_salaried': salaried_count > 0,
            'has_wages': wages_count > 0,
        })
    
    context = {
        'report_data': report_data,
        'all_sites': all_sites,
        'selected_site': selected_site,
    }
    return render(request, 'budget/reports_overview.html', context)
