from django.contrib import admin
from .models import Department, Employee, EmployeeAvailability, Report


@admin.register(Department)
class DepartmentAdmin(admin.ModelAdmin):
    list_display = ['name', 'created_at']
    search_fields = ['name']
    ordering = ['name']


@admin.register(Employee)
class EmployeeAdmin(admin.ModelAdmin):
    list_display = ['personnel_number', 'band', 'grade', 'department', 'employee_type', 'basic']
    list_filter = ['employee_type', 'grade', 'department']
    search_fields = ['personnel_number', 'band']
    readonly_fields = ['employee_type', 'created_at', 'updated_at']
    fieldsets = (
        ('Employee Information', {
            'fields': ('personnel_number', 'department', 'grade', 'band', 'employee_type')
        }),
        ('Compensation', {
            'fields': ('basic', 'overtime', 'shift_allow', 'bonus', 'pension', 'nssa', 'nec')
        }),
        ('Metadata', {
            'fields': ('created_at', 'updated_at')
        }),
    )


@admin.register(EmployeeAvailability)
class EmployeeAvailabilityAdmin(admin.ModelAdmin):
    list_display = ['employee', 'get_total_months', 'created_at']
    search_fields = ['employee__personnel_number']
    readonly_fields = ['created_at', 'updated_at']
    
    def get_total_months(self, obj):
        return obj.get_total_months_present()
    get_total_months.short_description = 'Months Present'


@admin.register(Report)
class ReportAdmin(admin.ModelAdmin):
    list_display = ['department', 'report_type', 'created_at']
    list_filter = ['report_type', 'department']
    readonly_fields = ['created_at']
