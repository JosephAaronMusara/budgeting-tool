from django.urls import path
from . import views

app_name = 'budget'

urlpatterns = [
    path('', views.dashboard, name='dashboard'),
    path('upload/', views.upload_excel, name='upload'),
    path('employees/', views.employee_list, name='employee_list'),
    path('employee/<str:personnel_number>/', views.employee_detail, name='employee_detail'),
    path('department/<int:department_id>/', views.department_detail, name='department_detail'),
    path('department/<int:department_id>/report/', views.generate_report, name='generate_report'),
    path('reports/', views.reports_overview, name='reports_overview'),
    path('reports/download-all/', views.bulk_download_reports, name='bulk_download'),
    path('api/department/<int:department_id>/stats/', views.api_department_stats, name='api_stats'),
]
