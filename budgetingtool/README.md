# Django Budgeting Tool

## Features

### Core Functionality
- **Excel File Upload**: Import employee data with personnel numbers, departments, grades, and compensation details
- **Automatic Data Processing**: Parse Excel files and populate the database with employee records
- **Employee Classification**: Automatically categorize employees as Salaried (Grades C-F) or Wages (Grades A-B)
- **Department Management**: Organize employees by department with detailed statistics

### Reporting & Analysis
- **Department-Level Reports**: Generate Excel reports for each department
- **Employee Type Separation**: Separate reports for salaried and wage-earning employees
- **Detailed Excel Export**: Download professionally formatted Excel reports with:
  - Personnel information (number, band, grade)
  - Monthly attendance/absence data (1 = present, 0 = absent)
  - Compensation components (Basic, Overtime, Shift Allow, Bonus, Pension, NSSA, NEC)
  - Summary statistics
  
### Dashboard & Visualization
- **Executive Dashboard**: Overview of total employees, departments, and payroll summaries
- **Employee Directory**: Searchable list with filtering by department, grade, and type
- **Department Details**: View all employees in a department with compensation breakdowns
- **Individual Employee Profiles**: Detailed compensation breakdown and monthly availability

### Data Management
- **Monthly Availability Tracking**: Track which months employees are present or absent
- **Compensation Calculations**: Automatically calculate total compensation per employee
- **Bulk Reporting**: Generate summary reports across all departments

## Getting Started

### Installation

1. **Install dependencies**:
```bash
pip install -r requirements.txt
```

2. **Run migrations**:
```bash
python manage.py migrate
```

3. **Create superuser account**:
```bash
python manage.py createsuperuser
```


### Running the Application

Start the development server:
```bash
python manage.py runserver
```

The application will be available at `http://localhost:8000`

- **Admin Panel**: http://localhost:8000/admin
- **Dashboard**: http://localhost:8000/
- **Admin Username**: `admin`

## Excel File Format

Your Excel file should contain the following columns:

### Required Columns:
- **Personnel Number**: Unique employee identifier (e.g., 10001)
- **Department**: Employee's department (e.g., Storage, Finance)
- **Grade**: Employee grade - A, B (Wages) or C, D, E, F (Salaried)
- **Band**: Employee band/level (e.g., "A Band", "Executive")

### Monthly Attendance (12 columns):
- **April through March**: Use 1 for present, 0 for absent

### Compensation Components (7 columns):
- **Basic**: Base salary
- **Overtime**: Overtime allowance
- **Shift Allow**: Shift allowance
- **Bonus**: Bonus payment
- **Pension**: Pension contribution
- **NSSA**: National Social Security Authority contribution
- **NEC**: National Employment Council payment

## URL Routes

| Route | View | Description |
|-------|------|-------------|
| `/` | dashboard | Main dashboard with statistics |
| `/upload/` | upload_excel | Excel file upload form |
| `/employees/` | employee_list | Employee directory with filters |
| `/employee/<number>/` | employee_detail | Individual employee details |
| `/department/<id>/` | department_detail | Department with employees |
| `/department/<id>/report/<type>/` | generate_report | Download Excel report |
| `/reports/` | reports_overview | All available reports |
| `/reports/download-all/` | bulk_download_reports | Summary of all departments |
| `/api/department/<id>/stats/` | api_department_stats | JSON statistics endpoint |


## Admin Panel Features

Access at `/admin/`:
- **Employee Management**: Add, edit, delete employees
- **Department Management**: Manage departments
- **Availability Tracking**: View/edit monthly availability
- **Report History**: View generated reports
- Advanced filtering and search capabilities


## Support

For issues or questions, please contact josephaaronmusara@gmail.com.

## License

This project is proprietary and confidential.

---

**Version**: 1.0.0  
**Last Updated**: January 2026  
**Status**: Production Ready
