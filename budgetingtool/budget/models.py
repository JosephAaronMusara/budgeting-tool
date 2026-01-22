from django.db import models

class Site(models.Model):
    """Site/Location model for grouping employee data"""
    name = models.CharField(max_length=100)
    description = models.TextField(blank=True)
    created_at = models.DateTimeField(auto_now_add=True)
    
    def __str__(self):
        return self.name
    
    class Meta:
        verbose_name_plural = "Sites"


class Department(models.Model):
    """Department model"""
    site = models.ForeignKey(Site, on_delete=models.CASCADE, related_name='departments', null=True, blank=True)
    name = models.CharField(max_length=100)
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return self.name

    class Meta:
        verbose_name_plural = "Departments"
        unique_together = ('site', 'name')


class Employee(models.Model):
    """Employee model with salary and allowance information"""
    GRADE_CHOICES = [
        ('A', 'Grade A'),
        ('B', 'Grade B'),
        ('C', 'Grade C'),
        ('D', 'Grade D'),
        ('E', 'Grade E'),
        ('F', 'Grade F'),
    ]
    
    EMPLOYEE_TYPE_CHOICES = [
        ('SALARIED', 'Salaried (C, D, E, F)'),
        ('WAGES', 'Wages (A, B)'),
    ]

    site = models.ForeignKey(Site, on_delete=models.CASCADE, related_name='employees', null=True, blank=True)
    personnel_number = models.CharField(max_length=20)
    department = models.ForeignKey(Department, on_delete=models.CASCADE, related_name='employees')
    grade = models.CharField(max_length=2, choices=GRADE_CHOICES)
    band = models.CharField(max_length=50)
    employee_type = models.CharField(max_length=20, choices=EMPLOYEE_TYPE_CHOICES, editable=False)
    
    # Salary and allowance components
    basic = models.DecimalField(max_digits=12, decimal_places=2)
    overtime = models.DecimalField(max_digits=12, decimal_places=2, default=0)
    shift_allow = models.DecimalField(max_digits=12, decimal_places=2, default=0)
    bonus = models.DecimalField(max_digits=12, decimal_places=2, default=0)
    pension = models.DecimalField(max_digits=12, decimal_places=2, default=0)
    nssa = models.DecimalField(max_digits=12, decimal_places=2, default=0)
    nec = models.DecimalField(max_digits=12, decimal_places=2, default=0)
    
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    def __str__(self):
        return f"{self.personnel_number} - {self.band}"
    
    class Meta:
        unique_together = ('site', 'personnel_number')

    def save(self, *args, **kwargs):
        # Automatically determine employee type based on grade
        if self.grade in ['A', 'B']:
            self.employee_type = 'WAGES'
        else:
            self.employee_type = 'SALARIED'
        super().save(*args, **kwargs)


class EmployeeAvailability(models.Model):
    """Track employee availability (present/absent) by month"""
    MONTHS = [
        ('April', 'April'),
        ('May', 'May'),
        ('June', 'June'),
        ('July', 'July'),
        ('August', 'August'),
        ('September', 'September'),
        ('October', 'October'),
        ('November', 'November'),
        ('December', 'December'),
        ('January', 'January'),
        ('February', 'February'),
        ('March', 'March'),
    ]

    employee = models.OneToOneField(Employee, on_delete=models.CASCADE, related_name='availability')
    april = models.IntegerField(default=1)
    may = models.IntegerField(default=1)
    june = models.IntegerField(default=1)
    july = models.IntegerField(default=1)
    august = models.IntegerField(default=1)
    september = models.IntegerField(default=1)
    october = models.IntegerField(default=1)
    november = models.IntegerField(default=1)
    december = models.IntegerField(default=1)
    january = models.IntegerField(default=1)
    february = models.IntegerField(default=1)
    march = models.IntegerField(default=1)
    
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    def __str__(self):
        return f"Availability for {self.employee.personnel_number}"

    class Meta:
        verbose_name_plural = "Employee Availabilities"

    def get_total_months_present(self):
        """Calculate total months present"""
        months = [self.april, self.may, self.june, self.july, self.august, 
                  self.september, self.october, self.november, self.december,
                  self.january, self.february, self.march]
        return sum(months)

    def get_availability_dict(self):
        """Return availability as dictionary"""
        return {
            'April': self.april,
            'May': self.may,
            'June': self.june,
            'July': self.july,
            'August': self.august,
            'September': self.september,
            'October': self.october,
            'November': self.november,
            'December': self.december,
            'January': self.january,
            'February': self.february,
            'March': self.march,
        }


class Report(models.Model):
    """Store generated reports"""
    REPORT_TYPE_CHOICES = [
        ('SALARIED', 'Salaried Employees Report'),
        ('WAGES', 'Wages Employees Report'),
    ]

    department = models.ForeignKey(Department, on_delete=models.CASCADE)
    report_type = models.CharField(max_length=20, choices=REPORT_TYPE_CHOICES)
    file_path = models.FileField(upload_to='reports/')
    created_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.department.name} - {self.get_report_type_display()}"
