from django.core.management.base import BaseCommand
from django.core.files.uploadedfile import SimpleUploadedFile
from budget.utils import process_excel_file
import os


class Command(BaseCommand):
    help = 'Load sample Excel file into database'

    def add_arguments(self, parser):
        parser.add_argument('file_path', type=str, help='Path to Excel file')

    def handle(self, *args, **options):
        file_path = options['file_path']
        
        if not os.path.exists(file_path):
            self.stdout.write(self.style.ERROR(f'File not found: {file_path}'))
            return
        
        # Read file
        with open(file_path, 'rb') as f:
            file_content = f.read()
        
        # Create uploaded file
        file_name = os.path.basename(file_path)
        uploaded_file = SimpleUploadedFile(
            file_name,
            file_content,
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
        # Process
        result = process_excel_file(uploaded_file)
        
        if result['success']:
            self.stdout.write(self.style.SUCCESS(result['message']))
            self.stdout.write(f'Employees imported: {result["employee_count"]}')
        else:
            self.stdout.write(self.style.ERROR(f'Error: {result["message"]}'))
        
        if result.get('errors'):
            self.stdout.write(self.style.WARNING('Errors encountered:'))
            for error in result['errors']:
                self.stdout.write(f'  - {error}')
