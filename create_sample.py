"""
Script to create a sample attendance Excel file for testing.
"""

import pandas as pd
from datetime import datetime, timedelta
import random

# Sample data
students = [
    (1001, 'Alice Johnson'),
    (1002, 'Bob Smith'),
    (1003, 'Charlie Brown'),
    (1004, 'Diana Ross'),
    (1005, 'Edward Chen'),
    (1006, 'Fiona Davis'),
    (1007, 'George Wilson'),
    (1008, 'Hannah Lee'),
    (1009, 'Ivan Martinez'),
    (1010, 'Julia Taylor'),
    (1011, 'Kevin Anderson'),
    (1012, 'Laura White'),
    (1013, 'Michael Harris'),
    (1014, 'Nancy Clark'),
    (1015, 'Oliver Lewis')
]

# Generate attendance data for July 2026
attendance_data = []
start_date = datetime(2026, 7, 1)
end_date = datetime(2026, 7, 15)

current_date = start_date
while current_date <= end_date:
    # Skip weekends
    if current_date.weekday() < 5:  # Monday to Friday
        for student_id, student_name in students:
            # Generate random attendance status with some patterns
            rand = random.random()
            
            # Some students have better attendance than others
            if student_id in [1001, 1002, 1003]:  # Excellent attendance
                status = 'Present' if rand > 0.05 else 'Absent'
            elif student_id in [1004, 1005, 1006]:  # Good attendance
                status = 'Present' if rand > 0.15 else 'Absent'
            elif student_id in [1007, 1008, 1009]:  # Eligible attendance
                status = 'Present' if rand > 0.25 else 'Absent'
            else:  # Short attendance
                status = 'Present' if rand > 0.40 else 'Absent'
            
            attendance_data.append({
                'Student ID': student_id,
                'Student Name': student_name,
                'Date': current_date.strftime('%d/%m/%Y'),
                'Status': status
            })
    
    current_date += timedelta(days=1)

# Create DataFrame
df = pd.DataFrame(attendance_data)

# Save to Excel
df.to_excel('attendance.xlsx', index=False)
print(f"Sample attendance file created: attendance.xlsx")
print(f"Total records: {len(df)}")
print(f"Date range: {start_date.strftime('%d/%m/%Y')} to {end_date.strftime('%d/%m/%Y')}")
print(f"Number of students: {len(students)}")
