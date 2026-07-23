"""
AI-Powered Attendance Report Generator
A Flask web application that processes attendance Excel files and generates reports.
"""

import os
import pandas as pd
from flask import Flask, render_template, request, send_file, jsonify, flash, redirect, url_for
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from datetime import datetime
import openai
from dotenv import load_dotenv
import json

# Load environment variables
load_dotenv()

app = Flask(__name__, template_folder='templates', static_folder='static')
app.secret_key = os.environ.get('SECRET_KEY', 'dev-secret-key-change-in-production')

# Configuration
UPLOAD_FOLDER = 'uploads'
GENERATED_FOLDER = 'generated_reports'
CHARTS_FOLDER = 'charts'
ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

# Create necessary directories
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(GENERATED_FOLDER, exist_ok=True)
os.makedirs(CHARTS_FOLDER, exist_ok=True)

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['GENERATED_FOLDER'] = GENERATED_FOLDER
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size


def allowed_file(filename):
    """Check if file has allowed extension."""
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def validate_excel_file(df):
    """Validate that the Excel file has required columns."""
    required_columns = ['Student ID', 'Student Name', 'Date', 'Status']
    missing_columns = [col for col in required_columns if col not in df.columns]
    
    if missing_columns:
        return False, f"Missing required columns: {', '.join(missing_columns)}"
    
    # Validate Status values
    valid_statuses = ['Present', 'Absent', 'Processing']
    invalid_statuses = df[~df['Status'].isin(valid_statuses)]['Status'].unique()
    
    if len(invalid_statuses) > 0:
        return False, f"Invalid Status values found: {', '.join(map(str, invalid_statuses))}"
    
    return True, "File is valid"


def process_attendance_data(df):
    """
    Process attendance data and calculate statistics.
    
    Args:
        df: Pandas DataFrame with attendance data
        
    Returns:
        Dictionary with processed data and statistics
    """
    # Group by student
    student_stats = []
    
    for (student_id, student_name), group in df.groupby(['Student ID', 'Student Name']):
        total_classes = len(group)
        total_present = len(group[group['Status'] == 'Present'])
        total_absent = len(group[group['Status'] == 'Absent'])
        
        # Calculate attendance percentage
        attendance_percentage = (total_present / total_classes * 100) if total_classes > 0 else 0
        
        # Generate remark based on attendance percentage
        if attendance_percentage >= 95:
            remark = "Excellent"
        elif attendance_percentage >= 80:
            remark = "Good"
        elif attendance_percentage >= 75:
            remark = "Eligible"
        else:
            remark = "Short Attendance"
        
        student_stats.append({
            'Student ID': student_id,
            'Student Name': student_name,
            'Present': total_present,
            'Absent': total_absent,
            'Total Classes': total_classes,
            'Attendance %': round(attendance_percentage, 2),
            'Remark': remark
        })
    
    # Convert to DataFrame
    stats_df = pd.DataFrame(student_stats)
    
    # Calculate summary statistics
    total_students = len(stats_df)
    average_attendance = stats_df['Attendance %'].mean()
    highest_attendance = stats_df['Attendance %'].max()
    lowest_attendance = stats_df['Attendance %'].min()
    students_below_75 = len(stats_df[stats_df['Attendance %'] < 75])
    
    summary = {
        'total_students': total_students,
        'average_attendance': round(average_attendance, 2),
        'highest_attendance': round(highest_attendance, 2),
        'lowest_attendance': round(lowest_attendance, 2),
        'students_below_75': students_below_75
    }
    
    return {
        'student_stats': student_stats,
        'summary': summary,
        'stats_df': stats_df
    }


def generate_excel_report(student_stats, summary, output_path):
    """
    Generate Excel report with attendance data.
    
    Args:
        student_stats: List of dictionaries with student statistics
        summary: Dictionary with summary statistics
        output_path: Path to save the Excel file
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance Report"
    
    # Define styles
    header_font = Font(bold=True, color='FFFFFF', size=12)
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_alignment = Alignment(horizontal='center', vertical='center')
    
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Add summary section
    ws['A1'] = "ATTENDANCE SUMMARY"
    ws['A1'].font = Font(bold=True, size=16)
    ws['A1'].alignment = Alignment(horizontal='center')
    ws.merge_cells('A1:F1')
    
    summary_data = [
        ['Total Students', summary['total_students']],
        ['Average Attendance', f"{summary['average_attendance']}%"],
        ['Highest Attendance', f"{summary['highest_attendance']}%"],
        ['Lowest Attendance', f"{summary['lowest_attendance']}%"],
        ['Students Below 75%', summary['students_below_75']]
    ]
    
    for idx, (label, value) in enumerate(summary_data, start=3):
        ws[f'A{idx}'] = label
        ws[f'A{idx}'].font = Font(bold=True)
        ws[f'B{idx}'] = value
    
    # Add student data table
    table_start_row = 9
    headers = ['Student ID', 'Student Name', 'Present', 'Absent', 'Attendance %', 'Remark']
    
    # Write headers
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=table_start_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    
    # Write data
    for row_idx, student in enumerate(student_stats, start=table_start_row + 1):
        ws.cell(row=row_idx, column=1, value=student['Student ID']).border = thin_border
        ws.cell(row=row_idx, column=2, value=student['Student Name']).border = thin_border
        ws.cell(row=row_idx, column=3, value=student['Present']).border = thin_border
        ws.cell(row=row_idx, column=4, value=student['Absent']).border = thin_border
        ws.cell(row=row_idx, column=5, value=student['Attendance %']).border = thin_border
        ws.cell(row=row_idx, column=6, value=student['Remark']).border = thin_border
        
        # Color code remarks
        remark_cell = ws.cell(row=row_idx, column=6)
        if student['Remark'] == 'Excellent':
            remark_cell.fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
        elif student['Remark'] == 'Good':
            remark_cell.fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
        elif student['Remark'] == 'Eligible':
            remark_cell.fill = PatternFill(start_color='FFF2CC', end_color='FFF2CC', fill_type='solid')
        else:
            remark_cell.fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    
    # Auto-adjust column widths
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width
    
    # Add date generated
    ws[f'A{table_start_row + len(student_stats) + 2}'] = f"Generated on: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    
    wb.save(output_path)


def generate_pdf_report(student_stats, summary, output_path, organization_name="Your Organization"):
    """
    Generate PDF report with attendance data.
    
    Args:
        student_stats: List of dictionaries with student statistics
        summary: Dictionary with summary statistics
        output_path: Path to save the PDF file
        organization_name: Name of the organization
    """
    doc = SimpleDocTemplate(output_path, pagesize=letter, topMargin=0.75*inch, bottomMargin=0.75*inch)
    styles = getSampleStyleSheet()
    story = []
    
    # Custom styles
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#4472C4'),
        alignment=TA_CENTER,
        spaceAfter=30
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=16,
        textColor=colors.HexColor('#4472C4'),
        spaceAfter=12
    )
    
    # Organization name and title
    story.append(Paragraph(organization_name, styles['Normal']))
    story.append(Spacer(1, 0.2*inch))
    story.append(Paragraph("ATTENDANCE REPORT", title_style))
    story.append(Spacer(1, 0.3*inch))
    story.append(Paragraph(f"Generated on: {datetime.now().strftime('%B %d, %Y')}", styles['Normal']))
    story.append(Spacer(1, 0.4*inch))
    
    # Summary section
    story.append(Paragraph("ATTENDANCE SUMMARY", heading_style))
    
    summary_data = [
        ['Total Students', str(summary['total_students'])],
        ['Average Attendance', f"{summary['average_attendance']}%"],
        ['Highest Attendance', f"{summary['highest_attendance']}%"],
        ['Lowest Attendance', f"{summary['lowest_attendance']}%"],
        ['Students Below 75%', str(summary['students_below_75'])]
    ]
    
    summary_table = Table(summary_data, colWidths=[2.5*inch, 2*inch])
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#E7E6E6')),
        ('TEXTCOLOR', (0, 0), (-1, -1), colors.black),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
        ('FONTNAME', (0, 0), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 11),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
    ]))
    
    story.append(summary_table)
    story.append(Spacer(1, 0.4*inch))
    
    # Student data table
    story.append(Paragraph("STUDENT ATTENDANCE DETAILS", heading_style))
    
    # Prepare table data
    table_data = [['Student ID', 'Student Name', 'Present', 'Absent', 'Attendance %', 'Remark']]
    for student in student_stats:
        table_data.append([
            str(student['Student ID']),
            student['Student Name'],
            str(student['Present']),
            str(student['Absent']),
            f"{student['Attendance %']}%",
            student['Remark']
        ])
    
    student_table = Table(table_data, colWidths=[1*inch, 2*inch, 0.8*inch, 0.8*inch, 1.2*inch, 1.2*inch])
    student_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#4472C4')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 1), (-1, -1), 9),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#F2F2F2')])
    ]))
    
    story.append(student_table)
    story.append(Spacer(1, 0.5*inch))
    
    # Footer
    footer_text = f"This report was automatically generated by Attendance Report Generator on {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    story.append(Paragraph(footer_text, ParagraphStyle('Footer', parent=styles['Normal'], fontSize=8, textColor=colors.grey)))
    
    doc.build(story)


def generate_ai_analysis(summary, student_stats):
    """
    Generate AI-powered attendance analysis using OpenAI.
    
    Args:
        summary: Dictionary with summary statistics
        student_stats: List of student statistics
        
    Returns:
        String with AI-generated analysis
    """
    api_key = os.environ.get('OPENAI_API_KEY')
    if not api_key:
        return "AI analysis not available. Please set OPENAI_API_KEY in your environment variables."
    
    try:
        client = openai.OpenAI(api_key=api_key)
        
        prompt = f"""
        Generate a brief attendance analysis based on the following statistics:
        
        Total Students: {summary['total_students']}
        Average Attendance: {summary['average_attendance']}%
        Highest Attendance: {summary['highest_attendance']}%
        Lowest Attendance: {summary['lowest_attendance']}%
        Students Below 75%: {summary['students_below_75']}
        
        Provide a concise analysis (2-3 sentences) about the overall attendance situation.
        """
        
        response = client.chat.completions.create(
            model="gpt-3.5-turbo",
            messages=[
                {"role": "system", "content": "You are an attendance analyst providing concise insights."},
                {"role": "user", "content": prompt}
            ],
            max_tokens=150,
            temperature=0.7
        )
        
        return response.choices[0].message.content.strip()
    
    except Exception as e:
        return f"AI analysis error: {str(e)}"


def generate_personalized_remarks(student_stats):
    """
    Generate AI-powered personalized remarks for each student.
    
    Args:
        student_stats: List of student statistics
        
    Returns:
        Dictionary mapping student names to personalized remarks
    """
    api_key = os.environ.get('OPENAI_API_KEY')
    if not api_key:
        return {student['Student Name']: "AI remarks not available. Please set OPENAI_API_KEY." for student in student_stats}
    
    personalized_remarks = {}
    
    try:
        client = openai.OpenAI(api_key=api_key)
        
        for student in student_stats:
            prompt = f"""
            Generate a brief personalized attendance remark for a student with the following details:
            
            Name: {student['Student Name']}
            Attendance Percentage: {student['Attendance %']}%
            Remark: {student['Remark']}
            Present: {student['Present']} days
            Absent: {student['Absent']} days
            
            Provide a single encouraging sentence (max 20 words).
            """
            
            response = client.chat.completions.create(
                model="gpt-3.5-turbo",
                messages=[
                    {"role": "system", "content": "You generate brief, encouraging attendance remarks."},
                    {"role": "user", "content": prompt}
                ],
                max_tokens=50,
                temperature=0.8
            )
            
            personalized_remarks[student['Student Name']] = response.choices[0].message.content.strip()
    
    except Exception as e:
        return {student['Student Name']: f"AI error: {str(e)}" for student in student_stats}
    
    return personalized_remarks


@app.route('/')
def index():
    """Render the main page."""
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_file():
    """Handle Excel file upload and processing."""
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400
    
    file = request.files['file']
    
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    
    if not allowed_file(file.filename):
        return jsonify({'error': 'Invalid file type. Please upload an Excel file (.xlsx or .xls)'}), 400
    
    try:
        # Save uploaded file
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        # Read Excel file
        df = pd.read_excel(filepath)
        
        # Validate file
        is_valid, message = validate_excel_file(df)
        if not is_valid:
            return jsonify({'error': message}), 400
        
        if df.empty:
            return jsonify({'error': 'The uploaded file is empty'}), 400
        
        # Process attendance data
        processed_data = process_attendance_data(df)
        
        # Generate Excel report
        excel_filename = f"attendance_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        excel_path = os.path.join(app.config['GENERATED_FOLDER'], excel_filename)
        generate_excel_report(processed_data['student_stats'], processed_data['summary'], excel_path)
        
        # Generate PDF report
        pdf_filename = f"attendance_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
        pdf_path = os.path.join(app.config['GENERATED_FOLDER'], pdf_filename)
        organization_name = request.form.get('organization_name', 'Your Organization')
        generate_pdf_report(processed_data['student_stats'], processed_data['summary'], pdf_path, organization_name)
        
        # Generate AI analysis
        ai_analysis = generate_ai_analysis(processed_data['summary'], processed_data['student_stats'])
        
        # Generate personalized remarks
        personalized_remarks = generate_personalized_remarks(processed_data['student_stats'])
        
        # Clean up uploaded file
        os.remove(filepath)
        
        return jsonify({
            'success': True,
            'student_stats': processed_data['student_stats'],
            'summary': processed_data['summary'],
            'excel_filename': excel_filename,
            'pdf_filename': pdf_filename,
            'ai_analysis': ai_analysis,
            'personalized_remarks': personalized_remarks
        })
    
    except Exception as e:
        return jsonify({'error': f'Error processing file: {str(e)}'}), 500


@app.route('/download/<filename>')
def download_file(filename):
    """Download generated report file."""
    try:
        filepath = os.path.join(app.config['GENERATED_FOLDER'], filename)
        if os.path.exists(filepath):
            return send_file(filepath, as_attachment=True)
        else:
            return jsonify({'error': 'File not found'}), 404
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/statistics')
def statistics():
    """Render statistics page with sample data."""
    return render_template('statistics.html')


if __name__ == '__main__':
    debug_mode = os.environ.get('FLASK_DEBUG', 'False') == 'True'
    port = int(os.environ.get('PORT', 5001))
    app.run(debug=debug_mode, host='0.0.0.0', port=port)
