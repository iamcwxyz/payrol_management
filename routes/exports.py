from flask import Blueprint, request, session, make_response
from auth import login_required, role_required
import database
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter
import io
from datetime import datetime

exports_bp = Blueprint('exports', __name__)

@exports_bp.route('/export/employees')
@login_required
@role_required(['Admin', 'HR'])
def export_employees():
    conn = database.get_db_connection()
    c = conn.cursor()
    c.execute("""
        SELECT employee_id, name, department, position, salary_rate, role, status
        FROM employees 
        ORDER BY employee_id
    """)
    employees = c.fetchall()
    conn.close()
    
    # Create workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Employee Directory"
    
    # Add header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2F4F4F", end_color="2F4F4F", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Headers
    headers = ["Employee ID", "Full Name", "Department", "Position", "Daily Rate (₱)", "Role", "Status"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    # Add data
    for row, emp in enumerate(employees, 2):
        ws.cell(row=row, column=1, value=emp['employee_id'])
        ws.cell(row=row, column=2, value=emp['name'])
        ws.cell(row=row, column=3, value=emp['department'])
        ws.cell(row=row, column=4, value=emp['position'])
        ws.cell(row=row, column=5, value=f"₱{emp['salary_rate']:.2f}")
        ws.cell(row=row, column=6, value=emp['role'])
        ws.cell(row=row, column=7, value=emp['status'])
    
    # Save to memory
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    filename = f"Employee_Directory_{timestamp}.xlsx"
    
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename={filename}'
    
    return response

@exports_bp.route('/export/attendance')
@login_required
@role_required(['Admin', 'HR'])
def export_attendance():
    start_date = request.args.get('start_date', '')
    end_date = request.args.get('end_date', '')
    
    conn = database.get_db_connection()
    c = conn.cursor()
    
    if start_date and end_date:
        c.execute("""
            SELECT e.employee_id, e.name, e.department, e.position,
                   a.date, a.time_in, a.time_out,
                   CASE 
                       WHEN a.time_in IS NOT NULL AND a.time_out IS NOT NULL 
                       THEN printf('%.2f', (strftime('%s', a.time_out) - strftime('%s', a.time_in)) / 3600.0)
                       ELSE 'Incomplete'
                   END as hours_worked
            FROM attendance a
            JOIN employees e ON a.employee_ref = e.id
            WHERE a.date BETWEEN ? AND ?
            ORDER BY a.date DESC, e.employee_id
        """, (start_date, end_date))
    else:
        c.execute("""
            SELECT e.employee_id, e.name, e.department, e.position,
                   a.date, a.time_in, a.time_out,
                   CASE 
                       WHEN a.time_in IS NOT NULL AND a.time_out IS NOT NULL 
                       THEN printf('%.2f', (strftime('%s', a.time_out) - strftime('%s', a.time_in)) / 3600.0)
                       ELSE 'Incomplete'
                   END as hours_worked
            FROM attendance a
            JOIN employees e ON a.employee_ref = e.id
            ORDER BY a.date DESC, e.employee_id
            LIMIT 1000
        """)
    
    attendance_data = c.fetchall()
    conn.close()
    
    # Create workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance Report"
    
    # Add header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Headers
    headers = ["Employee ID", "Name", "Department", "Position", "Date", "Time In", "Time Out", "Hours Worked"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    # Add data
    for row, record in enumerate(attendance_data, 2):
        ws.cell(row=row, column=1, value=record['employee_id'])
        ws.cell(row=row, column=2, value=record['name'])
        ws.cell(row=row, column=3, value=record['department'])
        ws.cell(row=row, column=4, value=record['position'])
        ws.cell(row=row, column=5, value=record['date'])
        ws.cell(row=row, column=6, value=record['time_in'] or 'N/A')
        ws.cell(row=row, column=7, value=record['time_out'] or 'N/A')
        ws.cell(row=row, column=8, value=record['hours_worked'])
    
    # Save to memory
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    date_range = f"_{start_date}_to_{end_date}" if start_date and end_date else ""
    filename = f"Attendance_Report{date_range}_{timestamp}.xlsx"
    
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename={filename}'
    
    return response

@exports_bp.route('/export/leaves')
@login_required
@role_required(['Admin', 'HR'])
def export_leaves():
    status_filter = request.args.get('status', '')
    
    conn = database.get_db_connection()
    c = conn.cursor()
    
    if status_filter:
        c.execute("""
            SELECT e.employee_id, e.name, e.department, e.position,
                   l.type, l.duration, l.start_date, l.end_date, l.reason, l.status
            FROM leaves l
            JOIN employees e ON l.employee_ref = e.id
            WHERE l.status = ?
            ORDER BY l.start_date DESC
        """, (status_filter,))
    else:
        c.execute("""
            SELECT e.employee_id, e.name, e.department, e.position,
                   l.type, l.duration, l.start_date, l.end_date, l.reason, l.status
            FROM leaves l
            JOIN employees e ON l.employee_ref = e.id
            ORDER BY l.start_date DESC
        """)
    
    leaves_data = c.fetchall()
    conn.close()
    
    # Create workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Leave Requests"
    
    # Add header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="D35400", end_color="D35400", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Headers
    headers = ["Employee ID", "Name", "Department", "Position", "Leave Type", "Duration", "Start Date", "End Date", "Reason", "Status"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    # Add data
    for row, record in enumerate(leaves_data, 2):
        ws.cell(row=row, column=1, value=record['employee_id'])
        ws.cell(row=row, column=2, value=record['name'])
        ws.cell(row=row, column=3, value=record['department'])
        ws.cell(row=row, column=4, value=record['position'])
        ws.cell(row=row, column=5, value=record['type'])
        ws.cell(row=row, column=6, value=record['duration'])
        ws.cell(row=row, column=7, value=record['start_date'])
        ws.cell(row=row, column=8, value=record['end_date'])
        ws.cell(row=row, column=9, value=record['reason'])
        ws.cell(row=row, column=10, value=record['status'])
    
    # Save to memory
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    status_suffix = f"_{status_filter}" if status_filter else ""
    filename = f"Leave_Requests{status_suffix}_{timestamp}.xlsx"
    
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename={filename}'
    
    return response

@exports_bp.route('/export/applicants')
@login_required
@role_required(['Admin', 'HR'])
def export_applicants():
    status_filter = request.args.get('status', '')
    
    conn = database.get_db_connection()
    c = conn.cursor()
    
    if status_filter:
        c.execute("""
            SELECT application_id, full_name, email, phone, address, position_applied,
                   work_experience, education, skills, status, applied_date
            FROM applications
            WHERE status = ?
            ORDER BY applied_date DESC
        """, (status_filter,))
    else:
        c.execute("""
            SELECT application_id, full_name, email, phone, address, position_applied,
                   work_experience, education, skills, status, applied_date
            FROM applications
            ORDER BY applied_date DESC
        """)
    
    applicants_data = c.fetchall()
    conn.close()
    
    # Create workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Job Applications"
    
    # Add header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="27AE60", end_color="27AE60", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Headers
    headers = ["Application ID", "Full Name", "Email", "Phone", "Address", "Position Applied", "Work Experience", "Education", "Skills", "Status", "Applied Date"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        ws.column_dimensions[get_column_letter(col)].width = 20
    
    # Add data
    for row, record in enumerate(applicants_data, 2):
        ws.cell(row=row, column=1, value=record['application_id'])
        ws.cell(row=row, column=2, value=record['full_name'])
        ws.cell(row=row, column=3, value=record['email'])
        ws.cell(row=row, column=4, value=record['phone'])
        ws.cell(row=row, column=5, value=record['address'])
        ws.cell(row=row, column=6, value=record['position_applied'])
        ws.cell(row=row, column=7, value=record['work_experience'])
        ws.cell(row=row, column=8, value=record['education'])
        ws.cell(row=row, column=9, value=record['skills'])
        ws.cell(row=row, column=10, value=record['status'])
        ws.cell(row=row, column=11, value=record['applied_date'])
    
    # Save to memory
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    status_suffix = f"_{status_filter}" if status_filter else ""
    filename = f"Job_Applications{status_suffix}_{timestamp}.xlsx"
    
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename={filename}'
    
    return response

@exports_bp.route('/export/payroll')
@login_required
@role_required(['Admin', 'HR'])
def export_payroll():
    period = request.args.get('period', '')
    
    conn = database.get_db_connection()
    c = conn.cursor()
    
    if period:
        c.execute("""
            SELECT e.employee_id, e.name, e.department, e.position, 
                   p.period, p.base_salary, p.overtime, p.deductions, p.bonuses, p.net_pay
            FROM payroll p
            JOIN employees e ON p.employee_ref = e.id
            WHERE p.period = ?
            ORDER BY e.employee_id
        """, (period,))
    else:
        c.execute("""
            SELECT e.employee_id, e.name, e.department, e.position, 
                   p.period, p.base_salary, p.overtime, p.deductions, p.bonuses, p.net_pay
            FROM payroll p
            JOIN employees e ON p.employee_ref = e.id
            ORDER BY p.period DESC, e.employee_id
        """)
    
    payroll_data = c.fetchall()
    conn.close()
    
    # Create workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Payroll Report"
    
    # Add header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="8B0000", end_color="8B0000", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Headers
    headers = ["Employee ID", "Name", "Department", "Position", "Period", "Base Salary", "Overtime", "Deductions", "Bonuses", "Net Pay"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        ws.column_dimensions[get_column_letter(col)].width = 15
    
    # Add data
    for row, record in enumerate(payroll_data, 2):
        ws.cell(row=row, column=1, value=record['employee_id'])
        ws.cell(row=row, column=2, value=record['name'])
        ws.cell(row=row, column=3, value=record['department'])
        ws.cell(row=row, column=4, value=record['position'])
        ws.cell(row=row, column=5, value=record['period'])
        ws.cell(row=row, column=6, value=f"₱{record['base_salary']:.2f}")
        ws.cell(row=row, column=7, value=f"₱{record['overtime']:.2f}")
        ws.cell(row=row, column=8, value=f"₱{record['deductions']:.2f}")
        ws.cell(row=row, column=9, value=f"₱{record['bonuses']:.2f}")
        ws.cell(row=row, column=10, value=f"₱{record['net_pay']:.2f}")
    
    # Save to memory
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    period_suffix = f"_{period}" if period else ""
    filename = f"Payroll_Report{period_suffix}_{timestamp}.xlsx"
    
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename={filename}'
    
    return response