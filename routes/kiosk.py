from flask import Blueprint, render_template, request, redirect, url_for, flash
from database import get_db_connection
from datetime import datetime, date

kiosk_bp = Blueprint('kiosk', __name__)

@kiosk_bp.route('/punch', methods=['GET', 'POST'])
def punch():
    if request.method == 'POST':
        # Handle manual input only
        employee_id = request.form.get('employee_id', '').strip().upper()
        
        if not employee_id:
            flash('Employee ID is required', 'danger')
            return render_template('kiosk/punch.html')
        
        conn = get_db_connection()
        # Search by employee_id
        employee = conn.execute('''SELECT * FROM employees 
                                  WHERE employee_id = ? 
                                  AND status = "Active"''',
                               (employee_id,)).fetchone()
        
        if not employee:
            flash('Employee ID not found or inactive', 'danger')
            conn.close()
            return render_template('kiosk/punch.html')
        
        today = date.today().strftime('%Y-%m-%d')
        now_time = datetime.now().strftime('%H:%M:%S')
        
        # Check if there's already an attendance record for today
        attendance_record = conn.execute('''
            SELECT id, time_in, time_out FROM attendance 
            WHERE employee_ref = ? AND date = ?
        ''', (employee['id'], today)).fetchone()
        
        if not attendance_record:
            # Time-in
            conn.execute('INSERT INTO attendance(employee_ref, date, time_in) VALUES(?,?,?)',
                        (employee['id'], today, now_time))
            conn.commit()
            message = f"✅ TIME-IN recorded at {now_time}"
            message_type = "success"
        else:
            if not attendance_record['time_out']:
                # Time-out
                conn.execute('UPDATE attendance SET time_out = ? WHERE id = ?', 
                           (now_time, attendance_record['id']))
                conn.commit()
                message = f"✅ TIME-OUT recorded at {now_time}"
                message_type = "success"
            else:
                message = "ℹ️ Already timed in and out today"
                message_type = "info"
        
        conn.close()
        
        return render_template('kiosk/punch.html',
                             employee=employee,
                             message=message,
                             message_type=message_type,
                             time_in=attendance_record['time_in'] if attendance_record else now_time,
                             time_out=attendance_record['time_out'] if attendance_record and attendance_record['time_out'] else (now_time if attendance_record else None))
    
    return render_template('kiosk/punch.html')
