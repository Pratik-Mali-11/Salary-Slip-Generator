import os
import io
import uuid
import datetime
import zipfile
import sys
import openpyxl
from flask import Flask, request, render_template, redirect, url_for, send_file, flash, session, jsonify

def resource_path(relative_path):
    """Get absolute path to resource, works for dev and for PyInstaller"""
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

app = Flask(__name__, template_folder=resource_path('templates'), static_folder=resource_path('static'))
app.secret_key = 'edgelabs_salary_slip_generator_secure_secret_key_constant'

def session_expired_error(title, message):
    return f"""
    <html>
    <head>
        <title>{title}</title>
        <link href="https://fonts.googleapis.com/css2?family=Outfit:wght@500;600&family=Inter:wght@400;500&display=swap" rel="stylesheet">
        <style>
            body {{
                font-family: 'Inter', sans-serif;
                background-color: #0a0e1a;
                background-image: 
                    radial-gradient(at 10% 20%, rgba(124, 58, 237, 0.12) 0px, transparent 50%),
                    radial-gradient(at 90% 80%, rgba(6, 182, 212, 0.12) 0px, transparent 50%);
                color: #f3f4f6;
                display: flex;
                flex-direction: column;
                align-items: center;
                justify-content: center;
                height: 100vh;
                margin: 0;
            }}
            .card {{
                background: rgba(18, 24, 43, 0.85);
                backdrop-filter: blur(16px);
                border: 1px solid rgba(255, 255, 255, 0.08);
                border-radius: 18px;
                padding: 3rem;
                box-shadow: 0 10px 30px rgba(0, 0, 0, 0.5);
                max-width: 480px;
                text-align: center;
                position: relative;
            }}
            .card::before {{
                content: '';
                position: absolute;
                top: 0; left: 0; right: 0;
                height: 3px;
                background: linear-gradient(90deg, #7c3aed, #06b6d4);
                border-radius: 18px 18px 0 0;
            }}
            h2 {{
                font-family: 'Outfit', sans-serif;
                color: #f43f5e;
                margin-top: 0;
                margin-bottom: 1rem;
                font-size: 1.8rem;
            }}
            p {{
                color: #9ca3af;
                line-height: 1.6;
                margin-bottom: 2rem;
                font-size: 0.95rem;
            }}
            .btn {{
                display: inline-block;
                background: linear-gradient(135deg, #7c3aed, #6d28d9);
                color: white;
                padding: 0.75rem 2rem;
                font-size: 0.95rem;
                font-weight: 600;
                border-radius: 10px;
                text-decoration: none;
                box-shadow: 0 4px 15px rgba(124, 58, 237, 0.35);
                transition: all 0.3s ease;
            }}
            .btn:hover {{
                transform: translateY(-2px);
                box-shadow: 0 6px 20px rgba(124, 58, 237, 0.5);
                filter: brightness(1.1);
            }}
        </style>
    </head>
    <body>
        <div class="card">
            <h2>{title}</h2>
            <p>{message}</p>
            <a href="/" class="btn">Go back to Homepage</a>
        </div>
    </body>
    </html>
    """, 404

UPLOAD_FOLDER = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

TEMPLATE_PATH = resource_path('final.xlsx')

def number_to_words(num):
    """
    Converts a number into its verbal representation in the Indian English numbering format.
    Example: 79231 -> Rupees Seventy Nine Thousand Two Hundred Thirty One Only
    """
    if num is None:
        return 'Rupees Zero Only'
    try:
        num = int(round(float(num)))
    except (ValueError, TypeError):
        return 'Rupees Zero Only'
        
    if num == 0:
        return 'Rupees Zero Only'
        
    units = ['', 'One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight', 'Nine', 'Ten', 
             'Eleven', 'Twelve', 'Thirteen', 'Fourteen', 'Fifteen', 'Sixteen', 'Seventeen', 'Eighteen', 'Nineteen']
    tens = ['', '', 'Twenty', 'Thirty', 'Forty', 'Fifty', 'Sixty', 'Seventy', 'Eighty', 'Ninety']
    
    def convert_below_thousand(n):
        if n < 20:
            return units[n]
        elif n < 100:
            return tens[n // 10] + (' ' + units[n % 10] if n % 10 != 0 else '')
        else:
            return units[n // 100] + ' Hundred' + (' ' + convert_below_thousand(n % 100) if n % 100 != 0 else '')

    def convert_to_words(n):
        if n == 0:
            return ''
            
        parts = []
        # Crores (1,00,00,000)
        crore = n // 10000000
        if crore > 0:
            parts.append(convert_below_thousand(crore) + ' Crore')
            n %= 10000000
            
        # Lakhs (10,00,000)
        lakh = n // 100000
        if lakh > 0:
            parts.append(convert_below_thousand(lakh) + ' Lakh')
            n %= 100000
            
        # Thousands (1,000)
        thousand = n // 1000
        if thousand > 0:
            parts.append(convert_below_thousand(thousand) + ' Thousand')
            n %= 1000
            
        # Remaining below 1000
        if n > 0:
            parts.append(convert_below_thousand(n))
            
        return ' '.join(parts)

    words = convert_to_words(num)
    return f'Rupees {words} Only'

def clean_numeric(val):
    if val is None:
        return 0
    if isinstance(val, (int, float)):
        return val
    try:
        s = str(val).strip().replace(',', '')
        if not s:
            return 0
        if '.' in s:
            return float(s)
        return int(s)
    except Exception:
        return 0

def clean_date(val):
    if val is None:
        return ''
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime('%d-%m-%Y')
    return str(val).strip()

def get_month_str(val):
    if val is None:
        return 'N/A'
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime('%B-%Y')
    return str(val).strip()

def parse_base_sheet(filepath):
    """
    Parses the base salary sheet, automatically identifying headers
    and mapping all employees.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    
    # Extract headers
    col_mapping = {}
    current_main = None
    for col in range(1, ws.max_column + 1):
        val2 = ws.cell(2, col).value
        if val2 is not None:
            current_main = str(val2).strip()
        val3 = ws.cell(3, col).value
        sub_h = str(val3).strip() if val3 is not None else ''
        col_mapping[col] = (current_main, sub_h)
        
    def find_col_idx(sub_name, main_name=None):
        for col_idx, (main_h, sub_h) in col_mapping.items():
            if sub_h.lower().strip() == sub_name.lower().strip() or \
               sub_name.lower().strip() in [s.lower().strip() for s in [sub_h, sub_h.replace('.', ''), sub_h.replace('/', ' '), sub_h.replace('-', ' ')]]:
                if main_name:
                    if main_h is None:
                        continue
                    if main_name.lower().strip() == 'salary of month actual':
                        if main_h.lower().strip().startswith('salary of'):
                            return col_idx
                    elif main_name.lower().strip() == 'actual salary':
                        if main_h.lower().strip() == 'actual salary':
                            return col_idx
                    elif main_name.lower().strip() == main_h.lower().strip():
                        return col_idx
                else:
                    return col_idx
        return None

    # Get index mapping for important columns
    idx_map = {
        'emp_code': find_col_idx('Emp Code'),
        'emp_name': find_col_idx('Employee Name'),
        'designation': find_col_idx('Designation'),
        'department': find_col_idx('Department'),
        'hq': find_col_idx('H.Q.'),
        'pan': find_col_idx('PAN No'),
        'pf_deduction': find_col_idx('PF', 'salary of month actual'), # Under actual salary section
        'total_deductions': find_col_idx('Ttl Ded', 'salary of month actual'),
        'epf_no': find_col_idx('PF NO', 'salary of month actual'),
        'doj': find_col_idx('Date of Joining'),
        'days_in_month': find_col_idx('Days in Month', 'ATTENDANCE DETAILS'),
        'absent_days': find_col_idx('Absent Days', 'ATTENDANCE DETAILS'),
        'paid_days': find_col_idx('Paid Days', 'ATTENDANCE DETAILS'),
        'uan': find_col_idx('UAN NO', 'salary of month actual'),
        'esic_no': find_col_idx('ESIC No.', 'salary of month actual'),
        'bank_ac': find_col_idx('Bank Ac No', 'salary of month actual'),
        'bank_name': find_col_idx('Bank Name', 'salary of month actual'),
        'payment_mode': find_col_idx('Payment Mode', 'salary of month actual'),
        'unit': find_col_idx('Unit'),
        'month': find_col_idx('Month'),
        
        # Gross columns (from ACTUAL SALARY section)
        'gross_basic': find_col_idx('Basic', 'actual salary'),
        'gross_hra': find_col_idx('HRA', 'actual salary'),
        'gross_adhoc': find_col_idx('Adhoc', 'actual salary'),
        'gross_special': find_col_idx('Special Allow', 'actual salary'),
        'gross_earning': find_col_idx('Gross Earning', 'actual salary'),
        
        # Actual columns (from SALARY OF MONTH section)
        'actual_basic': find_col_idx('Basic', 'salary of month actual'),
        'actual_hra': find_col_idx('HRA', 'salary of month actual'),
        'actual_adhoc': find_col_idx('Adhoc', 'salary of month actual'),
        'actual_special': find_col_idx('Special Allow', 'salary of month actual'),
        'actual_earning': find_col_idx('Gross Earning', 'salary of month actual'),
        
        # Deductions
        'pt': find_col_idx('PT', 'salary of month actual'),
        'tds': find_col_idx('TDS', 'salary of month actual'),
        'net_pay': None # Will dynamically find column starting with 'Net Pay'
    }
    
    # Dynamically find the Net Pay column
    for col_idx, (main_h, sub_h) in col_mapping.items():
        if sub_h.lower().strip().startswith('net pay'):
            idx_map['net_pay'] = col_idx
            break
            
    # Extract employee rows
    employees = []
    # Data starts from row 4
    for r in range(4, ws.max_row + 1):
        emp_code = ws.cell(r, idx_map['emp_code']).value if idx_map['emp_code'] else None
        emp_name = ws.cell(r, idx_map['emp_name']).value if idx_map['emp_name'] else None
        
        # Skip if no code or name (empty row or total row)
        if emp_code is None or emp_name is None:
            continue
            
        emp_data = {}
        for key, idx in idx_map.items():
            if idx:
                val = ws.cell(r, idx).value
                emp_data[key] = val
            else:
                emp_data[key] = None
        
        # Format some values for easy displaying in list
        emp_data['row_num'] = r
        emp_data['display_code'] = str(emp_code)
        emp_data['display_name'] = str(emp_name).strip()
        emp_data['display_month'] = get_month_str(emp_data.get('month'))
        emp_data['display_net_pay'] = clean_numeric(emp_data.get('net_pay'))
        employees.append(emp_data)
        
    return employees, idx_map

def populate_template(template_path, emp_data):
    """
    Loads final.xlsx, overwrites corresponding data cells, and returns in-memory bytes.
    """
    wb = openpyxl.load_workbook(template_path)
    ws = wb.active
    
    # Overwrite Month Title in Cell A5
    month_val = emp_data.get('month')
    ws['A5'] = f"Pay Slip for {get_month_str(month_val)}"
    
    # Write metadata
    ws['B6'] = emp_data.get('emp_code')
    ws['E6'] = emp_data.get('pan')
    
    ws['B7'] = emp_data.get('emp_name')
    ws['E7'] = emp_data.get('uan')
    
    ws['B8'] = emp_data.get('designation')
    ws['E8'] = emp_data.get('epf_no')
    
    ws['B9'] = emp_data.get('hq')
    ws['E9'] = emp_data.get('esic_no')
    
    ws['B10'] = clean_date(emp_data.get('doj'))
    ws['E10'] = emp_data.get('bank_ac')
    
    ws['B11'] = emp_data.get('department')
    ws['E11'] = emp_data.get('bank_name')
    
    ws['B12'] = clean_numeric(emp_data.get('days_in_month'))
    ws['E12'] = emp_data.get('payment_mode')
    
    ws['B13'] = clean_numeric(emp_data.get('absent_days')) # LOP Days = Absent Days
    ws['E13'] = emp_data.get('unit')
    
    ws['B14'] = clean_numeric(emp_data.get('paid_days'))
    
    # Gross amounts (Column B)
    ws['B16'] = clean_numeric(emp_data.get('gross_basic'))
    ws['B17'] = clean_numeric(emp_data.get('gross_hra'))
    ws['B18'] = clean_numeric(emp_data.get('gross_adhoc'))
    ws['B19'] = clean_numeric(emp_data.get('gross_special'))
    ws['B20'] = clean_numeric(emp_data.get('gross_earning'))
    
    # Actual amounts (Column C)
    ws['C16'] = clean_numeric(emp_data.get('actual_basic'))
    ws['C17'] = clean_numeric(emp_data.get('actual_hra'))
    ws['C18'] = clean_numeric(emp_data.get('actual_adhoc')) # Maps to Gross adhoc
    ws['C19'] = clean_numeric(emp_data.get('actual_special'))
    ws['C20'] = clean_numeric(emp_data.get('actual_earning'))
    
    # Deductions (Column E)
    ws['E16'] = clean_numeric(emp_data.get('pf_deduction'))
    ws['E17'] = clean_numeric(emp_data.get('pt'))
    ws['E18'] = clean_numeric(emp_data.get('tds'))
    ws['E20'] = clean_numeric(emp_data.get('total_deductions'))
    ws['E21'] = clean_numeric(emp_data.get('net_pay'))
    
    # Net Amount in words in cell B22
    net_val = clean_numeric(emp_data.get('net_pay'))
    ws['B22'] = number_to_words(net_val)
    
    # Stream file to bytes
    out_io = io.BytesIO()
    wb.save(out_io)
    out_io.seek(0)
    return out_io

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        flash('No file part in the request', 'danger')
        return redirect(url_for('index'))
        
    file = request.files['file']
    if file.filename == '':
        flash('No selected file', 'danger')
        return redirect(url_for('index'))
        
    if file and file.filename.endswith(('.xlsx', '.xls')):
        # Save file to a unique location
        session_id = str(uuid.uuid4())
        filename = f"{session_id}_base.xlsx"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        # Cache file path in session
        session['uploaded_file_path'] = filepath
        
        try:
            # Parse Excel sheet
            employees, _ = parse_base_sheet(filepath)
            
            flash(f"Successfully processed base sheet! Found {len(employees)} employees.", "success")
            return jsonify({
                'success': True,
                'employees': employees
            })
        except Exception as e:
            # Clean up on error
            if os.path.exists(filepath):
                os.remove(filepath)
            return jsonify({
                'success': False,
                'error': f"Error parsing Excel: {str(e)}"
            })
            
    return jsonify({
        'success': False,
        'error': "Invalid file format. Please upload a .xlsx or .xls file."
    })

@app.route('/slip/<int:row_num>')
def view_slip(row_num):
    filepath = session.get('uploaded_file_path')
    if not filepath or not os.path.exists(filepath):
        return session_expired_error(
            "Session Expired",
            "Your uploaded salary sheet session has expired or the server restarted. Please return to the homepage and upload your Excel file again."
        )
        
    try:
        employees, _ = parse_base_sheet(filepath)
        emp_data = next((emp for emp in employees if emp['row_num'] == row_num), None)
        if not emp_data:
            return session_expired_error(
                "Record Not Found",
                "The requested employee record could not be found in the parsed base sheet. Please try re-uploading."
            )
            
        def f_curr(v):
            val = clean_numeric(v)
            return f"{val:,.2f}"

        formatted_data = {
            'emp': emp_data,
            'display_month': get_month_str(emp_data.get('month')),
            'doj_str': clean_date(emp_data.get('doj')),
            'days_in_month': clean_numeric(emp_data.get('days_in_month')),
            'absent_days': clean_numeric(emp_data.get('absent_days')),
            'paid_days': clean_numeric(emp_data.get('paid_days')),
            
            # Earnings
            'gross_basic': f_curr(emp_data.get('gross_basic')),
            'gross_hra': f_curr(emp_data.get('gross_hra')),
            'gross_adhoc': f_curr(emp_data.get('gross_adhoc')),
            'gross_special': f_curr(emp_data.get('gross_special')),
            'gross_earning': f_curr(emp_data.get('gross_earning')),
            
            'actual_basic': f_curr(emp_data.get('actual_basic')),
            'actual_hra': f_curr(emp_data.get('actual_hra')),
            'actual_adhoc': f_curr(emp_data.get('actual_adhoc')),
            'actual_special': f_curr(emp_data.get('actual_special')),
            'actual_earning': f_curr(emp_data.get('actual_earning')),
            
            # Deductions
            'pf_deduction': f_curr(emp_data.get('pf_deduction')),
            'pt': f_curr(emp_data.get('pt')),
            'tds': f_curr(emp_data.get('tds')),
            'total_deductions': f_curr(emp_data.get('total_deductions')),
            'net_pay': f_curr(emp_data.get('net_pay')),
            
            'amount_in_words': number_to_words(clean_numeric(emp_data.get('net_pay'))),
            'safe_name': "".join([c if c.isalnum() else "_" for c in emp_data['display_name']])
        }
        
        return render_template('slip.html', **formatted_data)
    except Exception as e:
        return f"Error generating preview: {str(e)}"

@app.route('/download/<int:row_num>')
def download_slip(row_num):
    filepath = session.get('uploaded_file_path')
    if not filepath or not os.path.exists(filepath):
        return session_expired_error(
            "Session Expired",
            "Your uploaded salary sheet session has expired. Please re-upload your Excel file on the homepage."
        )
        
    try:
        employees, _ = parse_base_sheet(filepath)
        emp_data = next((emp for emp in employees if emp['row_num'] == row_num), None)
        if not emp_data:
            return session_expired_error(
                "Record Not Found",
                "The requested employee record could not be found. Please try re-uploading."
            )
            
        # Check template existence
        if not os.path.exists(TEMPLATE_PATH):
            return f"Template file final.xlsx not found at {TEMPLATE_PATH}. Please make sure it is in the workspace directory."
            
        # Populated Excel stream
        excel_stream = populate_template(TEMPLATE_PATH, emp_data)
        
        # Construct filename
        safe_name = "".join([c if c.isalnum() else "_" for c in emp_data['display_name']])
        filename = f"Salary_Slip_{emp_data['display_code']}_{safe_name}.xlsx"
        
        return send_file(
            excel_stream,
            as_attachment=True,
            download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return f"Error generating salary slip: {str(e)}"

@app.route('/download-all')
def download_all():
    filepath = session.get('uploaded_file_path')
    if not filepath or not os.path.exists(filepath):
        return session_expired_error(
            "Session Expired",
            "Your uploaded salary sheet session has expired. Please re-upload your Excel file on the homepage."
        )
        
    try:
        employees, _ = parse_base_sheet(filepath)
        if not employees:
            return "No employee data available."
            
        if not os.path.exists(TEMPLATE_PATH):
            return "Template final.xlsx not found."
            
        # Create an in-memory zip file
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
            for emp_data in employees:
                # Generate populated excel
                excel_stream = populate_template(TEMPLATE_PATH, emp_data)
                
                # Construct filename
                safe_name = "".join([c if c.isalnum() else "_" for c in emp_data['display_name']])
                filename = f"Salary_Slip_{emp_data['display_code']}_{safe_name}.xlsx"
                
                # Write to zip
                zip_file.writestr(filename, excel_stream.getvalue())
                
        zip_buffer.seek(0)
        
        # Format zip file name based on month of first employee
        month_str = employees[0]['display_month']
        zip_filename = f"Salary_Slips_Excel_{month_str}.zip"
        
        return send_file(
            zip_buffer,
            as_attachment=True,
            download_name=zip_filename,
            mimetype="application/zip"
        )
    except Exception as e:
        return f"Error packaging files into ZIP: {str(e)}"

@app.route('/download-all-pdfs')
def download_all_pdfs():
    filepath = session.get('uploaded_file_path')
    if not filepath or not os.path.exists(filepath):
        return session_expired_error(
            "Session Expired",
            "Your uploaded salary sheet session has expired. Please re-upload your Excel file on the homepage."
        )
        
    try:
        employees, _ = parse_base_sheet(filepath)
        if not employees:
            return "No employee data available."
            
        # Create an in-memory zip file
        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zip_file:
            for emp_data in employees:
                # Prepare data for slip template
                def f_curr(v):
                    val = clean_numeric(v)
                    return f"{val:,.2f}"
                
                formatted_data = {
                    'emp': emp_data,
                    'display_month': get_month_str(emp_data.get('month')),
                    'doj_str': clean_date(emp_data.get('doj')),
                    'days_in_month': clean_numeric(emp_data.get('days_in_month')),
                    'absent_days': clean_numeric(emp_data.get('absent_days')),
                    'paid_days': clean_numeric(emp_data.get('paid_days')),
                    'gross_basic': f_curr(emp_data.get('gross_basic')),
                    'gross_hra': f_curr(emp_data.get('gross_hra')),
                    'gross_adhoc': f_curr(emp_data.get('gross_adhoc')),
                    'gross_special': f_curr(emp_data.get('gross_special')),
                    'gross_earning': f_curr(emp_data.get('gross_earning')),
                    'actual_basic': f_curr(emp_data.get('actual_basic')),
                    'actual_hra': f_curr(emp_data.get('actual_hra')),
                    'actual_adhoc': f_curr(emp_data.get('actual_adhoc')),
                    'actual_special': f_curr(emp_data.get('actual_special')),
                    'actual_earning': f_curr(emp_data.get('actual_earning')),
                    'pf_deduction': f_curr(emp_data.get('pf_deduction')),
                    'pt': f_curr(emp_data.get('pt')),
                    'tds': f_curr(emp_data.get('tds')),
                    'total_deductions': f_curr(emp_data.get('total_deductions')),
                    'net_pay': f_curr(emp_data.get('net_pay')),
                    'amount_in_words': number_to_words(clean_numeric(emp_data.get('net_pay'))),
                    'safe_name': "".join([c if c.isalnum() else "_" for c in emp_data['display_name']])
                }
                
                # Render the HTML
                html_content = render_template('slip.html', **formatted_data)
                
                # Generate PDF with WeasyPrint
                pdf_buffer = io.BytesIO()
                HTML(string=html_content).write_pdf(pdf_buffer)
                pdf_buffer.seek(0)
                
                # Construct filename
                safe_name = formatted_data['safe_name']
                filename = f"Salary_Slip_{emp_data['display_code']}_{safe_name}.pdf"
                
                # Write to zip
                zip_file.writestr(filename, pdf_buffer.getvalue())
                
        zip_buffer.seek(0)
        
        # Format zip file name based on month of first employee
        month_str = employees[0]['display_month']
        zip_filename = f"Salary_Slips_PDF_{month_str}.zip"
        
        return send_file(
            zip_buffer,
            as_attachment=True,
            download_name=zip_filename,
            mimetype="application/zip"
        )
    except Exception as e:
        return f"Error packaging PDFs into ZIP: {str(e)}"

import webbrowser
import threading
import time

def open_browser():
    time.sleep(1)  # Wait for server to start
    webbrowser.open('http://127.0.0.1:5000')

if __name__ == '__main__':
    # Start browser in a separate thread
    threading.Thread(target=open_browser, daemon=True).start()
    app.run(debug=False, host='127.0.0.1', port=5000)
