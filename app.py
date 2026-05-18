from flask import Flask, request, jsonify, render_template, send_file, make_response
import urllib.parse
from flask_sqlalchemy import SQLAlchemy
from datetime import datetime, timedelta
import pandas as pd
import io
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.worksheet.worksheet import MergedCell

app = Flask(__name__)
import os
basedir = os.path.abspath(os.path.dirname(__file__))
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///' + os.path.join(basedir, 'clock_in.db')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['TEMPLATES_AUTO_RELOAD'] = True

db = SQLAlchemy(app)

class Teacher(db.Model):
    __tablename__ = 'teacher'
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(db.String(50), unique=True, nullable=False)
    department = db.Column(db.String(100), nullable=False)
    name = db.Column(db.String(100), nullable=False)
    
    def to_dict(self):
        return {
            'id': self.id,
            'teacher_id': self.teacher_id,
            'department': self.department,
            'name': self.name
        }

class Calendar(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    date = db.Column(db.Date, nullable=False)
    is_workday = db.Column(db.Boolean, default=True)
    note = db.Column(db.String(200))
    
    def to_dict(self):
        return {
            'id': self.id,
            'date': self.date.strftime('%Y-%m-%d'),
            'is_workday': self.is_workday,
            'note': self.note
        }

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/teachers', methods=['GET'])
def get_teachers():
    department = request.args.get('department')
    if department:
        teachers = Teacher.query.filter_by(department=department).all()
    else:
        teachers = Teacher.query.all()
    return jsonify([t.to_dict() for t in teachers])

@app.route('/teachers', methods=['POST'])
def add_teacher():
    data = request.json
    if Teacher.query.filter_by(teacher_id=data['teacher_id']).first():
        return jsonify({'error': '编号已存在'}), 400
    teacher = Teacher(
        teacher_id=data['teacher_id'],
        department=data['department'],
        name=data['name']
    )
    db.session.add(teacher)
    db.session.commit()
    return jsonify(teacher.to_dict()), 201

@app.route('/teachers/<int:id>', methods=['GET'])
def get_teacher(id):
    teacher = Teacher.query.get(id)
    if not teacher:
        return jsonify({'error': '教师不存在'}), 404
    return jsonify(teacher.to_dict())

@app.route('/teachers/<int:id>', methods=['PUT'])
def update_teacher(id):
    teacher = Teacher.query.get(id)
    if not teacher:
        return jsonify({'error': '教师不存在'}), 404
    data = request.json
    if 'teacher_id' in data and data['teacher_id'] != teacher.teacher_id:
        if Teacher.query.filter_by(teacher_id=data['teacher_id']).first():
            return jsonify({'error': '编号已存在'}), 400
        teacher.teacher_id = data['teacher_id']
    if 'department' in data:
        teacher.department = data['department']
    if 'name' in data:
        teacher.name = data['name']
    db.session.commit()
    return jsonify(teacher.to_dict())

@app.route('/teachers/<int:id>', methods=['DELETE'])
def delete_teacher(id):
    teacher = Teacher.query.get(id)
    if not teacher:
        return jsonify({'error': '教师不存在'}), 404
    db.session.delete(teacher)
    db.session.commit()
    return jsonify({'message': '删除成功'})

@app.route('/teachers/import', methods=['POST'])
def import_teachers():
    if 'file' not in request.files:
        return jsonify({'error': '未选择文件'}), 400
    file = request.files['file']
    if not file.filename.endswith('.xlsx'):
        return jsonify({'error': '请上传xlsx文件'}), 400
    try:
        df = pd.read_excel(file)
        count = 0
        skip_count = 0
        for _, row in df.iterrows():
            try:
                teacher_id = str(row['编号']).strip()
                name = str(row['姓名']).strip()
                department = str(row['教研室']).strip()
                if not teacher_id or not name or not department:
                    skip_count += 1
                    continue
                if Teacher.query.filter_by(teacher_id=teacher_id).first():
                    skip_count += 1
                    continue
                teacher = Teacher(
                    teacher_id=teacher_id,
                    name=name,
                    department=department
                )
                db.session.add(teacher)
                count += 1
            except:
                skip_count += 1
                continue
        db.session.commit()
        return jsonify({'message': f'导入成功', 'count': count, 'skip': skip_count}), 201
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/departments', methods=['GET'])
def get_departments():
    departments = db.session.query(Teacher.department).distinct().all()
    return jsonify([d[0] for d in departments])

@app.route('/teachers/template', methods=['GET'])
def download_teacher_template():
    wb = Workbook()
    ws = wb.active
    ws.title = '教师模板'

    ws['A1'] = '编号'
    ws['B1'] = '姓名'
    ws['C1'] = '教研室'

    ws['A1'].font = Font(name='宋体', size=12, bold=True)
    ws['B1'].font = Font(name='宋体', size=12, bold=True)
    ws['C1'].font = Font(name='宋体', size=12, bold=True)

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 15

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    response = make_response(output.read())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    filename = '教师模板.xlsx'
    encoded_filename = urllib.parse.quote(filename)
    response.headers['Content-Disposition'] = f'attachment; filename="{encoded_filename}"'
    return response

@app.route('/teachers/export', methods=['GET'])
def export_teachers():
    wb = Workbook()
    ws = wb.active
    ws.title = '教师数据'

    ws['A1'] = '编号'
    ws['B1'] = '姓名'
    ws['C1'] = '教研室'

    ws['A1'].font = Font(name='宋体', size=12, bold=True)
    ws['B1'].font = Font(name='宋体', size=12, bold=True)
    ws['C1'].font = Font(name='宋体', size=12, bold=True)

    ws.column_dimensions['A'].width = 12
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 15

    teachers = Teacher.query.all()
    teachers.sort(key=lambda t: int(t.teacher_id))
    row_idx = 2
    for teacher in teachers:
        ws[f'A{row_idx}'] = teacher.teacher_id
        ws[f'B{row_idx}'] = teacher.name
        ws[f'C{row_idx}'] = teacher.department
        row_idx += 1

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    response = make_response(output.read())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    filename = '教师数据.xlsx'
    encoded_filename = urllib.parse.quote(filename)
    response.headers['Content-Disposition'] = f'attachment; filename="{encoded_filename}"'
    return response

@app.route('/calendars', methods=['GET'])
def get_calendars():
    start_date = request.args.get('start_date')
    end_date = request.args.get('end_date')
    calendars = Calendar.query
    if start_date:
        calendars = calendars.filter(Calendar.date >= start_date)
    if end_date:
        calendars = calendars.filter(Calendar.date <= end_date)
    return jsonify([c.to_dict() for c in calendars.all()])

@app.route('/calendars', methods=['POST'])
def add_calendar():
    data = request.json
    if Calendar.query.filter_by(date=data['date']).first():
        return jsonify({'error': '日期已存在'}), 400
    date = datetime.strptime(data['date'], '%Y-%m-%d').date()
    weekday = date.weekday()
    is_weekend = weekday >= 5
    if 'is_workday' in data:
        is_workday = data['is_workday']
    else:
        is_workday = True if is_weekend else False
    calendar = Calendar(
        date=date,
        is_workday=is_workday,
        note=data.get('note', '')
    )
    db.session.add(calendar)
    db.session.commit()
    return jsonify(calendar.to_dict()), 201

@app.route('/calendars/<int:id>', methods=['GET'])
def get_calendar(id):
    calendar = Calendar.query.get(id)
    if not calendar:
        return jsonify({'error': '日历不存在'}), 404
    return jsonify(calendar.to_dict())

@app.route('/calendars/<int:id>', methods=['PUT'])
def update_calendar(id):
    calendar = Calendar.query.get(id)
    if not calendar:
        return jsonify({'error': '日历不存在'}), 404
    data = request.json
    if 'is_workday' in data:
        calendar.is_workday = data['is_workday']
    if 'note' in data:
        calendar.note = data['note']
    db.session.commit()
    return jsonify(calendar.to_dict())

@app.route('/calendars/<int:id>', methods=['DELETE'])
def delete_calendar(id):
    calendar = Calendar.query.get(id)
    if not calendar:
        return jsonify({'error': '日历不存在'}), 404
    db.session.delete(calendar)
    db.session.commit()
    return jsonify({'message': '删除成功'})

@app.route('/calendars/import', methods=['POST'])
def import_calendar():
    if 'file' not in request.files:
        return jsonify({'error': '未选择文件'}), 400
    file = request.files['file']
    if not file.filename.endswith('.xlsx'):
        return jsonify({'error': '请上传xlsx文件'}), 400
    try:
        df = pd.read_excel(file)
        count = 0
        for _, row in df.iterrows():
            try:
                val = row['日期']
                if hasattr(val, 'date'):
                    date = val.date()
                else:
                    date = pd.to_datetime(str(val)).date()
                if not Calendar.query.filter_by(date=date).first():
                    note_val = row['备注'] if pd.notna(row['备注']) else ''
                    note = str(note_val) if note_val else ''
                    calendar = Calendar(
                        date=date,
                        is_workday=True,
                        note=note
                    )
                    db.session.add(calendar)
                    count += 1
            except:
                continue
        db.session.commit()
        return jsonify({'message': f'导入成功', 'count': count}), 201
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/calendars/template', methods=['GET'])
def download_calendar_template():
    wb = Workbook()
    ws = wb.active
    ws.title = '日历模板'

    ws['A1'] = '日期'
    ws['B1'] = '备注'

    ws['A1'].font = Font(name='宋体', size=12, bold=True)
    ws['B1'].font = Font(name='宋体', size=12, bold=True)

    ws.column_dimensions['A'].width = 15
    ws.column_dimensions['B'].width = 20

    today = datetime.now().date()
    year = today.year
    for i in range(7):
        date = datetime(year, 1, 1) + timedelta(days=i)
        ws[f'A{i+2}'] = date.strftime('%Y/%m/%d')
        ws[f'B{i+2}'] = ''

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    response = make_response(output.read())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    filename = '日历模板.xlsx'
    encoded_filename = urllib.parse.quote(filename)
    response.headers['Content-Disposition'] = f'attachment; filename="{encoded_filename}"'
    return response

def generate_excel_report(teacher_ids, weeks):
    all_dates = []
    for week in weeks:
        year, week_num = week.split('-W')
        monday = datetime.strptime(f'{year}-W{week_num}-1', '%G-W%V-%u').date()
        for i in range(7):
            current_date = monday + timedelta(days=i)
            calendar = Calendar.query.filter_by(date=current_date).first()
            if calendar is None:
                if i < 5:
                    all_dates.append(current_date.strftime('%Y-%m-%d'))
            else:
                if calendar.is_workday:
                    all_dates.append(current_date.strftime('%Y-%m-%d'))

    teachers = Teacher.query.filter(Teacher.id.in_(teacher_ids)).all()
    teachers.sort(key=lambda t: int(t.teacher_id))

    wb = Workbook()
    wb.remove(wb.active)

    header_font = Font(name='宋体', size=20, bold=True)
    title_font = Font(name='宋体', size=16, bold=True)
    data_font = Font(name='宋体', size=12, bold=True)
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_alignment = Alignment(horizontal='center', vertical='center')

    for dept in set(t.department for t in teachers):
        ws = wb.create_sheet(title=dept)

        ws.row_dimensions[1].height = 39
        ws.row_dimensions[2].height = 39
        ws.row_dimensions[3].height = 39

        ws.column_dimensions['A'].width = 8.63
        ws.column_dimensions['B'].width = 10.63
        ws.column_dimensions['C'].width = 11.13
        date_col_width = 11.13
        for i in range(len(all_dates)):
            col_letter = chr(68 + i)
            ws.column_dimensions[col_letter].width = date_col_width

        end_col = 3 + len(all_dates)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
        header_cell = ws.cell(row=1, column=1, value='信息工程学院教师考勤表')
        header_cell.font = header_font
        header_cell.alignment = center_alignment
        header_cell.border = Border(
            left=Side(style='none'),
            right=Side(style='none'),
            top=Side(style='none'),
            bottom=Side(style='none')
        )

        titles = ['序号', '姓名', '考勤']
        titles_row3 = ['', '', '类型']
        for i, title in enumerate(titles):
            is_first = i == 0
            cell = ws.cell(row=2, column=i+1, value=title)
            cell.font = title_font
            cell.alignment = center_alignment
            cell.border = Border(
                left=Side(style='thin') if is_first else Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='none')
            )
            cell3 = ws.cell(row=3, column=i+1, value=titles_row3[i])
            cell3.font = title_font
            cell3.alignment = center_alignment
            cell3.border = Border(
                left=Side(style='thin') if is_first else Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='none'),
                bottom=Side(style='thin')
            )

        for col_idx, date in enumerate(all_dates, 4):
            is_last = col_idx == 3 + len(all_dates)
            cell = ws.cell(row=3, column=col_idx, value=int(date.split('-')[2]))
            cell.font = title_font
            cell.alignment = center_alignment
            cell.border = Border(
                left=Side(style='thin'),
                right=Side(style='thin'),
                top=Side(style='none'),
                bottom=Side(style='thin')
            )

        ws.merge_cells(start_row=2, start_column=4, end_row=2, end_column=3 + len(all_dates))
        for col_idx in range(4, 4 + len(all_dates)):
            is_first = col_idx == 4
            is_last = col_idx == 3 + len(all_dates)
            cell = ws.cell(row=2, column=col_idx)
            if col_idx == 4:
                cell.value = f'日期（{all_dates[0][:7]}月）'
            cell.font = title_font
            cell.alignment = center_alignment
            cell.border = Border(
                left=Side(style='thin') if is_first else Side(style='thin'),
                right=Side(style='thin') if is_last else Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )

        dept_teachers = [t for t in teachers if t.department == dept]
        dept_teachers.sort(key=lambda t: int(t.teacher_id))
        row_idx = 4
        for teacher in dept_teachers:
            ws.row_dimensions[row_idx].height = 39
            ws.row_dimensions[row_idx + 1].height = 39

            cell1 = ws.cell(row=row_idx, column=1, value=int(teacher.teacher_id))
            cell1.font = data_font
            cell1.alignment = center_alignment
            cell1.border = border
            cell1_end = ws.cell(row_idx + 1, column=1)
            cell1_end.border = border

            cell2 = ws.cell(row=row_idx, column=2, value=teacher.name)
            cell2.font = data_font
            cell2.alignment = center_alignment
            cell2.border = border
            cell2_end = ws.cell(row_idx + 1, column=2)
            cell2_end.border = border

            cell3 = ws.cell(row=row_idx, column=3, value='签到')
            cell3.font = data_font
            cell3.alignment = center_alignment
            cell3.border = border

            for col_idx in range(4, 4 + len(all_dates)):
                cell = ws.cell(row=row_idx, column=col_idx, value='')
                cell.font = data_font
                cell.alignment = center_alignment
                cell.border = border

            cell_signout = ws.cell(row_idx + 1, column=3, value='签退')
            cell_signout.font = data_font
            cell_signout.alignment = center_alignment
            cell_signout.border = border

            for col_idx in range(1, 4):
                cell = ws.cell(row_idx + 1, column=col_idx)
                cell.border = border

            for col_idx in range(4, 4 + len(all_dates)):
                cell = ws.cell(row_idx + 1, column=col_idx, value='')
                cell.font = data_font
                cell.alignment = center_alignment
                cell.border = border

            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx + 1, end_column=1)
            ws.merge_cells(start_row=row_idx, start_column=2, end_row=row_idx + 1, end_column=2)

            last_row = row_idx + 1
            for col_idx in range(1, 4 + len(all_dates)):
                is_first = col_idx == 1
                is_last = col_idx == 3 + len(all_dates)
                cell = ws.cell(row=last_row, column=col_idx)
                cell.border = Border(
                    left=Side(style='thin') if is_first else Side(style='thin'),
                    right=Side(style='thin') if is_last else Side(style='thin'),
                    top=Side(style='thin'),
                    bottom=Side(style='thin')
                )

            row_idx += 2

    return wb, all_dates, teachers

@app.route('/generate_report', methods=['POST'])
def generate_report():
    data = request.json
    teacher_ids = data.get('teacher_ids', [])
    weeks = data.get('weeks', [])

    if not teacher_ids or not weeks:
        return jsonify({'error': '请选择教师和周'}), 400

    wb, all_dates, teachers = generate_excel_report(teacher_ids, weeks)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    dept_name = '+'.join(sorted(set(t.department for t in teachers)))
    week_label = weeks[0] if len(weeks) == 1 else f'{weeks[0]}至{weeks[-1]}'
    filename = f'{dept_name}+{week_label}.xlsx'

    encoded_filename = urllib.parse.quote(filename)
    response = make_response(output.read())
    response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    response.headers['Content-Disposition'] = f'attachment; filename="{encoded_filename}"'
    return response

@app.route('/generate_report_pdf', methods=['POST'])
def generate_report_pdf():
    data = request.json
    teacher_ids = data.get('teacher_ids', [])
    weeks = data.get('weeks', [])

    if not teacher_ids or not weeks:
        return jsonify({'error': '请选择教师和周'}), 400

    _, all_dates, teachers = generate_excel_report(teacher_ids, weeks)

    try:
        from fpdf import FPDF
        import os
        
        pdf = FPDF('L', 'mm', 'A3')
        
        font_path = None
        possible_fonts = [
            '/System/Library/Fonts/STHeiti Medium.ttc',
            '/System/Library/Fonts/Hiragino Sans GB.ttc',
            '/System/Library/Fonts/PingFang.ttc',
            '/Library/Fonts/Songti.ttc',
            '/Library/Fonts/STSong.ttf',
            '/usr/share/fonts/truetype/wqy/wqy-microhei.ttc',
            '/usr/share/fonts/truetype/arphic/ukai.ttc',
            'C:/Windows/Fonts/simsun.ttc',
            'C:/Windows/Fonts/simhei.ttf',
            'C:/Windows/Fonts/simkai.ttf',
            'C:/Windows/Fonts/simfang.ttf',
            'C:\\Windows\\Fonts\\simsun.ttc',
            'C:\\Windows\\Fonts\\simhei.ttf',
            'C:\\Windows\\Fonts\\simkai.ttf',
            'C:\\Windows\\Fonts\\simfang.ttf'
        ]
        
        for font in possible_fonts:
            if os.path.exists(font):
                font_path = font
                break
        
        if font_path:
            pdf.add_font('Chinese', '', font_path, uni=True)
            pdf.add_font('Chinese', 'B', font_path, uni=True)
        
        pdf.add_page(format='A4', orientation='P')
        
        if font_path:
            pdf.set_font('Chinese', 'B', 20)
        else:
            pdf.set_font('Helvetica', 'B', 20)
        pdf.set_x(70)
        pdf.cell(0, 15, '信息工程学院教师考勤表', 0, 1, 'L', new_x='LMARGIN', new_y='NEXT')
        
        col_widths = [15, 25, 25] + [25]*len(all_dates)
        row_height = 12
        
        if font_path:
            pdf.set_font('Chinese', 'B', 16)
        else:
            pdf.set_font('Helvetica', 'B', 16)
        
        pdf.cell(col_widths[0], row_height*2, '序号', 'LRTB', 0, 'C')
        pdf.cell(col_widths[1], row_height*2, '姓名', 'LRT', 0, 'C')
        pdf.cell(col_widths[2], row_height*2, '考勤类型', 'LRTB', 0, 'C')
        pdf.cell(sum(col_widths[3:]), row_height, f'日期（{all_dates[0][:4]}年{all_dates[0][5:7]}月）', 1, 1, 'C')
        
        if font_path:
            pdf.set_font('Chinese', 'B', 16)
        else:
            pdf.set_font('Helvetica', 'B', 16)
        pdf.cell(col_widths[0], row_height, '', 'LB', 0, 'C')
        pdf.cell(col_widths[1], row_height, '', 'B', 0, 'C')
        pdf.cell(col_widths[2], row_height, '', 'RB', 0, 'C')
        for i, date in enumerate(all_dates):
            pdf.cell(col_widths[3+i], row_height, date.split('-')[2], 1, 0, 'C')
        pdf.ln()
        
        if font_path:
            pdf.set_font('Chinese', '', 16)
        else:
            pdf.set_font('Helvetica', '', 16)
        
        for dept in set(t.department for t in teachers):
            dept_teachers = [t for t in teachers if t.department == dept]
            dept_teachers.sort(key=lambda t: int(t.teacher_id))
            
            for teacher in dept_teachers:
                pdf.cell(col_widths[0], row_height*2, str(teacher.teacher_id), 1, 0, 'C')
                pdf.cell(col_widths[1], row_height*2, teacher.name, 1, 0, 'C')
                pdf.cell(col_widths[2], row_height, '签到', 1, 0, 'C')
                for i in range(len(all_dates)):
                    pdf.cell(col_widths[3+i], row_height, '', 1, 0, 'C')
                pdf.ln()
                
                pdf.cell(col_widths[0], row_height, '', 0, 0, 'C')
                pdf.cell(col_widths[1], row_height, '', 0, 0, 'C')
                pdf.cell(col_widths[2], row_height, '签退', 1, 0, 'C')
                for i in range(len(all_dates)):
                    pdf.cell(col_widths[3+i], row_height, '', 1, 0, 'C')
                pdf.ln()
        
        pdf_output = pdf.output()
        if isinstance(pdf_output, bytearray):
            pdf_data = bytes(pdf_output)
        else:
            pdf_data = pdf_output
        
        dept_name = '+'.join(sorted(set(t.department for t in teachers)))
        week_label = weeks[0] if len(weeks) == 1 else f'{weeks[0]}至{weeks[-1]}'
        filename = f'{dept_name}+{week_label}.pdf'

        encoded_filename = urllib.parse.quote(filename)
        response = make_response(pdf_data)
        response.headers['Content-Type'] = 'application/pdf'
        response.headers['Content-Disposition'] = f'attachment; filename="{encoded_filename}"'
        response.headers['Content-Length'] = len(pdf_data)
        return response

    except Exception as e:
        return jsonify({'error': f'PDF生成失败，请尝试使用Excel导出。错误信息: {str(e)}'}), 500

if __name__ == '__main__':
    import os
    cert_file = 'cert.pem'
    key_file = 'key.pem'
    use_https = os.path.exists(cert_file) and os.path.exists(key_file)
    with app.app_context():
        db.create_all()
    if use_https:
        app.run(debug=True, host='0.0.0.0', port=5001, ssl_context=(cert_file, key_file))
    else:
        app.run(debug=True, host='0.0.0.0', port=5001)
