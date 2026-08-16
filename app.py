from flask import Flask, render_template, request, jsonify, send_file
import json
from datetime import datetime
import os
from io import BytesIO
from html import escape

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer

app = Flask(__name__)
DATA_FILE = 'data.json'
BRAND_RED = 'EF3340'


def load_data():
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
        except (json.JSONDecodeError, OSError):
            return []
    return []


def save_data(data):
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


@app.route('/')
def home():
    return render_template('app.html')


@app.route('/api/submit', methods=['POST'])
def submit():
    data = request.get_json(silent=True) or {}
    name = str(data.get('name', '')).strip()
    age = str(data.get('age', '')).strip()
    contact = ''.join(ch for ch in str(data.get('contact', '')) if ch.isdigit())

    if not name or not age or not contact:
        return jsonify({'error': 'Missing data'}), 400
    try:
        age_num = int(age)
        if age_num < 1 or age_num > 120:
            raise ValueError
    except ValueError:
        return jsonify({'error': 'Invalid age'}), 400
    if len(contact) < 10:
        return jsonify({'error': 'Invalid contact number'}), 400

    participants = load_data()
    if any(''.join(ch for ch in str(p.get('contact', '')) if ch.isdigit()) == contact for p in participants):
        return jsonify({'error': 'already_participated'}), 409

    participants.append({
        'name': name,
        'age': age,
        'contact': contact,
        'time': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    })
    save_data(participants)
    return jsonify({'success': True})


@app.route('/admin')
def admin():
    participants = list(reversed(load_data()))
    return render_template('admin.html', participants=participants, total=len(participants))


@app.route('/admin/export/excel')
def export_excel():
    participants = load_data()
    wb = Workbook()
    ws = wb.active
    ws.title = 'Participants'
    ws.sheet_view.showGridLines = False

    ws.merge_cells('A1:E1')
    title = ws['A1']
    title.value = 'Triveni Motocorp - Gift Hamper Participants'
    title.font = Font(size=18, bold=True, color='FFFFFF')
    title.fill = PatternFill('solid', fgColor=BRAND_RED)
    title.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 30

    headers = ['S.N.', 'Name', 'Age', 'Contact', 'Time']
    for col, value in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col, value=value)
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor=BRAND_RED)
        cell.alignment = Alignment(horizontal='center')

    for idx, p in enumerate(participants, 1):
        row = idx + 3
        values = [idx, p.get('name', ''), p.get('age', ''), p.get('contact', ''), p.get('time', '')]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row=row, column=col, value=value)
            cell.alignment = Alignment(vertical='center')
        ws.cell(row=row, column=4).number_format = '@'

    widths = [9, 28, 10, 20, 24]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = 'A4'
    ws.auto_filter.ref = f'A3:E{max(3, len(participants) + 3)}'

    out = BytesIO()
    wb.save(out)
    out.seek(0)
    filename = f'triveni-participants-{datetime.now().strftime("%Y%m%d-%H%M")}.xlsx'
    return send_file(
        out,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/admin/export/pdf')
def export_pdf():
    participants = load_data()
    out = BytesIO()
    doc = SimpleDocTemplate(
        out,
        pagesize=landscape(A4),
        rightMargin=28,
        leftMargin=28,
        topMargin=28,
        bottomMargin=28,
        title='Triveni Motocorp - Gift Hamper Participants'
    )
    styles = getSampleStyleSheet()
    title_style = styles['Title']
    title_style.alignment = TA_CENTER
    title_style.textColor = colors.HexColor('#EF3340')
    title_style.fontSize = 18

    elements = [
        Paragraph('Triveni Motocorp - Gift Hamper Participants', title_style),
        Spacer(1, 8),
        Paragraph(f'Total Participants: <b>{len(participants)}</b>', styles['Normal']),
        Spacer(1, 14),
    ]

    data = [['S.N.', 'Name', 'Age', 'Contact', 'Time']]
    for idx, p in enumerate(participants, 1):
        data.append([
            str(idx),
            escape(str(p.get('name', ''))),
            escape(str(p.get('age', ''))),
            escape(str(p.get('contact', ''))),
            escape(str(p.get('time', ''))),
        ])

    table = Table(data, repeatRows=1, colWidths=[45, 190, 55, 135, 155])
    table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#EF3340')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('ALIGN', (0, 0), (0, -1), 'CENTER'),
        ('ALIGN', (2, 1), (2, -1), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 9),
        ('TOPPADDING', (0, 0), (-1, 0), 9),
        ('BOTTOMPADDING', (0, 1), (-1, -1), 7),
        ('TOPPADDING', (0, 1), (-1, -1), 7),
        ('LINEBELOW', (0, 0), (-1, -1), 0.35, colors.HexColor('#DDDDDD')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white, colors.HexColor('#FFF5F6')]),
    ]))
    elements.append(table)
    doc.build(elements)
    out.seek(0)
    filename = f'triveni-participants-{datetime.now().strftime("%Y%m%d-%H%M")}.pdf'
    return send_file(out, as_attachment=True, download_name=filename, mimetype='application/pdf')


if __name__ == '__main__':
    app.run(debug=True)
