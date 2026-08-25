from flask import Flask, render_template, request, jsonify, send_file, Response
import requests
from io import BytesIO
from datetime import datetime
from functools import wraps
import os

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.enums import TA_CENTER
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer
)


app = Flask(__name__)


# =========================================================
# ADMIN AUTHENTICATION
# =========================================================

ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME", "admin")
ADMIN_PASSWORD = os.environ.get(
    "ADMIN_PASSWORD",
    "TMC@J17#Gift!2026$Rb"
)


def check_auth(username, password):
    return username == ADMIN_USERNAME and password == ADMIN_PASSWORD


def authenticate():
    return Response(
        "Authentication required.",
        401,
        {"WWW-Authenticate": 'Basic realm="Triveni Motocorp Admin"'}
    )


def requires_auth(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        auth = request.authorization

        if not auth or not check_auth(auth.username, auth.password):
            return authenticate()

        return f(*args, **kwargs)

    return decorated


GOOGLE_SCRIPT_URL = (
    "https://script.google.com/macros/s/"
    "AKfycbz_tUHTBPMCdWbecnvqOKWl6pkBlxY8L5eJKKcXx_fSTLQsVmoATDjaN_dp-BzPshIW/exec"
)


# =========================================================
# HOME PAGE
# =========================================================

@app.route("/")
def home():
    return render_template("app.html")


# =========================================================
# SUBMIT PARTICIPANT
# =========================================================

@app.route("/api/submit", methods=["POST"])
def submit():
    try:
        data = request.get_json(silent=True) or {}

        name = str(data.get("name", "")).strip()
        age = str(data.get("age", "")).strip()
        contact = str(data.get("contact", "")).strip()

        if not name or not age or not contact:
            return jsonify({
                "success": False,
                "error": "Missing data"
            }), 400

        print("========== NEW SUBMISSION ==========", flush=True)
        print("Name:", name, flush=True)
        print("Age:", age, flush=True)
        print("Contact:", contact, flush=True)
        print("Google URL:", GOOGLE_SCRIPT_URL, flush=True)

        response = requests.post(
            GOOGLE_SCRIPT_URL,
            json={
                "name": name,
                "age": age,
                "contact": contact
            },
            timeout=20
        )

        print("Google HTTP status:", response.status_code, flush=True)
        print("Google final URL:", response.url, flush=True)
        print("Google response:", response.text, flush=True)

        response.raise_for_status()

        try:
            result = response.json()
        except Exception:
            print("ERROR: Google did not return JSON", flush=True)
            return jsonify({
                "success": False,
                "error": "Google Apps Script did not return JSON",
                "google_response": response.text[:500]
            }), 500

        print("Parsed Google result:", result, flush=True)

        if result.get("duplicate"):
            return jsonify({
                "success": False,
                "duplicate": True,
                "error": "Already participated"
            }), 409

        if not result.get("success"):
            return jsonify({
                "success": False,
                "error": result.get(
                    "error",
                    "Unable to save participant"
                )
            }), 500

        print("SUCCESS: Saved to Google Sheet", flush=True)

        return jsonify({
            "success": True
        })

    except requests.RequestException as e:
        print("GOOGLE REQUEST ERROR:", repr(e), flush=True)
        return jsonify({
            "success": False,
            "error": "Google Sheet connection error",
            "details": str(e)
        }), 500

    except Exception as e:
        print("SUBMIT ERROR:", repr(e), flush=True)
        return jsonify({
            "success": False,
            "error": "Server error",
            "details": str(e)
        }), 500


# =========================================================
# GET PARTICIPANTS FROM GOOGLE SHEET
# =========================================================

def get_participants():
    try:
        response = requests.get(
            GOOGLE_SCRIPT_URL,
            params={
                "action": "list"
            },
            timeout=20
        )

        response.raise_for_status()

        data = response.json()

        if data.get("success"):
            return data.get("participants", [])

        return []

    except Exception as e:
        print("Participant fetch error:", e)
        return []


# =========================================================
# ADMIN PAGE
# =========================================================

@app.route("/admin")
@requires_auth
def admin():
    participants = get_participants()

    # Latest participant first
    participants = list(reversed(participants))

    return render_template(
        "admin.html",
        participants=participants,
        total=len(participants)
    )


# =========================================================
# EXCEL EXPORT
# =========================================================

@app.route("/admin/export/excel")
@requires_auth
def export_excel():
    participants = get_participants()

    wb = Workbook()
    ws = wb.active

    ws.title = "Participants"

    # Title
    ws.merge_cells("A1:E1")

    title = ws["A1"]
    title.value = "TRIVENI MOTOCORP - GIFT HAMPER PARTICIPANTS"
    title.font = Font(
        bold=True,
        size=16,
        color="FFFFFF"
    )
    title.fill = PatternFill(
        "solid",
        fgColor="EF3340"
    )
    title.alignment = Alignment(
        horizontal="center"
    )

    # Header
    headers = [
        "S.N.",
        "Name",
        "Age",
        "Contact",
        "Time"
    ]

    for col, header in enumerate(headers, start=1):
        cell = ws.cell(
            row=3,
            column=col,
            value=header
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cell.fill = PatternFill(
            "solid",
            fgColor="EF3340"
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    # Data
    for index, participant in enumerate(
        participants,
        start=1
    ):
        row = index + 3

        ws.cell(
            row=row,
            column=1,
            value=index
        )

        ws.cell(
            row=row,
            column=2,
            value=participant.get("name", "")
        )

        ws.cell(
            row=row,
            column=3,
            value=participant.get("age", "")
        )

        # Keep contact as text
        contact_cell = ws.cell(
            row=row,
            column=4,
            value=str(
                participant.get("contact", "")
            )
        )

        contact_cell.number_format = "@"

        ws.cell(
            row=row,
            column=5,
            value=participant.get("time", "")
        )

    # Column widths
    widths = {
        1: 8,
        2: 28,
        3: 10,
        4: 20,
        5: 24
    }

    for column, width in widths.items():
        ws.column_dimensions[
            get_column_letter(column)
        ].width = width

    ws.freeze_panes = "A4"

    output = BytesIO()

    wb.save(output)

    output.seek(0)

    filename = (
        "triveni_gift_hamper_participants_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".xlsx"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd.openxmlformats-"
            "officedocument.spreadsheetml.sheet"
        )
    )


# =========================================================
# PDF EXPORT
# =========================================================

@app.route("/admin/export/pdf")
@requires_auth
def export_pdf():
    participants = get_participants()

    output = BytesIO()

    doc = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=30,
        leftMargin=30,
        topMargin=30,
        bottomMargin=30
    )

    styles = getSampleStyleSheet()

    title_style = styles["Title"]
    title_style.alignment = TA_CENTER
    title_style.textColor = colors.HexColor(
        "#EF3340"
    )

    elements = []

    elements.append(
        Paragraph(
            "TRIVENI MOTOCORP",
            title_style
        )
    )

    elements.append(
        Paragraph(
            "Gift Hamper Participants",
            styles["Heading2"]
        )
    )

    elements.append(
        Spacer(1, 16)
    )

    table_data = [
        [
            "S.N.",
            "Name",
            "Age",
            "Contact",
            "Time"
        ]
    ]

    for index, participant in enumerate(
        participants,
        start=1
    ):
        table_data.append([
            str(index),
            participant.get("name", ""),
            participant.get("age", ""),
            participant.get("contact", ""),
            participant.get("time", "")
        ])

    table = Table(
        table_data,
        colWidths=[
            45,
            180,
            60,
            130,
            170
        ],
        repeatRows=1
    )

    table.setStyle(
        TableStyle([
            (
                "BACKGROUND",
                (0, 0),
                (-1, 0),
                colors.HexColor("#EF3340")
            ),
            (
                "TEXTCOLOR",
                (0, 0),
                (-1, 0),
                colors.white
            ),
            (
                "FONTNAME",
                (0, 0),
                (-1, 0),
                "Helvetica-Bold"
            ),
            (
                "ALIGN",
                (0, 0),
                (-1, 0),
                "CENTER"
            ),
            (
                "VALIGN",
                (0, 0),
                (-1, -1),
                "MIDDLE"
            ),
            (
                "GRID",
                (0, 0),
                (-1, -1),
                0.5,
                colors.HexColor("#DDDDDD")
            ),
            (
                "ROWBACKGROUNDS",
                (0, 1),
                (-1, -1),
                [
                    colors.white,
                    colors.HexColor("#FFF5F6")
                ]
            ),
            (
                "TOPPADDING",
                (0, 0),
                (-1, -1),
                8
            ),
            (
                "BOTTOMPADDING",
                (0, 0),
                (-1, -1),
                8
            )
        ])
    )

    elements.append(table)

    doc.build(elements)

    output.seek(0)

    filename = (
        "triveni_gift_hamper_participants_"
        + datetime.now().strftime("%Y%m%d_%H%M%S")
        + ".pdf"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/pdf"
    )


# =========================================================
# HEALTH CHECK
# =========================================================

@app.route("/health")
def health():
    return jsonify({
        "status": "ok"
    })


if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=5000,
        debug=True
    )
