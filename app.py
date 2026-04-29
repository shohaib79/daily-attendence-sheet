import os
from datetime import time
from werkzeug.utils import secure_filename
from flask import Flask, render_template, request, redirect, url_for, flash
import openpyxl

app = Flask(__name__)
app.secret_key = "attendance_dashboard_secret_key"

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {"xlsx"}
CURRENT_FILE_PATH = os.path.join(UPLOAD_FOLDER, "current_attendance.xlsx")

# Change late timing here if required. Example: time(9, 15) means after 09:15 is late.
LATE_AFTER = time(9, 10)


def allowed_file(filename: str) -> bool:
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


def clean_text(value):
    if value is None:
        return ""
    return str(value).strip()


def time_to_str(value):
    if hasattr(value, "strftime"):
        return value.strftime("%H:%M")
    return clean_text(value)


def classify_status(value):
    """Returns category, display_status, in_time."""
    if value is None or clean_text(value) == "":
        return "blank", "Not Updated", "-"

    if isinstance(value, time):
        in_time = value.strftime("%H:%M")
        if value > LATE_AFTER:
            return "late", "Late", in_time
        return "present", "Present", in_time

    text = clean_text(value)
    upper = text.upper()

    if upper in {"LEAVE", "L", "ABSENT", "A"}:
        return "leave", "Leave", "-"
    if upper in {"PGAD", "PAID", "PAID WORKING", "PW"}:
        return "pgad", "PGAD", "-"
    if upper in {"HOLIDAY", "SUNDAY", "SATURDAY", "WEEK OFF", "WEEKOFF"}:
        return "holiday", upper.title(), "-"

    # Any other text like PUNE / SITE / DUTY will be shown as other official entry.
    return "other", text, "-"


def load_attendance(file_path):
    if not os.path.exists(file_path):
        return [], {}, []

    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb[wb.sheetnames[0]]

    headers = []
    for col in range(2, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val:
            headers.append(clean_text(val))

    data_by_date = {}
    for date_text in headers:
        data_by_date[date_text] = []

    for row in range(2, ws.max_row + 1):
        name = clean_text(ws.cell(row=row, column=1).value)
        if not name:
            continue
        for idx, date_text in enumerate(headers, start=2):
            raw_value = ws.cell(row=row, column=idx).value
            category, status, in_time = classify_status(raw_value)
            data_by_date[date_text].append({
                "name": name,
                "status": status,
                "in_time": in_time,
                "category": category,
                "raw": time_to_str(raw_value),
            })

    return headers, data_by_date, wb.sheetnames


def build_summary(records):
    counts = {
        "total": len(records),
        "present": 0,
        "late": 0,
        "leave": 0,
        "pgad": 0,
        "holiday": 0,
        "other": 0,
        "blank": 0,
    }
    for r in records:
        counts[r["category"]] = counts.get(r["category"], 0) + 1
    return counts


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        file = request.files.get("excel_file")
        if not file or file.filename == "":
            flash("Please select an Excel file.")
            return redirect(url_for("index"))
        if not allowed_file(file.filename):
            flash("Only .xlsx files are allowed.")
            return redirect(url_for("index"))

        filename = secure_filename(file.filename)
        file.save(CURRENT_FILE_PATH)
        flash(f"Uploaded successfully: {filename}")
        return redirect(url_for("index"))

    dates, data_by_date, _ = load_attendance(CURRENT_FILE_PATH)

    selected_date = request.args.get("date") or (dates[-1] if dates else "")
    search = request.args.get("search", "").strip().lower()
    category_filter = request.args.get("category", "all")

    records = data_by_date.get(selected_date, [])
    if search:
        records = [r for r in records if search in r["name"].lower()]
    if category_filter != "all":
        records = [r for r in records if r["category"] == category_filter]

    all_records_for_date = data_by_date.get(selected_date, [])
    summary = build_summary(all_records_for_date)

    has_file = os.path.exists(CURRENT_FILE_PATH)
    return render_template(
        "index.html",
        dates=dates,
        selected_date=selected_date,
        records=records,
        summary=summary,
        search=request.args.get("search", ""),
        category_filter=category_filter,
        has_file=has_file,
        late_after=LATE_AFTER.strftime("%H:%M"),
    )


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
