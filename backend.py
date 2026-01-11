import csv
import json
import os
import re
import unicodedata
import uuid
from copy import deepcopy
from datetime import datetime

from flask import Flask, jsonify, request, send_file
from docx import Document

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CATALOG_CSV = os.path.join(BASE_DIR, "database", "medicine_catalog.csv")
CATALOG_JSON = os.path.join(BASE_DIR, "database", "medicine_catalog.json")
TEMPLATE_DOCX = os.path.join(BASE_DIR, "template", "DON THUOC.docx")
DATA_DIR = os.path.join(BASE_DIR, "data")

REQUIRED_HEADERS = {
    "ID": "id",
    "NHOM": "group",
    "TEN_THUOC": "name",
    "SO_LUONG": "quantity_default",
    "CACH_DUNG": "usage_default",
}

app = Flask(__name__)


def normalize_text(value):
    if value is None:
        return ""
    value = value.strip().lower()
    # Handle Vietnamese đ/Đ specifically before normalization
    value = value.replace("đ", "d").replace("Đ", "d")
    value = unicodedata.normalize("NFKD", value)
    return "".join(ch for ch in value if not unicodedata.combining(ch))


def slugify_filename(value):
    value = normalize_text(value)
    value = re.sub(r"[^a-z0-9\s_]+", "", value)
    value = re.sub(r"\s+", "_", value)
    value = re.sub(r"_+", "_", value)
    value = value.strip("_")
    return value or "unknown"


def normalize_header(value):
    value = normalize_text(value)
    value = value.replace("-", "_").replace(" ", "_")
    return value.upper()


def parse_catalog_rows():
    if not os.path.exists(CATALOG_CSV):
        raise FileNotFoundError("CSV catalog not found.")

    with open(CATALOG_CSV, newline="", encoding="utf-8-sig") as handle:
        reader = csv.DictReader(handle)
        if not reader.fieldnames:
            return [], ["CSV missing header row."], 0

        field_map = {}
        for field in reader.fieldnames:
            normalized = normalize_header(field)
            if normalized in REQUIRED_HEADERS:
                field_map[normalized] = field

        missing = [key for key in REQUIRED_HEADERS if key not in field_map]
        if missing:
            missing_labels = ", ".join(missing)
            return [], [f"Missing required columns: {missing_labels}"], 0

        rows = []
        row_count = 0
        for row in reader:
            row_count += 1
            item = {
                "id": (row.get(field_map["ID"], "") or "").strip(),
                "group": (row.get(field_map["NHOM"], "") or "").strip(),
                "name": (row.get(field_map["TEN_THUOC"], "") or "").strip(),
                "quantity_default": (row.get(field_map["SO_LUONG"], "") or "").strip(),
                "usage_default": (row.get(field_map["CACH_DUNG"], "") or "").strip(),
            }
            rows.append(item)

        return rows, [], row_count


def validate_catalog(rows):
    errors = []
    seen = set()
    for idx, row in enumerate(rows, start=1):
        medicine_id = row.get("id", "")
        if not medicine_id:
            errors.append(f"Row {idx} is missing ID.")
            continue
        if medicine_id in seen:
            errors.append(f"Duplicate ID detected: {medicine_id}")
        seen.add(medicine_id)
    return errors


def iter_doc_paragraphs(doc):
    for paragraph in doc.paragraphs:
        yield paragraph
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield paragraph
    for section in doc.sections:
        for part in (section.header, section.footer):
            for paragraph in part.paragraphs:
                yield paragraph
            for table in part.tables:
                for row in table.rows:
                    for cell in row.cells:
                        for paragraph in cell.paragraphs:
                            yield paragraph


def fill_patient_fields(doc, full_name, age, address, diagnosis):
    full_name = (full_name or "").strip()
    age_text = (age or "").strip()
    address = (address or "").strip()
    diagnosis = (diagnosis or "").strip()

    if age_text and age_text.isdigit():
        age_text = f"{age_text} tuổi"

    # Navigate to nested tables: doc.tables[0].cell(0,1).tables
    if not doc.tables:
        return False
    
    outer_table = doc.tables[0]
    if len(outer_table.rows) == 0 or len(outer_table.columns) < 2:
        return False
    
    right_cell = outer_table.cell(0, 1)
    nested_tables = right_cell.tables
    
    if len(nested_tables) < 2:
        return False
    
    # Patient info is in nested_tables[1]
    info_table = nested_tables[1]
    if len(info_table.rows) < 3:
        return False
    
    # Row 0: Họ và tên (col 0), Tuổi (col 1)
    info_table.cell(0, 0).text = f"Họ và tên : {full_name}"
    info_table.cell(0, 1).text = f"Tuổi : {age_text}"
    
    # Row 1: Địa chỉ (merged row)
    info_table.cell(1, 0).text = f"Địa chỉ : {address}"
    
    # Row 2: Chẩn đoán (merged row)
    info_table.cell(2, 0).text = f"Chẩn đoán : {diagnosis}"
    
    # Fill date in footer table (nested_tables[3])
    if len(nested_tables) >= 4:
        footer_table = nested_tables[3]
        if len(footer_table.rows) > 0 and len(footer_table.columns) >= 2:
            now = datetime.now()
            date_text = f"Đà Nẵng, ngày {now.day} tháng {now.month} năm {now.year}"
            footer_table.cell(0, 1).text = date_text
    
    return True


def ensure_table_rows(table, needed, data_start):
    if not table.rows:
        return data_start

    current = len(table.rows) - data_start
    if current >= needed:
        return data_start

    blank_row_idx = len(table.rows) - 1
    for _ in range(needed - current):
        new_tr = deepcopy(table.rows[blank_row_idx]._tr)
        table._tbl.append(new_tr)
    return data_start


def fill_medicine_table(doc, medicines):
    if not doc.tables:
        return False
    
    outer_table = doc.tables[0]
    if len(outer_table.rows) == 0 or len(outer_table.columns) < 2:
        return False
    
    right_cell = outer_table.cell(0, 1)
    nested_tables = right_cell.tables
    
    if len(nested_tables) < 3:
        return False
    
    # Medicine table is nested_tables[2]
    meds_table = nested_tables[2]
    
    # Ensure we have enough rows (header is row 0, data starts at row 1)
    needed_rows = len(medicines)
    current_data_rows = len(meds_table.rows) - 1  # Subtract header row
    
    # Clone row 1 to add more rows if needed
    if current_data_rows < needed_rows and len(meds_table.rows) > 1:
        template_row = meds_table.rows[1]
        for _ in range(needed_rows - current_data_rows):
            new_tr = deepcopy(template_row._tr)
            meds_table._tbl.append(new_tr)
    
    # Fill medicine data starting from row 1
    for idx, medicine in enumerate(medicines, start=1):
        row_index = idx  # Row 0 is header, data starts at row 1
        if row_index >= len(meds_table.rows):
            break
        
        row = meds_table.rows[row_index]
        cells = row.cells
        
        if len(cells) < 4:
            continue
        
        cells[0].text = str(idx)
        cells[1].text = (medicine.get("name") or "").strip()
        cells[2].text = (medicine.get("quantity") or "").strip()
        cells[3].text = (medicine.get("usage") or "").strip()
    
    return True


@app.route("/", methods=["GET"])
def index():
    return send_file(os.path.join(BASE_DIR, "index.html"))


@app.route("/api/catalog", methods=["GET"])
def api_catalog():
    try:
        rows, errors, _ = parse_catalog_rows()
    except FileNotFoundError:
        return jsonify({"error": "Catalog CSV not found."}), 500

    if errors:
        return jsonify({"error": "Invalid catalog CSV.", "details": errors}), 500

    return jsonify(rows)


@app.route("/api/rebuild-json", methods=["POST"])
def api_rebuild_json():
    try:
        rows, errors, row_count = parse_catalog_rows()
    except FileNotFoundError:
        return jsonify({"error": "Catalog CSV not found."}), 500

    validation_errors = validate_catalog(rows)
    errors.extend(validation_errors)

    response = {"row_count": row_count, "errors": errors}
    if errors:
        return jsonify(response)

    os.makedirs(os.path.dirname(CATALOG_JSON), exist_ok=True)
    with open(CATALOG_JSON, "w", encoding="utf-8") as handle:
        json.dump(rows, handle, ensure_ascii=False, indent=2)

    return jsonify(response)


@app.route("/api/generate", methods=["POST"])
def api_generate():
    if not os.path.exists(TEMPLATE_DOCX):
        return jsonify({"error": "Template DOCX not found."}), 500

    payload = request.get_json(silent=True) or {}
    medicines = payload.get("medicines") or []

    doc = Document(TEMPLATE_DOCX)
    if not fill_patient_fields(
        doc,
        payload.get("full_name", ""),
        payload.get("age", ""),
        payload.get("address", ""),
        payload.get("diagnosis", ""),
    ):
        return jsonify({"error": "Template structure is invalid for patient fields."}), 500

    if not fill_medicine_table(doc, medicines):
        return jsonify({"error": "Template structure is invalid for medicine table."}), 500

    os.makedirs(DATA_DIR, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d")
    safe_name = slugify_filename(payload.get("full_name", ""))
    filename = f"don_thuoc_{stamp}_{safe_name}.docx"
    output_path = os.path.join(DATA_DIR, filename)
    doc.save(output_path)

    return jsonify({
        "success": True,
        "filename": filename,
        "path": output_path,
    })


@app.route("/api/download/<filename>", methods=["GET"])
def api_download(filename):
    # Sanitize filename to prevent directory traversal
    safe_filename = os.path.basename(filename)
    file_path = os.path.join(DATA_DIR, safe_filename)
    
    if not os.path.exists(file_path):
        return jsonify({"error": "File not found."}), 404
    
    # Use attachment_filename for compatibility with older Flask versions
    return send_file(
        file_path,
        as_attachment=True,
        attachment_filename=safe_filename,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


@app.route("/api/open/<filename>", methods=["POST"])
def api_open(filename):
    import subprocess
    
    # Sanitize filename to prevent directory traversal
    safe_filename = os.path.basename(filename)
    file_path = os.path.join(DATA_DIR, safe_filename)
    
    if not os.path.exists(file_path):
        return jsonify({"error": "File not found."}), 404
    
    try:
        # Open file with default application (Windows)
        os.startfile(file_path)
        return jsonify({"success": True, "message": f"Opened {safe_filename}"})
    except AttributeError:
        # For non-Windows systems, use subprocess
        try:
            subprocess.run(["xdg-open", file_path], check=True)
            return jsonify({"success": True, "message": f"Opened {safe_filename}"})
        except Exception as e:
            return jsonify({"error": f"Cannot open file: {str(e)}"}), 500
    except Exception as e:
        return jsonify({"error": f"Cannot open file: {str(e)}"}), 500


if __name__ == "__main__":
    app.run(debug=False, host="127.0.0.1", port=5000)
