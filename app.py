from __future__ import annotations

import json
import re
import shutil
import os
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Tuple, Optional, Any

from flask import Flask, jsonify, render_template, request, send_file
from openpyxl import load_workbook

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "template.xlsx"
OUTPUT_DIR = BASE_DIR / "generated_files"
CONFIG_PATH = BASE_DIR / "field_mapping.json"
SHEET_NAME = "FM-PD-GI-22"
DATA_START_ROW = 5
DATA_END_ROW = 20

OUTPUT_DIR.mkdir(exist_ok=True)

app = Flask(__name__, template_folder=str(BASE_DIR), static_folder=None)

# สถานะของระบบต้นแบบ: ใช้กับผู้ใช้ 1 คน/เครื่อง 1 เครื่องก่อน
STATE: Dict[str, Any] = {
    "current_file": None,
    "current_row": DATA_START_ROW,
    "history": [],  # เก็บประวัติสำหรับ Undo: [(cell, old_value, new_value)]
}


def load_config() -> Dict[str, Any]:
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


CONFIG = load_config()
FIELDS = CONFIG["fields"]
META_FIELDS = CONFIG.get("meta_fields", {})


THAI_DIGIT_CHARS = str.maketrans({
    "๐": "0", "๑": "1", "๒": "2", "๓": "3", "๔": "4",
    "๕": "5", "๖": "6", "๗": "7", "๘": "8", "๙": "9",
})

DIGIT_WORDS = {
    "ศูนย์": "0", "สูน": "0", "ศูน": "0", "zero": "0",
    "หนึ่ง": "1", "นึง": "1", "เอ็ด": "1", "one": "1",
    "สอง": "2", "two": "2",
    "สาม": "3", "three": "3",
    "สี่": "4", "สี": "4", "four": "4",
    "ห้า": "5", "five": "5",
    "หก": "6", "six": "6",
    "เจ็ด": "7", "เจด": "7", "seven": "7",
    "แปด": "8", "eight": "8",
    "เก้า": "9", "ก้าว": "9", "nine": "9",
}

NUM_WORD_VALUE = {
    "ศูนย์": 0, "สูน": 0, "ศูน": 0,
    "หนึ่ง": 1, "นึง": 1, "เอ็ด": 1,
    "สอง": 2, "ยี่": 2,
    "สาม": 3,
    "สี่": 4, "สี": 4,
    "ห้า": 5,
    "หก": 6,
    "เจ็ด": 7, "เจด": 7,
    "แปด": 8,
    "เก้า": 9, "ก้าว": 9,
}

UNIT_VALUE = {
    "สิบ": 10,
    "ร้อย": 100,
    "พัน": 1000,
    "หมื่น": 10000,
    "แสน": 100000,
}

TOKEN_WORDS = sorted(set(list(DIGIT_WORDS.keys()) + list(UNIT_VALUE.keys()) + ["จุด", "คูณ", "x", "เอ็กซ์"]), key=len, reverse=True)


def thai_word_tokenize_number(text: str) -> List[str]:
    """Tokenize Thai number words even when the words are stuck together, e.g. ศูนย์ศูนย์สอง."""
    tokens: List[str] = []
    i = 0
    while i < len(text):
        if text[i].isspace():
            i += 1
            continue
        matched = None
        for w in TOKEN_WORDS:
            if text.startswith(w, i):
                matched = w
                break
        if matched:
            tokens.append(matched)
            i += len(matched)
        else:
            tokens.append(text[i])
            i += 1
    return tokens


def parse_thai_integer_tokens(tokens: List[str]) -> Optional[int]:
    """Parse Thai number with units such as ห้าพันหนึ่งร้อย -> 5100."""
    if not tokens:
        return None
    if not any(t in UNIT_VALUE for t in tokens):
        if all(t in DIGIT_WORDS for t in tokens):
            return int("".join(DIGIT_WORDS[t] for t in tokens))
        return None

    total = 0
    current = 0
    for t in tokens:
        if t in NUM_WORD_VALUE:
            current = NUM_WORD_VALUE[t]
        elif t in UNIT_VALUE:
            unit = UNIT_VALUE[t]
            if current == 0:
                current = 1
            total += current * unit
            current = 0
        else:
            return None
    total += current
    return total


def normalize_numeric_words(value: str) -> str:
    """Convert common Thai number wording to a value string while preserving leading zero where spoken."""
    v = value.strip().translate(THAI_DIGIT_CHARS)
    v = v.replace("×", " x ").replace("*", " x ").replace("คูณ", " x ").replace("เอ็กซ์", " x ")
    v = v.replace("จุด", " . ").replace("ดอท", " . ")
    v = re.sub(r"\s+", " ", v).strip()

    # ถ้ามีตัวอักษรอังกฤษ/ไทยที่ไม่ใช่คำตัวเลข ให้คืนค่าเดิมหลัง normalize เล็กน้อย
    # เช่น SPHC, WR001, เครื่องปกติ
    # แต่ถ้ามี segment ตัวเลขไทยปนมา จะพยายามแปลงเฉพาะ segment นั้น
    parts = re.split(r"(\s+x\s+|\s+|/|-)", v)
    out_parts: List[str] = []
    for part in parts:
        raw = part.strip()
        if not raw:
            out_parts.append(part)
            continue
        if raw.lower() == "x":
            out_parts.append(" x ")
            continue
        if re.fullmatch(r"[0-9]+(\.[0-9]+)?", raw):
            out_parts.append(raw)
            continue

        # จัดการ decimal ที่เป็นคำไทย เช่น หนึ่ง . สองศูนย์
        if "." in raw:
            out_parts.append(raw)
            continue

        tokens = thai_word_tokenize_number(raw)
        # decimal แบบแยกด้วย space จะถูกจัดการรอบล่างหลัง join อีกครั้ง
        if all(t in DIGIT_WORDS or t in UNIT_VALUE for t in tokens):
            if any(t in UNIT_VALUE for t in tokens):
                num = parse_thai_integer_tokens(tokens)
                out_parts.append(str(num) if num is not None else raw)
            else:
                # กรณีพูดเป็นตัวเลขทีละหลัก เช่น ศูนย์ศูนย์สอง -> 002
                out_parts.append("".join(DIGIT_WORDS[t] for t in tokens))
        else:
            out_parts.append(part)

    v2 = "".join(out_parts)
    v2 = re.sub(r"\s+", " ", v2).strip()

    # จัดการ pattern: 1 . 20 => 1.20
    v2 = re.sub(r"(?<=\d)\s*\.\s*(?=\d)", ".", v2)
    v2 = re.sub(r"\s*x\s*", " x ", v2)
    return v2.strip()


def normalize_text(text: str) -> str:
    t = text.strip().translate(THAI_DIGIT_CHARS)
    t = t.replace("：", ":")
    t = t.replace("เอฟ", "f")
    t = t.replace("เอฟ ", "f")
    t = re.sub(r"\bf\s*([1-4])\b", r"f\1", t, flags=re.IGNORECASE)
    t = re.sub(r"\s+", " ", t)
    return t.strip().lower()


def new_report_file() -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output = OUTPUT_DIR / f"Production_Record_CRL_{stamp}.xlsx"
    shutil.copy2(TEMPLATE_PATH, output)
    STATE["current_file"] = str(output)
    STATE["current_row"] = DATA_START_ROW
    STATE["history"] = []
    return output


def ensure_report() -> Path:
    current = STATE.get("current_file")
    if not current or not Path(current).exists():
        return new_report_file()
    return Path(current)


def row_no_from_voice(text: str) -> Optional[int]:
    t = normalize_text(text)
    m = re.search(r"(?:แถว|รายการ|ลำดับ)\s*([0-9]+)", t)
    if m:
        n = int(m.group(1))
        if 1 <= n <= (DATA_END_ROW - DATA_START_ROW + 1):
            return DATA_START_ROW + n - 1
    # รองรับคำไทยสั้น ๆ เช่น เริ่มแถวหนึ่ง
    for word, digit in DIGIT_WORDS.items():
        if word in t:
            n = int(digit)
            if 1 <= n <= (DATA_END_ROW - DATA_START_ROW + 1):
                return DATA_START_ROW + n - 1
    return None


def build_synonym_index() -> List[Tuple[str, str]]:
    pairs: List[Tuple[str, str]] = []
    for field, cfg in {**FIELDS, **META_FIELDS}.items():
        for syn in cfg.get("synonyms", []):
            pairs.append((normalize_text(syn), field))
    # ยาวก่อน เพื่อให้ "เปลี่ยนลูกรีด f1" ชนะ "f1"
    pairs.sort(key=lambda x: len(x[0]), reverse=True)
    return pairs


SYNONYM_INDEX = build_synonym_index()


def parse_field_and_value(transcript: str) -> Tuple[Optional[str], Optional[str]]:
    original = transcript.strip()
    norm = normalize_text(original)

    for syn, field in SYNONYM_INDEX:
        # match แบบขึ้นต้นประโยคก่อน
        if norm.startswith(syn):
            value = original[len(syn):].strip(" :：=,-")
            return field, normalize_numeric_words(value)

    # ถ้าไม่ได้ขึ้นต้น ให้ลองหาในประโยค
    for syn, field in SYNONYM_INDEX:
        idx = norm.find(syn)
        if idx >= 0:
            # ใช้ความยาว normalized อาจไม่ตรงกับ original 100% แต่เพียงพอสำหรับต้นแบบ
            value = norm[idx + len(syn):].strip(" :：=,-")
            return field, normalize_numeric_words(value)

    return None, None


def cell_for_field(field: str, row: int) -> str:
    if field in META_FIELDS:
        return META_FIELDS[field]["cell"]
    col = FIELDS[field]["column"]
    return f"{col}{row}"


def write_cell(field: str, value: str, row: Optional[int] = None) -> Dict[str, Any]:
    if not value and field not in META_FIELDS:
        raise ValueError("ยังไม่มีรายละเอียดข้อมูลหลังหัวข้อ")

    path = ensure_report()
    wb = load_workbook(path)
    ws = wb[SHEET_NAME]
    target_row = STATE["current_row"] if row is None else row
    cell = cell_for_field(field, target_row)
    old_value = ws[cell].value

    # บันทึกเป็น text เพื่อรักษาเลข 002 / 001 และลดปัญหา Excel ตัดศูนย์หน้า
    ws[cell].value = str(value)
    wb.save(path)

    STATE["history"].append({
        "cell": cell,
        "old_value": old_value,
        "new_value": value,
        "field": field,
        "row": target_row,
    })
    return {
        "cell": cell,
        "field": field,
        "label": FIELDS.get(field, META_FIELDS.get(field, {})).get("label", field),
        "value": value,
        "row": target_row,
        "file": path.name,
    }


def undo_last() -> Dict[str, Any]:
    path = ensure_report()
    if not STATE["history"]:
        return {"ok": False, "message": "ยังไม่มีรายการให้ย้อนกลับ"}
    last = STATE["history"].pop()
    wb = load_workbook(path)
    ws = wb[SHEET_NAME]
    ws[last["cell"]].value = last["old_value"]
    wb.save(path)
    return {"ok": True, "message": f"ย้อนกลับแล้ว: {last['cell']}", "last": last}


def preview_rows() -> List[Dict[str, Any]]:
    path = ensure_report()
    wb = load_workbook(path, data_only=False)
    ws = wb[SHEET_NAME]
    rows: List[Dict[str, Any]] = []
    for r in range(DATA_START_ROW, DATA_END_ROW + 1):
        item = {"excel_row": r, "display_row": r - DATA_START_ROW + 1}
        has_value = False
        for field, cfg in FIELDS.items():
            val = ws[f"{cfg['column']}{r}"].value
            if val not in (None, ""):
                has_value = True
            item[field] = val
        if has_value or r == STATE["current_row"]:
            rows.append(item)
    return rows[:20]


def handle_command(transcript: str) -> Dict[str, Any]:
    text = transcript.strip()
    if not text:
        return {"ok": False, "message": "ไม่มีข้อความคำสั่ง"}

    norm = normalize_text(text)

    if any(cmd in norm for cmd in ["รายงานใหม่", "ไฟล์ใหม่", "เริ่มรายงานใหม่"]):
        path = new_report_file()
        return {"ok": True, "message": f"สร้างรายงานใหม่แล้ว: {path.name}", "current_row": STATE["current_row"]}

    if any(cmd in norm for cmd in ["ย้อนกลับ", "undo", "ยกเลิกล่าสุด"]):
        result = undo_last()
        result["current_row"] = STATE["current_row"]
        return result

    if any(cmd in norm for cmd in ["รายการถัดไป", "แถวถัดไป", "ถัดไป", "next"]):
        if STATE["current_row"] < DATA_END_ROW:
            STATE["current_row"] += 1
            return {"ok": True, "message": f"เลื่อนไปแถวรายการที่ {STATE['current_row'] - DATA_START_ROW + 1}", "current_row": STATE["current_row"]}
        return {"ok": False, "message": "ถึงแถวสุดท้ายของฟอร์มแล้ว", "current_row": STATE["current_row"]}

    if any(cmd in norm for cmd in ["แถวก่อนหน้า", "ก่อนหน้า", "previous"]):
        if STATE["current_row"] > DATA_START_ROW:
            STATE["current_row"] -= 1
            return {"ok": True, "message": f"กลับไปแถวรายการที่ {STATE['current_row'] - DATA_START_ROW + 1}", "current_row": STATE["current_row"]}
        return {"ok": False, "message": "อยู่แถวแรกแล้ว", "current_row": STATE["current_row"]}

    if norm.startswith("เริ่มแถว") or norm.startswith("ไปแถว") or norm.startswith("เลือกแถว") or norm.startswith("แถว"):
        new_row = row_no_from_voice(norm)
        if new_row:
            STATE["current_row"] = new_row
            return {"ok": True, "message": f"เลือกแถวรายการที่ {new_row - DATA_START_ROW + 1}", "current_row": STATE["current_row"]}

    field, value = parse_field_and_value(text)
    if not field:
        return {"ok": False, "message": f"ยังไม่รู้จักหัวข้อนี้: {text}"}
    if value is None or value == "":
        return {"ok": False, "message": f"พบหัวข้อแล้ว แต่ยังไม่มีข้อมูล: {field}"}

    result = write_cell(field, value)
    return {
        "ok": True,
        "message": f"กรอกแล้ว: {result['label']} = {result['value']} ที่ {result['cell']}",
        "write": result,
        "current_row": STATE["current_row"],
    }


@app.route("/")
def index():
    ensure_report()
    return render_template("index.html", fields=FIELDS, data_start=DATA_START_ROW, data_end=DATA_END_ROW)


@app.route("/style.css")
def style_css():
    return send_file(BASE_DIR / "style.css")


@app.route("/api/new_report", methods=["POST"])
def api_new_report():
    path = new_report_file()
    return jsonify({
        "ok": True,
        "message": f"สร้างรายงานใหม่แล้ว: {path.name}",
        "file": path.name,
        "current_row": STATE["current_row"],
        "preview": preview_rows(),
    })


@app.route("/api/command", methods=["POST"])
def api_command():
    data = request.get_json(force=True)
    transcript = data.get("transcript", "")
    result = handle_command(transcript)
    result["preview"] = preview_rows()
    result["current_display_row"] = STATE["current_row"] - DATA_START_ROW + 1
    result["file"] = Path(ensure_report()).name
    return jsonify(result)


@app.route("/api/status")
def api_status():
    return jsonify({
        "ok": True,
        "file": Path(ensure_report()).name,
        "current_row": STATE["current_row"],
        "current_display_row": STATE["current_row"] - DATA_START_ROW + 1,
        "preview": preview_rows(),
    })


@app.route("/download")
def download():
    path = ensure_report()
    return send_file(path, as_attachment=True, download_name=path.name)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    print(f"เปิดระบบที่: http://127.0.0.1:{port}")
    app.run(host="0.0.0.0", port=port, debug=False)
