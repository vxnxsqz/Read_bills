"""เว็บอ่านใบเสร็จด้วย Typhoon OCR  |  รัน: python app.py"""
import io
import json
import math
import os
import re
from datetime import date, datetime, timedelta

import requests
import xlsxwriter
from dotenv import load_dotenv
from flask import Flask, jsonify, render_template, request, send_file

load_dotenv()

API_KEY = os.getenv("TYPHOON_API_KEY", "").strip()
BASE_URL = os.getenv("TYPHOON_BASE_URL", "https://api.opentyphoon.ai/v1").rstrip("/")
CHAT_MODEL = os.getenv("CHAT_MODEL", "typhoon-v2.5-30b-a3b-instruct")
OCR_PARAMS = {
    "model": "typhoon-ocr",
    "task_type": "default",
    "max_tokens": "16384",
    "temperature": "0.1",
    "top_p": "0.6",
    "repetition_penalty": "1.2",
}
ALLOWED = {".jpg", ".jpeg", ".png", ".pdf"}

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024


class ApiError(Exception):
    def __init__(self, message, status=502):
        super().__init__(message)
        self.message, self.status = message, status


@app.errorhandler(ApiError)
def on_api_error(e):
    return jsonify(error=e.message), e.status


@app.errorhandler(413)
def on_too_large(_):
    return jsonify(error="ไฟล์ใหญ่เกิน 20 MB ลองย่อรูปหรือแยกหน้า PDF"), 413


# ---------- เรียก Typhoon ----------
def call_typhoon(path, **kwargs):
    if not API_KEY:
        raise ApiError("ยังไม่ได้ตั้งค่า TYPHOON_API_KEY ในไฟล์ .env แล้วรันเว็บใหม่", 500)
    try:
        r = requests.post(
            f"{BASE_URL}{path}",
            headers={"Authorization": f"Bearer {API_KEY}"},
            timeout=(10, 180),
            **kwargs,
        )
    except requests.Timeout:
        raise ApiError("Typhoon ใช้เวลานานเกินไป กดลองใหม่อีกครั้ง", 504)
    except requests.RequestException:
        raise ApiError("เชื่อมต่อ Typhoon ไม่ได้ ตรวจอินเทอร์เน็ตแล้วลองใหม่")
    if r.status_code in (401, 403):
        raise ApiError("API key ไม่ถูกต้องหรือไม่มีสิทธิ์ ตรวจค่าในไฟล์ .env")
    if r.status_code == 429:
        raise ApiError("เรียก Typhoon ถี่เกินโควตา รอสักครู่แล้วลองใหม่", 429)
    if not r.ok:
        app.logger.error("Typhoon %s: %s", r.status_code, r.text[:500])
        raise ApiError(f"Typhoon ตอบกลับผิดพลาด (รหัส {r.status_code})")
    try:
        return r.json()
    except ValueError:
        raise ApiError("Typhoon ตอบกลับในรูปแบบที่อ่านไม่ได้")


def extract_text_from_image(file):
    result = call_typhoon(
        "/ocr",
        files={"file": (file.filename, file.stream, file.mimetype)},
        data=OCR_PARAMS,
    )
    texts, errors = [], []
    for page in result.get("results", []):
        if page.get("success") and page.get("message"):
            content = page["message"]["choices"][0]["message"]["content"]
            try:
                parsed = json.loads(content)
                if isinstance(parsed, dict):
                    content = parsed.get("natural_text", content)
            except ValueError:
                pass
            texts.append(content)
        else:
            errors.append(str(page.get("error", "ไม่ทราบสาเหตุ")))
    text = "\n".join(texts).strip()
    if not text:
        app.logger.error("OCR empty: %s", errors)
        raise ApiError("อ่านข้อความจากไฟล์นี้ไม่ได้ ลองถ่ายใหม่ให้ชัดและเห็นเต็มใบ", 422)
    return text, len(errors)


PROMPT = """คุณแยกข้อมูลจากข้อความ OCR ของใบเสร็จ ตอบเป็น JSON object เดียวเท่านั้น ห้ามมีคำอธิบาย
รูปแบบ:
{"merchant": "ชื่อร้าน", "tax_id": "เลขผู้เสียภาษีของร้าน", "receipt_no": "เลขที่ใบเสร็จ",
 "date_text": "วันที่ตามที่พิมพ์บนใบเสร็จ ไม่ต้องแปลงปี", "payment": "วิธีชำระเงิน",
 "items": [{"name": "ชื่อสินค้า", "qty": 1, "amount": 0.0}],
 "discount": 0.0, "service_charge": 0.0, "vat": 0.0, "total": 0.0}
กติกา:
- ใช้เฉพาะข้อมูลที่ปรากฏในข้อความ ถ้าไม่มีให้ใส่ null ห้ามเดาหรือคำนวณเอง
- amount คือราคารวมของบรรทัดนั้น ไม่ใช่ราคาต่อหน่วย
- total คือยอดสุทธิที่ต้องจ่าย ไม่ใช่เงินที่รับมาหรือเงินทอน
- items ไม่รวมบรรทัดยอดรวม ภาษี ส่วนลดท้ายบิล เงินสด และเงินทอน
- discount เป็นเลขบวก"""


# ---------- แปลงค่าให้สะอาด ----------
def to_number(v):
    if v is None or isinstance(v, bool):
        return None
    if not isinstance(v, (int, float)):
        m = re.search(r"-?\d+(?:\.\d+)?", str(v).replace(",", ""))
        if not m:
            return None
        v = m.group()
    v = float(v)
    return round(v, 2) if math.isfinite(v) else None


MONTHS = [
    ("ม.ค", "มกรา", "jan"), ("ก.พ", "กุมภา", "feb"), ("มี.ค", "มีนา", "mar"),
    ("เม.ย", "เมษา", "apr"), ("พ.ค", "พฤษภา", "may"), ("มิ.ย", "มิถุนา", "jun"),
    ("ก.ค", "กรกฎา", "jul"), ("ส.ค", "สิงหา", "aug"), ("ก.ย", "กันยา", "sep"),
    ("ต.ค", "ตุลา", "oct"), ("พ.ย", "พฤศจิกา", "nov"), ("ธ.ค", "ธันวา", "dec"),
]


def parse_date(text, today=None):
    """แปลงวันที่บนใบเสร็จ (พ.ศ./ค.ศ. ปี 2 หรือ 4 หลัก) เป็น YYYY-MM-DD"""
    if not text:
        return None
    today = today or date.today()
    s = str(text).translate(str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")).lower()
    m = re.search(r"(?<!\d)(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?!\d)", s)
    if m:
        y, mo, d = m.groups()
    else:
        m = re.search(r"(?<!\d)(\d{1,2})\s*[-/.]\s*(\d{1,2})\s*[-/.]\s*(\d{4}|\d{2})(?!\d)", s)
        if m:
            d, mo, y = m.groups()
        else:
            mo = next((i for i, names in enumerate(MONTHS, 1) if any(n in s for n in names)), None)
            m = re.search(r"(?<!\d)(\d{1,2})(?!\d)\D+?(\d{4}|\d{2})(?!\d)", s)
            if not (mo and m):
                return None
            d, y = m.groups()
    y = int(y)
    if y < 100:  # 69 = พ.ศ. 2569 หรือ ค.ศ. 2069: เลือกปีล่าสุดที่ไม่อยู่ในอนาคต
        years = [2000 + y, 2500 + y - 543]
    else:
        years = [y - 543 if y > 2400 else y]
    found = []
    for year in years:
        try:
            found.append(date(year, int(mo), int(d)))
        except ValueError:
            pass
    if len(years) > 1:
        found = [x for x in found if x <= today + timedelta(days=1)]
    return max(found).isoformat() if found else None


def clean_receipt(raw):
    def text(key):
        v = raw.get(key)
        return "" if v is None else str(v).strip()

    items = []
    for it in raw.get("items") or []:
        if isinstance(it, dict) and (it.get("name") or it.get("amount") is not None):
            items.append({
                "name": str(it.get("name") or "").strip(),
                "qty": to_number(it.get("qty")),
                "amount": to_number(it.get("amount")),
            })
    out = {k: text(k) for k in ("merchant", "tax_id", "receipt_no", "date_text", "payment")}
    out["date"] = parse_date(out["date_text"]) or ""
    out["items"] = items
    for k in ("discount", "service_charge", "vat", "total"):
        out[k] = to_number(raw.get(k))
    if out["discount"]:
        out["discount"] = abs(out["discount"])
    return out


def extract_receipt(text):
    result = call_typhoon("/chat/completions", json={
        "model": CHAT_MODEL,
        "messages": [
            {"role": "system", "content": PROMPT},
            {"role": "user", "content": "ข้อความ OCR:\n" + text[:30000]},
        ],
        "temperature": 0,
        "max_tokens": 8192,
    })
    try:
        content = result["choices"][0]["message"]["content"]
        content = re.sub(r"<think>.*?</think>", "", content, flags=re.S)
        raw, _ = json.JSONDecoder().raw_decode(content[content.index("{"):])
    except (KeyError, IndexError, TypeError, ValueError):
        raise ApiError("อ่านข้อความได้ แต่แยกรายการไม่สำเร็จ กรอกเองหรือกดแยกข้อมูลใหม่")
    return clean_receipt(raw)


# ---------- ส่งออก Excel ----------
RECEIPT_COLS = [  # (หัวคอลัมน์, ชื่อข้อมูล, ชนิด, ความกว้าง)
    ("วันที่", "date", "date", 13), ("ร้าน", "merchant", "text", 32),
    ("เลขที่ใบเสร็จ", "receipt_no", "text", 20), ("เลขผู้เสียภาษี", "tax_id", "text", 18),
    ("ชำระโดย", "payment", "text", 16), ("ส่วนลด", "discount", "money", 12),
    ("ค่าบริการ", "service_charge", "money", 12), ("VAT", "vat", "money", 12),
    ("ยอดสุทธิ", "total", "sum", 14),
]
ITEM_COLS = [
    ("วันที่", "date", "date", 13), ("ร้าน", "merchant", "text", 32),
    ("เลขที่ใบเสร็จ", "receipt_no", "text", 20), ("รายการ", "name", "text", 38),
    ("จำนวน", "qty", "qty", 10), ("ราคา", "amount", "sum", 14),
]


def write_sheet(book, title, cols, rows):
    base = {"font_name": "Tahoma", "font_size": 10}
    money = {**base, "num_format": "#,##0.00"}
    fmt = {
        "text": book.add_format(base),
        "date": book.add_format({**base, "num_format": "dd/mm/yyyy", "align": "left"}),
        "qty": book.add_format({**base, "num_format": "#,##0.##" if any(
            (to_number(r.get("qty")) or 0) % 1 for r in rows) else "#,##0"}),
        "money": book.add_format(money),
        "sum": book.add_format(money),
    }
    head = {**base, "bold": True, "bg_color": "#0B5C74", "font_color": "#FFFFFF"}
    head_l, head_r = book.add_format(head), book.add_format({**head, "align": "right"})
    total = book.add_format({**money, "bold": True, "top": 1})

    ws = book.add_worksheet(title)
    ws.freeze_panes(1, 0)
    for c, (label, key, kind, width) in enumerate(cols):
        ws.set_column(c, c, width)
        ws.write_string(0, c, label, head_l if kind in ("text", "date") else head_r)
        amount = 0
        for r, row in enumerate(rows, 1):
            v = row.get(key)
            if kind == "date":
                try:
                    ws.write_datetime(r, c, datetime.strptime(str(v), "%Y-%m-%d"), fmt[kind])
                except ValueError:
                    pass  # ไม่มีวันที่: เว้นว่าง
            elif kind == "text":
                # write_string กันไม่ให้ข้อความที่ขึ้นต้นด้วย = กลายเป็นสูตร
                ws.write_string(r, c, str(v or "")[:32000], fmt[kind])
            else:
                n = to_number(v)
                if n is not None:
                    ws.write_number(r, c, n, fmt[kind])
                    amount += n
        last = len(rows) + 1
        if kind == "sum":
            col = chr(65 + c)
            formula = f"=SUBTOTAL(109,{col}2:{col}{last})"  # รวมเฉพาะแถวที่กรองอยู่
            ws.write_formula(last, c, formula, total, round(amount, 2))
        else:
            ws.write_string(last, c, "รวม" if c == 0 else "", total)
    ws.autofilter(0, 0, len(rows), len(cols) - 1)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)


def transaction_rows(receipts):
    """แถวแบบ Transaction ID | Items สำหรับ Power BI: สินค้าละหนึ่งแถว ไม่ซ้ำในบิลเดียวกัน"""
    rows, owner = {}, {}
    for i, r in enumerate(receipts, 1):
        base = str(r.get("receipt_no") or "").strip() or f"R-{r.get('id') or i}".upper()
        bill = (str(r.get("merchant") or "").strip(), r.get("date"))
        tid, n = base, 1
        while owner.setdefault(tid, bill) != bill:  # คนละร้าน/คนละวันแต่เลขที่ซ้ำกัน
            n += 1
            tid = f"{base}-{n}"
        for it in r.get("items") or []:
            name = " ".join(str(it.get("name") or "").split()) if isinstance(it, dict) else ""
            if name:
                rows[(tid, name)] = None
    return list(rows)


def write_transactions(book, rows):
    ws = book.add_worksheet("Transactions")
    ws.set_column(0, 0, 22)
    ws.set_column(1, 1, 44)
    ws.freeze_panes(1, 0)
    ws.add_table(0, 0, len(rows), 1, {
        "name": "Table1",
        "columns": [{"header": "Transaction ID"}, {"header": "Items"}],
    })
    for i, (tid, name) in enumerate(rows, 1):
        ws.write_string(i, 0, tid)
        ws.write_string(i, 1, name)


def build_excel(receipts):
    items = [{**r, **it} for r in receipts for it in r.get("items") or [] if isinstance(it, dict)]
    buf = io.BytesIO()
    with xlsxwriter.Workbook(buf, {"in_memory": True}) as book:
        rows = transaction_rows(receipts)
        if rows:
            write_transactions(book, rows)
        write_sheet(book, "สรุปใบเสร็จ", RECEIPT_COLS, receipts)
        if items:
            write_sheet(book, "รายการสินค้า", ITEM_COLS, items)
    buf.seek(0)
    return buf


# ---------- หน้าเว็บและ API ----------
@app.get("/")
def index():
    return render_template("index.html", has_key=bool(API_KEY))


@app.post("/api/ocr")
def api_ocr():
    file = request.files.get("file")
    if not file or not file.filename:
        raise ApiError("ไม่พบไฟล์ที่ส่งมา", 400)
    if os.path.splitext(file.filename)[1].lower() not in ALLOWED:
        raise ApiError("รองรับเฉพาะ JPG, PNG และ PDF", 400)
    text, failed = extract_text_from_image(file)
    return jsonify(text=text, failed_pages=failed)


@app.post("/api/extract")
def api_extract():
    body = request.get_json(silent=True)
    text = body.get("text") if isinstance(body, dict) else None
    if not isinstance(text, str) or not text.strip():
        raise ApiError("ไม่มีข้อความให้แยกข้อมูล", 400)
    return jsonify(receipt=extract_receipt(text))


@app.post("/api/export")
def api_export():
    body = request.get_json(silent=True)
    receipts = body.get("receipts") if isinstance(body, dict) else None
    receipts = [r for r in receipts if isinstance(r, dict)] if isinstance(receipts, list) else []
    if not receipts:
        raise ApiError("ยังไม่มีใบเสร็จให้ส่งออก", 400)
    return send_file(
        build_excel(receipts),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name="receipts.xlsx",
    )


if __name__ == "__main__":
    app.run(host=os.getenv("HOST", "127.0.0.1"), port=int(os.getenv("PORT", "5000")), threaded=True)
