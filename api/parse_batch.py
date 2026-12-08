import base64
import io
import json
import re
from datetime import datetime
from http.server import BaseHTTPRequestHandler
import openpyxl


def clean_str(val):
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val).strip())


def format_date(val):
    if isinstance(val, datetime):
        return val.strftime("%d/%m/%Y")
    s = clean_str(val)
    m = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m:
        return f"{int(m.group(3)):02d}/{int(m.group(2)):02d}/{m.group(1)}"
    return s


def to_num(val, default=0.0):
    if val is None or val == "":
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "").replace(",", "")
    try:
        return float(s)
    except ValueError:
        return default


def parse_xlsx_orders(file_base64):
    raw = base64.b64decode(file_base64)
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
    ws = wb.active

    # Expected columns (header row 1):
    # So HD | Ngay HD | MST hoac Ten cong ty | Ten hang hoa | DVT | So luong | Don gia | VAT (%)
    grouped = {}
    order_keys = []
    for r in range(2, ws.max_row + 1):
        so_hd = clean_str(ws.cell(r, 1).value)
        ngay_hd = format_date(ws.cell(r, 2).value)
        company_ref = clean_str(ws.cell(r, 3).value)
        ten_hang = clean_str(ws.cell(r, 4).value)
        dvt = clean_str(ws.cell(r, 5).value) or "Cái"
        so_luong = to_num(ws.cell(r, 6).value, 0)
        don_gia = to_num(ws.cell(r, 7).value, 0)
        vat = to_num(ws.cell(r, 8).value, 8)

        if not so_hd and not ten_hang:
            continue
        key = so_hd or f"ROW_{r}"
        if key not in grouped:
            grouped[key] = {
                "so_hoa_don": so_hd,
                "ngay_hoa_don": ngay_hd,
                "company_ref": company_ref,
                "thue_vat": vat,
                "hang_hoa": [],
            }
            order_keys.append(key)
        if ten_hang:
            grouped[key]["hang_hoa"].append({
                "ten": ten_hang,
                "dvt": dvt,
                "so_luong": so_luong,
                "don_gia": don_gia,
            })

    return [grouped[k] for k in order_keys]


class handler(BaseHTTPRequestHandler):
    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length).decode("utf-8")
            payload = json.loads(raw)
            b64 = payload.get("file_base64", "")
            if not b64:
                raise ValueError("Thiếu file Excel.")
            items = parse_xlsx_orders(b64)
            body = json.dumps({"orders": items}, ensure_ascii=False).encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        except Exception as e:
            body = json.dumps({"error": str(e)}, ensure_ascii=False).encode("utf-8")
            self.send_response(400)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
