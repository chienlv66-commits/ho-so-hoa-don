import base64
import hashlib
import hmac
import io
import json
import os
import re
import time
import urllib.error
import urllib.request
import zipfile
from copy import copy
from datetime import datetime, timedelta, timezone
from urllib.parse import quote

import openpyxl
from fastapi import FastAPI, Request
from fastapi.responses import FileResponse, JSONResponse, Response

app = FastAPI()

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PUBLIC_DIR = os.path.join(BASE_DIR, "public")
API_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(API_DIR, "Mau_Ho_So_Chuan.xlsx")
USERS_PATH = os.path.join(API_DIR, "users.json")
RUNTIME_USERS_PATH = "/tmp/runtime_users.json"
LOGS_PATH = "/tmp/usage_logs.json"

DEFAULT_SELLER = {
    "ten_cong_ty": "CÔNG TY TNHH IN VẠN HẢI",
    "mst": "0108977619",
    "dia_chi": "Số 19A Ngách 87/5 Phú Đô, Phường Từ Liêm, Thành phố Hà Nội, Việt Nam",
}
GEMINI_MODEL = "gemini-3.5-flash-lite"
GEMINI_FALLBACK_MODELS = ["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-2.5-flash"]

VN_TZ = timezone(timedelta(hours=7))
MEMORY_LOGS = []


def get_auth_secret():
    return (os.environ.get("AUTH_SECRET") or os.environ.get("GEMINI_API_KEY") or "van-hai-invoice-secret-2026").encode("utf-8")


def load_users():
    users = []
    env_users = os.environ.get("APP_USERS", "").strip()
    if env_users:
        try:
            users = json.loads(env_users)
        except Exception:
            users = []
    elif os.path.exists(USERS_PATH):
        with open(USERS_PATH, "r", encoding="utf-8") as f:
            users = json.load(f)

    if os.path.exists(RUNTIME_USERS_PATH):
        try:
            with open(RUNTIME_USERS_PATH, "r", encoding="utf-8") as f:
                rt = json.load(f)
            by_u = {u["username"]: u for u in users}
            for u in rt:
                by_u[u["username"]] = u
            users = list(by_u.values())
        except Exception:
            pass

    admin_pw = os.environ.get("ADMIN_PASSWORD", "").strip()
    if admin_pw:
        for u in users:
            if u.get("username") == "admin":
                u["password"] = admin_pw
    return users


def save_runtime_users(users):
    with open(RUNTIME_USERS_PATH, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=2)


def sign_token(user):
    payload = {
        "u": user["username"],
        "n": user.get("full_name", user["username"]),
        "r": user.get("role", "user"),
        "exp": int(time.time()) + 86400 * 7,
    }
    b = base64.urlsafe_b64encode(json.dumps(payload, ensure_ascii=False).encode("utf-8")).decode("ascii")
    sig = hmac.new(get_auth_secret(), b.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{b}.{sig}"


def verify_token(token):
    if not token or "." not in token:
        return None
    try:
        b, sig = token.split(".", 1)
        expected = hmac.new(get_auth_secret(), b.encode("ascii"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected):
            return None
        payload = json.loads(base64.urlsafe_b64decode(b.encode("ascii")).decode("utf-8"))
        if payload.get("exp", 0) < int(time.time()):
            return None
        return payload
    except Exception:
        return None


def require_user(request: Request):
    auth = request.headers.get("Authorization", "")
    if auth.startswith("Bearer "):
        token = auth[7:].strip()
        return verify_token(token)
    return None


def add_log(user_payload, action, detail=""):
    entry = {
        "time": datetime.now(VN_TZ).strftime("%d/%m/%Y %H:%M:%S"),
        "username": user_payload.get("u", ""),
        "full_name": user_payload.get("n", ""),
        "action": action,
        "detail": detail,
    }
    MEMORY_LOGS.insert(0, entry)
    del MEMORY_LOGS[200:]
    try:
        logs = []
        if os.path.exists(LOGS_PATH):
            with open(LOGS_PATH, "r", encoding="utf-8") as f:
                logs = json.load(f)
        logs.insert(0, entry)
        logs = logs[:200]
        with open(LOGS_PATH, "w", encoding="utf-8") as f:
            json.dump(logs, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def get_logs():
    if os.path.exists(LOGS_PATH):
        try:
            with open(LOGS_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return MEMORY_LOGS


def clean_str(s):
    if s is None:
        return ""
    return re.sub(r"\s+", " ", str(s).strip())


def copy_row_style(ws, src_row, dst_row, min_col, max_col):
    if ws.row_dimensions[src_row].height:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height
    for c in range(min_col, max_col + 1):
        src = ws.cell(src_row, c)
        dst = ws.cell(dst_row, c)
        if src.has_style:
            dst.font = copy(src.font)
            dst.fill = copy(src.fill)
            dst.border = copy(src.border)
            dst.alignment = copy(src.alignment)
            dst.number_format = src.number_format


def safe_slug(text):
    s = re.sub(r'[\\/:*?"<>|]+', "", str(text or "")).strip()
    s = re.sub(r"\s+", "_", s)
    return s[:40] or "KhachHang"


def build_excel_bytes(data):
    ngay_hd = datetime.strptime(data["ngay_hoa_don"].strip(), "%d/%m/%Y")
    back_days = int(data.get("back_days", 3))
    ngay_ddh = ngay_hd - timedelta(days=back_days)

    seller_in = data.get("seller") or {}
    seller_name = clean_str(seller_in.get("ten_cong_ty")) or DEFAULT_SELLER["ten_cong_ty"]
    seller_mst = clean_str(seller_in.get("mst")) or DEFAULT_SELLER["mst"]
    seller_addr = clean_str(seller_in.get("dia_chi")) or DEFAULT_SELLER["dia_chi"]

    so_hd = clean_str(data.get("so_hoa_don", "000"))
    mst = clean_str(data.get("mst", ""))
    ten_cty = clean_str(data.get("ten_cong_ty", ""))
    dia_chi = clean_str(data.get("dia_chi", ""))
    dai_dien = clean_str(data.get("nguoi_dai_dien", ""))
    chuc_vu = clean_str(data.get("chuc_vu", ""))
    vat_rate = float(data.get("thue_vat", 8))
    dia_diem_giao = clean_str(data.get("dia_diem_giao", "")) or seller_name

    fill_people = bool(data.get("dien_nguoi_giao_nhan", False))
    nguoi_giao = clean_str(data.get("nguoi_giao", ""))
    chuc_vu_giao = clean_str(data.get("chuc_vu_giao", ""))
    nguoi_nhan = clean_str(data.get("nguoi_nhan", ""))
    chuc_vu_nhan = clean_str(data.get("chuc_vu_nhan", ""))

    items = data.get("hang_hoa", [])
    if not items:
        raise ValueError("Danh sách hàng hóa không được để trống.")

    wb = openpyxl.load_workbook(TEMPLATE_PATH)

    # SHEET 1: Don dat hang
    ws1 = wb["Don dat hang"]
    dd_line = ""
    if dai_dien or chuc_vu:
        dd_line = f"\nĐại diện: {dai_dien}" + (f"                        Chức vụ: {chuc_vu}" if chuc_vu else "")
    dc_line = f"\nĐịa chỉ: {dia_chi}" if dia_chi else ""
    mst_line = f"\nMã số thuế: {mst}" if mst else ""
    ws1["B6"].value = f"Bên mua hàng: {ten_cty}{dd_line}{dc_line}{mst_line}"

    ws1["B7"].value = (
        f"Kính gửi:  Công ty {seller_name}\n"
        f"Địa chỉ: {seller_addr}\n"
        f"{ten_cty} có nhu cầu đặt hàng in ấn tại Quý công ty theo yêu cầu. Nội dung đặt hàng như sau:"
    )

    n = len(items)
    extra1 = max(0, n - 3)
    if extra1 > 0:
        merges_to_shift = ["B13:F13", "B14:F14", "B15:F15", "B17:G17", "D18:G18"]
        for m in merges_to_shift:
            if m in [str(rng) for rng in ws1.merged_cells.ranges]:
                ws1.unmerge_cells(m)
        ws1.insert_rows(13, extra1)
        for idx in range(extra1):
            copy_row_style(ws1, 10, 13 + idx, 2, 7)
        for m in merges_to_shift:
            min_c, min_r, max_c, max_r = openpyxl.utils.range_boundaries(m)
            ws1.merge_cells(
                start_row=min_r + extra1,
                start_column=min_c,
                end_row=max_r + extra1,
                end_column=max_c,
            )

    total_slots1 = max(3, n)
    for i in range(total_slots1):
        r = 10 + i
        if i < n:
            it = items[i]
            ws1.cell(r, 2).value = i + 1
            ws1.cell(r, 3).value = clean_str(it.get("ten", ""))
            ws1.cell(r, 4).value = clean_str(it.get("dvt", ""))
            ws1.cell(r, 5).value = float(it.get("so_luong", 0))
            ws1.cell(r, 6).value = float(it.get("don_gia", 0))
            ws1.cell(r, 7).value = f"=E{r}*F{r}"
        else:
            ws1.cell(r, 2).value = i + 1
            ws1.cell(r, 3).value = None
            ws1.cell(r, 4).value = None
            ws1.cell(r, 5).value = None
            ws1.cell(r, 6).value = None
            ws1.cell(r, 7).value = None

    last_item_row1 = 9 + total_slots1
    sum_row1 = 13 + extra1
    vat_row1 = 14 + extra1
    tot_row1 = 15 + extra1
    info_row1 = 17 + extra1
    sign_row1 = 18 + extra1

    ws1.cell(sum_row1, 7).value = f"=SUM(G10:G{last_item_row1})"
    vat_label = f"VAT ({int(vat_rate)}%)" if vat_rate == int(vat_rate) else f"VAT ({vat_rate}%)"
    ws1.cell(vat_row1, 2).value = vat_label
    ws1.cell(vat_row1, 7).value = f"=G{sum_row1}*{vat_rate}%"
    ws1.cell(tot_row1, 7).value = f"=G{sum_row1}+G{vat_row1}"

    ws1.cell(info_row1, 2).value = (
        f"Thời gian giao hàng: {ngay_hd.strftime('%d/%m/%Y')}\n"
        f"Địa điểm giao hàng: {dia_diem_giao}\n"
        f"Phương thức thanh toán:\n"
        f"- Thanh toán bằng hình thức chuyển khoản.\n"
        f"- Thời gian thanh toán do 2 bên thỏa thuận cho mỗi đơn hàng"
    )
    ws1.cell(sign_row1, 4).value = (
        f"Hà Nội, ngày {ngay_ddh.day:02d} tháng {ngay_ddh.month:02d} năm {ngay_ddh.year}\n"
        f"ĐẠI DIỆN BÊN ĐẶT HÀNG"
    )

    # SHEET 2: Bien ban giao nhan
    ws2 = wb["Bien ban giao nhan"]
    ws2["A1"].value = seller_name
    ws2["A2"].value = f"Địa chỉ: {seller_addr}"
    ws2["A6"].value = f"Hôm nay, ngày {ngay_hd.day:02d} tháng {ngay_hd.month:02d} năm {ngay_hd.year}, chúng tôi gồm có:"
    ws2["A7"].value = f"Bên giao hàng (Bên A): {seller_name}"
    ws2["A8"].value = f"Địa chỉ: {seller_addr}"
    ws2["A9"].value = f"Mã số thuế: {seller_mst}"

    if fill_people and (nguoi_giao or chuc_vu_giao):
        ng_txt = nguoi_giao or "........................................"
        cv_txt = chuc_vu_giao or "........................"
        ws2["A10"].value = f"Người giao hàng: {ng_txt}    Chức vụ: {cv_txt}"
    else:
        ws2["A10"].value = "Người giao hàng: ........................................    Chức vụ: ........................"

    ws2["A11"].value = f"Bên nhận hàng (Bên B): {ten_cty}"
    ws2["A12"].value = f"Địa chỉ: {dia_chi}" if dia_chi else "Địa chỉ:"
    ws2["A13"].value = f"Mã số thuế: {mst}" if mst else "Mã số thuế:"

    if fill_people and (nguoi_nhan or chuc_vu_nhan):
        nn_txt = nguoi_nhan or "........................................"
        cvn_txt = chuc_vu_nhan or "........................"
        ws2["A14"].value = f"Người nhận hàng: {nn_txt}    Chức vụ: {cvn_txt}"
    else:
        ws2["A14"].value = "Người nhận hàng: ........................................    Chức vụ: ........................"

    extra2 = max(0, n - 3)
    if extra2 > 0:
        merges2 = ["A20:D20", "A21:D21", "A23:B23", "C23:D23"]
        for m in merges2:
            if m in [str(rng) for rng in ws2.merged_cells.ranges]:
                ws2.unmerge_cells(m)
        ws2.insert_rows(20, extra2)
        for idx in range(extra2):
            copy_row_style(ws2, 17, 20 + idx, 1, 4)
        for m in merges2:
            min_c, min_r, max_c, max_r = openpyxl.utils.range_boundaries(m)
            ws2.merge_cells(
                start_row=min_r + extra2,
                start_column=min_c,
                end_row=max_r + extra2,
                end_column=max_c,
            )

    total_slots2 = max(3, n)
    for i in range(total_slots2):
        r = 17 + i
        if i < n:
            it = items[i]
            ws2.cell(r, 1).value = i + 1
            ws2.cell(r, 2).value = clean_str(it.get("ten", ""))
            ws2.cell(r, 3).value = clean_str(it.get("dvt", ""))
            ws2.cell(r, 4).value = float(it.get("so_luong", 0))
        else:
            ws2.cell(r, 1).value = i + 1
            ws2.cell(r, 2).value = None
            ws2.cell(r, 3).value = None
            ws2.cell(r, 4).value = None

    buf = io.BytesIO()
    wb.save(buf)
    filename = f"Ho_so_HD_{so_hd}_{safe_slug(ten_cty)}.xlsx"
    return buf.getvalue(), filename


def call_gemini(file_base64, mime_type, api_key, seller=None):
    s_name = (seller or {}).get("ten_cong_ty") or DEFAULT_SELLER["ten_cong_ty"]
    s_mst = (seller or {}).get("mst") or DEFAULT_SELLER["mst"]
    prompt = f"""Bạn là trợ lý kế toán. Hãy đọc hình ảnh hoặc file PDF hóa đơn GTGT (VAT Invoice) Việt Nam này và trích xuất chính xác thông tin của BÊN MUA HÀNG và BẢNG HÀNG HÓA.
Lưu ý:
- Không nhầm lẫn thông tin Đơn vị bán hàng ({s_name}, MST {s_mst}) với Bên mua hàng.
- Trả về đúng định dạng JSON với các trường sau:
{{
  "so_hoa_don": "Số hóa đơn (ví dụ: 147)",
  "ngay_hoa_don": "DD/MM/YYYY (ví dụ: 27/03/2026)",
  "ten_cong_ty": "Tên đơn vị mua hàng viết đúng theo hóa đơn",
  "mst": "Mã số thuế bên mua hàng",
  "dia_chi": "Địa chỉ bên mua hàng",
  "thue_vat": 8,
  "hang_hoa": [
    {{
      "ten": "Tên hàng hóa, dịch vụ",
      "dvt": "Đơn vị tính",
      "so_luong": 15000,
      "don_gia": 500
    }}
  ]
}}
Quy tắc số liệu:
- so_luong, don_gia, thue_vat phải là SỐ thuần (không dấu chấm phân cách hàng nghìn, không ký hiệu %). Ví dụ 15.000 -> 15000, 8% -> 8.
- Nếu trường nào không có trên hóa đơn, trả về chuỗi rỗng "" (hoặc 0 cho số).
"""
    body = {
        "contents": [
            {
                "parts": [
                    {"text": prompt},
                    {"inline_data": {"mime_type": mime_type, "data": file_base64}},
                ]
            }
        ],
        "generationConfig": {"responseMimeType": "application/json", "temperature": 0.1},
    }
    res_json = None
    last_err = None
    for model_name in GEMINI_FALLBACK_MODELS:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={api_key}"
        req = urllib.request.Request(
            url,
            data=json.dumps(body).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=45) as resp:
                res_json = json.loads(resp.read().decode("utf-8"))
                break
        except urllib.error.HTTPError as e:
            err_body = e.read().decode("utf-8", errors="ignore")
            last_err = f"Gemini API lỗi ({e.code}): {err_body[:300]}"
            if e.code == 404:
                continue
            raise RuntimeError(last_err)
    if res_json is None:
        raise RuntimeError(last_err or "Không gọi được Gemini API.")

    candidates = res_json.get("candidates", [])
    if not candidates:
        raise RuntimeError("Gemini không trả về kết quả.")
    parts = candidates[0].get("content", {}).get("parts", [])
    text = "".join(p.get("text", "") for p in parts).strip()
    return json.loads(text)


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


@app.get("/")
async def home():
    return FileResponse(os.path.join(PUBLIC_DIR, "index.html"))


@app.get("/customers.json")
async def get_customers():
    return FileResponse(os.path.join(PUBLIC_DIR, "customers.json"))


@app.get("/sellers.json")
async def get_sellers():
    return FileResponse(os.path.join(PUBLIC_DIR, "sellers.json"))


@app.post("/api/login")
async def login(request: Request):
    body = await request.json()
    username = clean_str(body.get("username", ""))
    password = str(body.get("password", ""))
    users = load_users()
    matched = next((u for u in users if u.get("username") == username and u.get("password") == password), None)
    if not matched:
        return JSONResponse({"error": "Sai tên đăng nhập hoặc mật khẩu."}, status_code=401)
    token = sign_token(matched)
    u_info = {"u": matched["username"], "n": matched.get("full_name", matched["username"]), "r": matched.get("role", "user")}
    add_log(u_info, "Đăng nhập", "Đăng nhập thành công")
    return {
        "token": token,
        "user": {
            "username": matched["username"],
            "full_name": matched.get("full_name", matched["username"]),
            "role": matched.get("role", "user"),
        },
    }


@app.get("/api/me")
async def me(request: Request):
    user = require_user(request)
    if not user:
        return JSONResponse({"error": "Chưa đăng nhập hoặc phiên đã hết hạn."}, status_code=401)
    return {"username": user["u"], "full_name": user["n"], "role": user["r"]}


@app.get("/api/logs")
async def logs(request: Request):
    user = require_user(request)
    if not user or user.get("r") != "admin":
        return JSONResponse({"error": "Chỉ Admin mới xem được nhật ký."}, status_code=403)
    return {"logs": get_logs()}


@app.get("/api/users")
async def list_users(request: Request):
    user = require_user(request)
    if not user or user.get("r") != "admin":
        return JSONResponse({"error": "Chỉ Admin mới quản lý được tài khoản."}, status_code=403)
    users = load_users()
    return {
        "users": [
            {"username": u["username"], "full_name": u.get("full_name", ""), "role": u.get("role", "user")}
            for u in users
        ]
    }


@app.post("/api/users")
async def save_user(request: Request):
    user = require_user(request)
    if not user or user.get("r") != "admin":
        return JSONResponse({"error": "Chỉ Admin mới thêm/sửa được tài khoản."}, status_code=403)
    body = await request.json()
    action = body.get("action", "upsert")
    username = clean_str(body.get("username", ""))
    if not username:
        return JSONResponse({"error": "Thiếu tên đăng nhập."}, status_code=400)
    users = load_users()
    if action == "delete":
        if username == "admin":
            return JSONResponse({"error": "Không thể xóa tài khoản admin."}, status_code=400)
        users = [u for u in users if u["username"] != username]
        save_runtime_users(users)
        add_log(user, "Xóa tài khoản", username)
        return {"ok": True}

    password = str(body.get("password", "")).strip()
    full_name = clean_str(body.get("full_name", "")) or username
    role = "admin" if body.get("role") == "admin" else "user"
    existing = next((u for u in users if u["username"] == username), None)
    if existing:
        existing["full_name"] = full_name
        existing["role"] = role
        if password:
            existing["password"] = password
    else:
        if not password:
            return JSONResponse({"error": "Tài khoản mới cần có mật khẩu."}, status_code=400)
        users.append({"username": username, "password": password, "full_name": full_name, "role": role})
    save_runtime_users(users)
    add_log(user, "Cập nhật tài khoản", f"{username} ({role})")
    return {"ok": True}


@app.get("/api/extract")
async def extract_status():
    has_key = bool(os.environ.get("GEMINI_API_KEY", "").strip())
    return {"has_server_key": has_key, "model": GEMINI_MODEL}


@app.post("/api/extract")
async def extract_invoice(request: Request):
    user = require_user(request)
    if not user:
        return JSONResponse({"error": "Vui lòng đăng nhập trước khi sử dụng."}, status_code=401)
    try:
        payload = await request.json()
        api_key = os.environ.get("GEMINI_API_KEY", "").strip() or str(payload.get("api_key", "")).strip()
        if not api_key:
            return JSONResponse(
                {"error": "Chưa có Gemini API Key. Hãy cấu hình GEMINI_API_KEY trên Vercel hoặc nhập Key trong mục Cài đặt."},
                status_code=400,
            )
        file_b64 = payload.get("file_base64", "")
        mime_type = payload.get("mime_type", "image/jpeg")
        if not file_b64:
            return JSONResponse({"error": "Thiếu dữ liệu ảnh/PDF hóa đơn."}, status_code=400)
        res = call_gemini(file_b64, mime_type, api_key, seller=payload.get("seller"))
        add_log(user, "Đọc hóa đơn AI", f"HĐ {res.get('so_hoa_don', '')} - {res.get('ten_cong_ty', '')}")
        return res
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=500)


@app.post("/api/export_excel")
async def export_single(request: Request):
    user = require_user(request)
    if not user:
        return JSONResponse({"error": "Vui lòng đăng nhập trước khi xuất file."}, status_code=401)
    try:
        payload = await request.json()
        content, filename = build_excel_bytes(payload)
        add_log(user, "Xuất Excel đơn lẻ", f"HĐ {payload.get('so_hoa_don', '')} - {payload.get('ten_cong_ty', '')}")
        return Response(
            content=content,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
        )
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=400)


@app.post("/api/export_batch")
async def export_batch(request: Request):
    user = require_user(request)
    if not user:
        return JSONResponse({"error": "Vui lòng đăng nhập trước khi xuất hàng loạt."}, status_code=401)
    try:
        payload = await request.json()
        dossiers = payload.get("dossiers", [])
        if not dossiers:
            raise ValueError("Danh sách hồ sơ trống.")
        buf = io.BytesIO()
        used_names = {}
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for item in dossiers:
                xlsx_bytes, filename = build_excel_bytes(item)
                if filename in used_names:
                    used_names[filename] += 1
                    stem, ext = os.path.splitext(filename)
                    filename = f"{stem}_{used_names[filename]}{ext}"
                else:
                    used_names[filename] = 1
                zf.writestr(filename, xlsx_bytes)
        add_log(user, "Xuất hàng loạt ZIP", f"{len(dossiers)} bộ hồ sơ")
        return Response(
            content=buf.getvalue(),
            media_type="application/zip",
            headers={"Content-Disposition": 'attachment; filename="Ho_so_Hang_Loat.zip"'},
        )
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=400)


@app.post("/api/parse_batch")
async def parse_batch(request: Request):
    user = require_user(request)
    if not user:
        return JSONResponse({"error": "Vui lòng đăng nhập trước khi nhập file."}, status_code=401)
    try:
        payload = await request.json()
        b64 = payload.get("file_base64", "")
        if not b64:
            raise ValueError("Thiếu file Excel.")
        orders = parse_xlsx_orders(b64)
        add_log(user, "Nhập Excel hàng loạt", f"{len(orders)} hóa đơn")
        return {"orders": orders}
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=400)
