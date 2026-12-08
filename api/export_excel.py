import io
import json
import os
import re
from copy import copy
from datetime import datetime, timedelta
from http.server import BaseHTTPRequestHandler
from urllib.parse import quote
import openpyxl

TEMPLATE_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Mau_Ho_So_Chuan.xlsx")
DEFAULT_DELIVERY_PLACE = "CÔNG TY TNHH IN VẠN HẢI"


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

    so_hd = clean_str(data.get("so_hoa_don", "000"))
    mst = clean_str(data.get("mst", ""))
    ten_cty = clean_str(data.get("ten_cong_ty", ""))
    dia_chi = clean_str(data.get("dia_chi", ""))
    dai_dien = clean_str(data.get("nguoi_dai_dien", ""))
    chuc_vu = clean_str(data.get("chuc_vu", ""))
    vat_rate = float(data.get("thue_vat", 8))
    dia_diem_giao = clean_str(data.get("dia_diem_giao", "")) or DEFAULT_DELIVERY_PLACE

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
        f"Kính gửi:  Công ty CÔNG TY TNHH IN VẠN HẢI\n"
        f"Địa chỉ: Số 19A Ngách 87/5 Phú Đô, Phường Từ Liêm, Thành phố Hà Nội, Việt Nam\n"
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
    ws2["A6"].value = f"Hôm nay, ngày {ngay_hd.day:02d} tháng {ngay_hd.month:02d} năm {ngay_hd.year}, chúng tôi gồm có:"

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


class handler(BaseHTTPRequestHandler):
    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length).decode("utf-8")
            payload = json.loads(raw)
            content, filename = build_excel_bytes(payload)

            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", f"attachment; filename*=UTF-8''{quote(filename)}")
            self.send_header("Content-Length", str(len(content)))
            self.end_headers()
            self.wfile.write(content)
        except Exception as e:
            body = json.dumps({"error": str(e)}, ensure_ascii=False).encode("utf-8")
            self.send_response(400)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
