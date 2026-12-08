import json
import os
import urllib.error
import urllib.request
from http.server import BaseHTTPRequestHandler

GEMINI_MODEL = "gemini-2.5-flash"

EXTRACTION_PROMPT = """Bạn là trợ lý kế toán. Hãy đọc hình ảnh hoặc file PDF hóa đơn GTGT (VAT Invoice) Việt Nam này và trích xuất chính xác thông tin của BÊN MUA HÀNG và BẢNG HÀNG HÓA.
Lưu ý:
- Không nhầm lẫn thông tin Bên bán hàng (CÔNG TY TNHH IN VẠN HẢI, MST 0108977619) với Bên mua hàng.
- Trả về đúng định dạng JSON với các trường sau:
{
  "so_hoa_don": "Số hóa đơn (ví dụ: 147)",
  "ngay_hoa_don": "DD/MM/YYYY (ví dụ: 27/03/2026)",
  "ten_cong_ty": "Tên đơn vị mua hàng viết đúng theo hóa đơn",
  "mst": "Mã số thuế bên mua hàng",
  "dia_chi": "Địa chỉ bên mua hàng",
  "thue_vat": 8,
  "hang_hoa": [
    {
      "ten": "Tên hàng hóa, dịch vụ",
      "dvt": "Đơn vị tính",
      "so_luong": 15000,
      "don_gia": 500
    }
  ]
}
Quy tắc số liệu:
- so_luong, don_gia, thue_vat phải là SỐ thuần (không dấu chấm phân cách hàng nghìn, không ký hiệu %). Ví dụ 15.000 -> 15000, 8% -> 8.
- Nếu trường nào không có trên hóa đơn, trả về chuỗi rỗng "" (hoặc 0 cho số).
"""


def call_gemini(file_base64, mime_type, api_key):
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={api_key}"
    body = {
        "contents": [
            {
                "parts": [
                    {"text": EXTRACTION_PROMPT},
                    {
                        "inline_data": {
                            "mime_type": mime_type,
                            "data": file_base64,
                        }
                    },
                ]
            }
        ],
        "generationConfig": {
            "responseMimeType": "application/json",
            "temperature": 0.1,
        },
    }
    req = urllib.request.Request(
        url,
        data=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=45) as resp:
            res_json = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="ignore")
        raise RuntimeError(f"Gemini API lỗi ({e.code}): {err_body[:300]}")

    candidates = res_json.get("candidates", [])
    if not candidates:
        raise RuntimeError("Gemini không trả về kết quả.")
    parts = candidates[0].get("content", {}).get("parts", [])
    text = "".join(p.get("text", "") for p in parts).strip()
    return json.loads(text)


class handler(BaseHTTPRequestHandler):
    def _send_json(self, code, data):
        body = json.dumps(data, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        has_key = bool(os.environ.get("GEMINI_API_KEY", "").strip())
        self._send_json(200, {"has_server_key": has_key, "model": GEMINI_MODEL})

    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length).decode("utf-8")
            payload = json.loads(raw)

            api_key = os.environ.get("GEMINI_API_KEY", "").strip() or str(payload.get("api_key", "")).strip()
            if not api_key:
                self._send_json(400, {
                    "error": "Chưa có Gemini API Key. Hãy cấu hình GEMINI_API_KEY trên Vercel hoặc nhập Key trong mục Cài đặt."
                })
                return

            file_b64 = payload.get("file_base64", "")
            mime_type = payload.get("mime_type", "image/jpeg")
            if not file_b64:
                self._send_json(400, {"error": "Thiếu dữ liệu ảnh/PDF hóa đơn."})
                return

            extracted = call_gemini(file_b64, mime_type, api_key)
            self._send_json(200, extracted)
        except Exception as e:
            self._send_json(500, {"error": str(e)})
