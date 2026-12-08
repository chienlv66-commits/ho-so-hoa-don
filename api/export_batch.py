import io
import json
import os
import sys
import zipfile
from http.server import BaseHTTPRequestHandler

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import export_excel


def build_zip_bytes(dossiers):
    if not dossiers:
        raise ValueError("Danh sách hồ sơ trống.")
    buf = io.BytesIO()
    used_names = {}
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, item in enumerate(dossiers, start=1):
            xlsx_bytes, filename = export_excel.build_excel_bytes(item)
            if filename in used_names:
                used_names[filename] += 1
                stem, ext = os.path.splitext(filename)
                filename = f"{stem}_{used_names[filename]}{ext}"
            else:
                used_names[filename] = 1
            zf.writestr(filename, xlsx_bytes)
    return buf.getvalue()


class handler(BaseHTTPRequestHandler):
    def do_POST(self):
        try:
            length = int(self.headers.get("Content-Length", "0"))
            raw = self.rfile.read(length).decode("utf-8")
            payload = json.loads(raw)
            dossiers = payload.get("dossiers", [])
            zip_bytes = build_zip_bytes(dossiers)

            self.send_response(200)
            self.send_header("Content-Type", "application/zip")
            self.send_header("Content-Disposition", 'attachment; filename="Ho_so_Hang_Loat.zip"')
            self.send_header("Content-Length", str(len(zip_bytes)))
            self.end_headers()
            self.wfile.write(zip_bytes)
        except Exception as e:
            body = json.dumps({"error": str(e)}, ensure_ascii=False).encode("utf-8")
            self.send_response(400)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
