"""End-to-end test with a local mock portal (list -> detail -> attachments)."""
from __future__ import annotations

import http.server
import io
import socketserver
import tempfile
import threading
import unittest
from pathlib import Path
from urllib.parse import quote

import openpyxl
from docx import Document
from playwright.sync_api import sync_playwright

from converters import convert_to_markdown
from downloader_worker import (
    Downloader,
    DownloaderSettings,
    convert_existing_files,
    convert_existing_folder,
    detect_browser_executable,
    filename_from_headers,
)


def make_docx() -> bytes:
    d = Document()
    d.add_heading("Thông báo kết quả", level=1)
    d.add_paragraph("Nội dung văn bản số 123/UBND.")
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "Họ tên", "Đơn vị"
    t.cell(1, 0).text, t.cell(1, 1).text = "Nguyễn Văn Hinh", "Hiệp Hòa"
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


def make_xlsx() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "DanhSach"
    ws.append(["STT", "Tên"])
    ws.append([1, "Vũ Văn Thượng"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


LIST_HTML = """<html><head><meta charset="utf-8"></head><body>
<a href="#">Văn bản đến</a> <a href="#" onclick="return false">Đang xử lý</a>
<table id="grid"><thead><tr><th>STT</th><th>Số ký hiệu</th><th>Cơ quan ban hành</th><th>Trích yếu</th></tr></thead>
<tbody>
<tr><td>1</td><td>123/UBND</td><td>UBND phường Hiệp Hòa</td><td><a href="/detail?id=1">V/v thông báo kết quả kiểm tra</a></td></tr>
<tr><td>2</td><td>45/TB-KT</td><td>Phòng Kinh tế</td><td><a href="/detail?id=2">V/v danh sách tổng hợp tháng 12</a></td></tr>
</tbody></table></body></html>"""

DETAIL1 = """<html><head><meta charset="utf-8"></head><body>
<table><tr><td>Số ký hiệu:</td><td>123/UBND</td></tr></table>
<div>Tệp đính kèm:
 <a href="/files/thong_bao.docx">Thông báo kết quả.docx</a>
 <a href="#" onclick="location.href='/DownloadFile.ashx?id=3';return false;">Quyết định ký số.pdf</a>
</div></body></html>"""

DETAIL2 = """<html><head><meta charset="utf-8"></head><body>
<a href="/DownloadFile.ashx?id=2">Tải tệp</a>
</body></html>"""


class TestDownloader(unittest.TestCase):
    def test_header_filename(self):
        self.assertEqual(filename_from_headers({"content-disposition": "attachment; filename*=UTF-8''" + quote("Danh sách.xlsx")}), "Danh sách.xlsx")

    def test_end_to_end(self):
        exe = detect_browser_executable()
        self.assertTrue(exe)
        with sync_playwright() as pw:
            b = pw.chromium.launch(executable_path=exe, headless=True)
            p = b.new_page()
            p.set_content("<h1>Quyết định ký số</h1><p>Nội dung PDF có chữ để chuyển Markdown.</p>")
            pdf_bytes = p.pdf()
            b.close()
        files = {"docx": make_docx(), "xlsx": make_xlsx(), "pdf": pdf_bytes}

        class H(http.server.BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def _send(self, body: bytes, ctype: str, extra=None):
                self.send_response(200)
                self.send_header("Content-Type", ctype)
                for k, v in (extra or {}).items():
                    self.send_header(k, v)
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)

            def do_GET(self):
                path = self.path
                html = "text/html; charset=utf-8"
                if path.startswith("/detail?id=1"):
                    return self._send(DETAIL1.encode(), html)
                if path.startswith("/detail?id=2"):
                    return self._send(DETAIL2.encode(), html)
                if path.startswith("/files/thong_bao.docx"):
                    return self._send(files["docx"], "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                if path.startswith("/DownloadFile.ashx?id=2"):
                    return self._send(files["xlsx"], "application/octet-stream",
                                      {"Content-Disposition": "attachment; filename*=UTF-8''" + quote("Danh sách tổng hợp.xlsx")})
                if path.startswith("/DownloadFile.ashx?id=3"):
                    return self._send(files["pdf"], "application/pdf",
                                      {"Content-Disposition": "attachment; filename*=UTF-8''" + quote("Quyết định ký số.pdf")})
                return self._send(LIST_HTML.encode(), html)

        with socketserver.ThreadingTCPServer(("127.0.0.1", 0), H) as srv:
            threading.Thread(target=srv.serve_forever, daemon=True).start()
            base = f"http://127.0.0.1:{srv.server_address[1]}"
            with tempfile.TemporaryDirectory() as tmp:
                root = Path(tmp)
                s = DownloaderSettings(
                    url=base + "/", section="Đang xử lý", open_detail=True,
                    word_dir=str(root / "Word"), excel_dir=str(root / "Excel"), pdf_dir=str(root / "PDF"),
                    md_dir=str(root / "MD"), other_dir=str(root / "Khac"), save_mode="File gốc + bản .md",
                    per_doc_folder=True, skip_existing=False,
                )
                import downloader_worker as dw
                dw.HISTORY_FILE = root / "hist.json"
                logs = []
                with sync_playwright() as pw:
                    b = pw.chromium.launch(executable_path=exe, headless=True)
                    ctx = b.new_context(accept_downloads=True)
                    page = ctx.new_page()
                    page.goto(base + "/list")
                    bot = Downloader(s, logs.append, lambda: False)
                    bot.connect = lambda: page  # type: ignore
                    items = bot.scan()
                    names = sorted(a.file_name for a in items)
                    self.assertEqual(len(items), 3, (names, logs))
                    stats = bot.download(items, lambda a: None)
                    b.close()
                self.assertEqual(stats["err"], 0, logs)
                self.assertEqual(stats["ok"], 3, logs)
                self.assertTrue((root / "Word" / "123-UBND" / "thong_bao.docx").exists() or
                                any((root / "Word").rglob("*.docx")), logs)
                self.assertTrue(any((root / "Excel").rglob("Danh sách tổng hợp.xlsx")), logs)
                self.assertTrue(any((root / "PDF").rglob("Quyết định ký số.pdf")), logs)
                mds = {p.name: p.read_text(encoding="utf-8") for p in (root / "MD").rglob("*.md")}
                self.assertEqual(len(mds), 3, mds.keys())
                joined = "\n".join(mds.values())
                self.assertIn("# Thông báo kết quả", joined)
                self.assertIn("| Họ tên | Đơn vị |", joined)
                self.assertIn("| 1 | Vũ Văn Thượng |", joined)
                self.assertIn("Nội dung PDF có chữ", joined)
                self.assertIn('Số văn bản: "123/UBND"', joined)

    def test_show_tooltip_attachments(self):
        exe = detect_browser_executable()
        self.assertTrue(exe)
        tooltip_html = (
            "<b>Danh sách đính kèm </b>(16862/SNN&MT-KTHT): "
            "<div>1.<a target=_blank href='/DownloadFile.aspx?id=1'>bao cao.docx</a></div>"
            "<div>2.<a target=_blank href='/DownloadFile.aspx?id=2'>16862.signed.pdf</a></div>"
        )
        list_html = (
            "<html><head><meta charset='utf-8'></head><body>"
            "<table><thead><tr><th>Số văn bản</th><th>Cơ quan</th><th>Thông tin văn bản</th><th></th></tr></thead>"
            "<tbody><tr>"
            "<td>16862/SNN&amp;MT-KTHT</td><td>Sở NN&amp;MT</td><td>Trích yếu: Báo cáo</td>"
            "<td><span onclick=\"showToolTip(this,'" + tooltip_html.replace("'", "\\'") + "',250);\">"
            "<input type='image' title='Xem file toàn văn' src='/images/attachment.png' onclick='return false;'>"
            "</span></td>"
            "</tr></tbody></table></body></html>"
        )

        class H(http.server.BaseHTTPRequestHandler):
            def log_message(self, *a):
                pass

            def do_GET(self):
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(list_html.encode("utf-8"))

        with socketserver.ThreadingTCPServer(("127.0.0.1", 0), H) as srv:
            threading.Thread(target=srv.serve_forever, daemon=True).start()
            base = f"http://127.0.0.1:{srv.server_address[1]}"
            s = DownloaderSettings(url=base + "/", section="Trang đang mở", all_pages=False, open_detail=True)
            with sync_playwright() as pw:
                b = pw.chromium.launch(executable_path=exe, headless=True)
                page = b.new_page()
                page.goto(base + "/")
                bot = Downloader(s, lambda msg: None, lambda: False)
                bot.connect = lambda: page  # type: ignore
                items = bot.scan()
                b.close()
            self.assertEqual([(a.so_van_ban, a.file_name) for a in items], [
                ("16862/SNN&MT-KTHT", "bao cao.docx"),
                ("16862/SNN&MT-KTHT", "16862.signed.pdf"),
            ])

    def test_convert_existing_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = root / "src"
            out = root / "md"
            src.mkdir()
            f_docx = src / "baocao.docx"
            f_xlsx = src / "baocao.xlsx"
            f_tmp = src / "~$baocao.docx"
            f_bad = src / "anh.png"
            f_docx.write_bytes(make_docx())
            f_xlsx.write_bytes(make_xlsx())
            f_tmp.write_bytes(b"temp")
            f_bad.write_bytes(b"png")

            logs = []
            progress = []
            picked = [str(f_docx), str(f_xlsx), str(f_tmp), str(f_bad), str(src / "missing.docx")]
            n = convert_existing_files(
                picked,
                str(out),
                logs.append,
                lambda: False,
                lambda d, t: progress.append((d, t)),
            )
            self.assertEqual(n, 2, logs)
            self.assertEqual(progress, [(1, 5), (2, 5), (3, 5), (4, 5), (5, 5)])
            mds = sorted(p.name for p in out.glob("*.md"))
            self.assertEqual(mds, ["baocao.md", "baocao_xlsx.md"])
            self.assertIn("# Thông báo kết quả", (out / "baocao.md").read_text(encoding="utf-8"))
            self.assertIn("| 1 | Vũ Văn Thượng |", (out / "baocao_xlsx.md").read_text(encoding="utf-8"))
            self.assertTrue(any("Không hỗ trợ định dạng" in m for m in logs), logs)
            self.assertTrue(any("Không tìm thấy tệp" in m for m in logs), logs)

    def test_convert_existing_files_stop_and_folder(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            src = root / "src"
            sub = src / "con"
            out_files = root / "md_files"
            out_folder = root / "md_folder"
            sub.mkdir(parents=True)
            f1 = src / "a.docx"
            f2 = sub / "b.xlsx"
            f1.write_bytes(make_docx())
            f2.write_bytes(make_xlsx())

            # Test stop after first file
            done_calls = []
            n_stopped = convert_existing_files(
                [str(f1), str(f2)],
                str(out_files),
                lambda m: None,
                lambda: len(done_calls) >= 1,
                lambda d, t: done_calls.append((d, t)),
            )
            self.assertEqual(n_stopped, 1)
            self.assertEqual([p.name for p in out_files.glob("*.md")], ["a.md"])

            # Test folder conversion with progress
            folder_prog = []
            n_folder = convert_existing_folder(
                str(src),
                str(out_folder),
                lambda m: None,
                lambda: False,
                lambda d, t: folder_prog.append((d, t)),
            )
            self.assertEqual(n_folder, 2)
            self.assertEqual(folder_prog, [(1, 2), (2, 2)])
            self.assertTrue((out_folder / "a.md").exists())
            self.assertTrue((out_folder / "con" / "b.md").exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
