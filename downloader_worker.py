"""Playwright worker: scan 'Văn bản đến' on congchuc.quangninh.gov.vn and download attachments."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.parse
import urllib.request
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable, Dict, List, Optional

from converters import CONVERTIBLE_EXT, category_of, convert_to_markdown

LogFn = Callable[[str], None]
StopFn = Callable[[], bool]

DEFAULT_URL = "https://congchuc.quangninh.gov.vn/"
FILE_EXT_RE = r"\.(docx?|docm|rtf|odt|xlsx?|xlsm|csv|ods|pdf|zip|rar|7z|jpe?g|png|tiff?)"


def get_app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


APP_DIR = get_app_dir()
SETTINGS_FILE = APP_DIR / "tai_van_ban_settings.json"
HISTORY_FILE = APP_DIR / "lich_su_tai.json"
CHROME_PROFILE_DIR = APP_DIR / "chrome_profile"

SAVE_MODES = ["Chỉ file gốc", "File gốc + bản .md", "Chỉ bản .md"]
SECTIONS = ["Trang đang mở (không chuyển mục)", "Chưa xử lý", "Đang xử lý", "Đã xử lý", "Tất cả"]


# ====================================================================== models
@dataclass
class Attachment:
    so_van_ban: str
    co_quan: str
    trich_yeu: str
    file_name: str
    href: str
    page_url: str
    frame_url: str
    link_index: int
    selected: bool = True
    status: str = "Chờ"
    saved_path: str = ""

    @property
    def category(self) -> str:
        return category_of(self.file_name)

    @property
    def key(self) -> str:
        raw = f"{self.so_van_ban}|{self.file_name}|{self.href if self.href.startswith('http') else ''}"
        return hashlib.md5(raw.encode("utf-8")).hexdigest()


@dataclass
class DownloaderSettings:
    url: str = DEFAULT_URL
    section: str = "Đang xử lý"
    debug_port: int = 9222
    chrome_path: str = ""
    open_detail: bool = True
    all_pages: bool = False
    max_pages: int = 5
    word_dir: str = r"D:\TaiVe\Word"
    excel_dir: str = r"D:\TaiVe\Excel"
    pdf_dir: str = r"D:\TaiVe\PDF"
    md_dir: str = r"D:\TaiVe\Markdown"
    other_dir: str = r"D:\TaiVe\Khac"
    per_doc_folder: bool = False
    skip_existing: bool = True
    save_mode: str = "Chỉ file gốc"
    get_word: bool = True
    get_excel: bool = True
    get_pdf: bool = True
    get_other: bool = False

    @classmethod
    def load(cls) -> "DownloaderSettings":
        if SETTINGS_FILE.exists():
            try:
                data = json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
                names = set(cls.__dataclass_fields__)
                return cls(**{k: v for k, v in data.items() if k in names})
            except Exception:
                pass
        return cls()

    def save(self) -> None:
        SETTINGS_FILE.write_text(json.dumps(asdict(self), ensure_ascii=False, indent=2), encoding="utf-8")

    def dir_for(self, category: str) -> str:
        return {
            "Word": self.word_dir,
            "Excel": self.excel_dir,
            "PDF": self.pdf_dir,
            "Khác": self.other_dir,
        }.get(category, self.other_dir)

    def wants(self, category: str) -> bool:
        return {
            "Word": self.get_word,
            "Excel": self.get_excel,
            "PDF": self.get_pdf,
        }.get(category, self.get_other)


def load_history() -> Dict[str, str]:
    if HISTORY_FILE.exists():
        try:
            return json.loads(HISTORY_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_history(history: Dict[str, str]) -> None:
    HISTORY_FILE.write_text(json.dumps(history, ensure_ascii=False, indent=1), encoding="utf-8")


def sanitize_name(name: str, max_len: int = 150) -> str:
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", (name or "").strip())
    name = re.sub(r"\s+", " ", name).strip(" .")
    if len(name) > max_len:
        stem, ext = os.path.splitext(name)
        name = stem[: max_len - len(ext)] + ext
    return name or "tai_lieu"


def unique_path(path: Path) -> Path:
    if not path.exists():
        return path
    i = 2
    while True:
        cand = path.with_name(f"{path.stem} ({i}){path.suffix}")
        if not cand.exists():
            return cand
        i += 1


def filename_from_headers(headers: Dict[str, str]) -> str:
    cd = headers.get("content-disposition", "") or ""
    m = re.search(r"filename\*\s*=\s*([^']*)''([^;]+)", cd, re.I)
    if m:
        enc = m.group(1) or "utf-8"
        try:
            return urllib.parse.unquote(m.group(2).strip().strip('"'), encoding=enc)
        except Exception:
            return urllib.parse.unquote(m.group(2).strip().strip('"'))
    m = re.search(r'filename\s*=\s*"?([^";]+)"?', cd, re.I)
    if m:
        raw = m.group(1).strip()
        try:  # servers often send UTF-8 bytes decoded as latin-1
            raw = raw.encode("latin-1").decode("utf-8")
        except Exception:
            pass
        return urllib.parse.unquote(raw)
    return ""


# ====================================================================== chrome
def is_debug_port_open(port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/json/version", timeout=1.5) as resp:
            return resp.status == 200
    except Exception:
        return False


def detect_browser_executable() -> str:
    for p in [
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]:
        if p and os.path.isfile(p):
            return p
    return ""


def launch_chrome(settings: DownloaderSettings, log: LogFn) -> None:
    port = settings.debug_port
    if is_debug_port_open(port):
        log(f"Chrome (cổng {port}) đã mở sẵn - dùng luôn phiên đăng nhập hiện tại.")
        return
    exe = settings.chrome_path.strip() or detect_browser_executable()
    if not exe:
        raise FileNotFoundError("Không tìm thấy Chrome/Edge trên máy.")
    CHROME_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    subprocess.Popen(
        [exe, f"--remote-debugging-port={port}", f"--user-data-dir={CHROME_PROFILE_DIR}",
         "--no-first-run", "--no-default-browser-check", settings.url],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    for _ in range(40):
        if is_debug_port_open(port):
            log("Đã mở Chrome. Hãy đăng nhập rồi mở mục 'Văn bản đến'.")
            return
        time.sleep(0.4)
    raise TimeoutError(f"Không kết nối được Chrome ở cổng {port}.")


# ====================================================================== JS
_JS_SCAN_LINKS = r"""
(extRe) => {
  const EXT = new RegExp(extRe + '(\\?|#|$|\\s|\\))', 'i');
  const HANDLER = /(download|downfile|getfile|taifile|tai_file|dinhkem|attach|filehandler|viewfile|showfile)/i;
  const clean = s => (s || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  const deacc = s => clean(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
  const visible = el => { const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };

  const headerMap = (table) => {
    if (!table) return {};
    let ths = Array.from(table.querySelectorAll('thead th, thead td'));
    if (!ths.length) { const fr = table.querySelector('tr'); if (fr) ths = Array.from(fr.querySelectorAll('th')); }
    const map = {};
    ths.forEach((th, i) => {
      const t = deacc(th.innerText);
      if (map.so === undefined && (t.includes('so ky hieu') || t.includes('so van ban') || t === 'so' || t.includes('so hieu') || t.includes('ky hieu'))) map.so = i;
      if (map.cq === undefined && (t.includes('co quan') || t.includes('noi gui') || t.includes('don vi ban hanh') || t.includes('noi ban hanh'))) map.cq = i;
      if (map.ty === undefined && t.includes('trich yeu')) map.ty = i;
    });
    return map;
  };

  const rowInfo = (el) => {
    const row = el.closest('tr');
    if (!row) return { so: '', cq: '', ty: '' };
    const cells = Array.from(row.children).map(c => clean(c.innerText));
    const map = headerMap(row.closest('table'));
    let so = map.so !== undefined ? (cells[map.so] || '') : '';
    let cq = map.cq !== undefined ? (cells[map.cq] || '') : '';
    let ty = map.ty !== undefined ? (cells[map.ty] || '') : '';
    if (!so) { const c = cells.find(x => /^\S*\d+\s*\/\s*[\wĐđÀ-ỹ\-]+/.test(x) && x.length < 50); so = c || ''; }
    return { so, cq, ty };
  };

  // label/value detail pages: "Số ký hiệu: 123/UBND"
  const pageField = (labels) => {
    const nodes = Array.from(document.querySelectorAll('td, th, label, span, div, b, strong'));
    for (const n of nodes) {
      if (n.children.length > 2) continue;
      const t = deacc(n.innerText);
      if (!t || t.length > 40) continue;
      if (labels.some(l => t.replace(/[:：*]/g, '').trim() === l)) {
        let v = n.nextElementSibling;
        if (!v && n.parentElement) v = n.parentElement.nextElementSibling;
        const val = v ? clean(v.innerText || v.value || '') : '';
        if (val && val.length < 300) return val;
      }
    }
    return '';
  };
  const pageSo = pageField(['so ky hieu', 'so/ky hieu', 'so / ky hieu', 'so van ban', 'so hieu']);
  const pageCq = pageField(['co quan ban hanh', 'noi gui', 'don vi ban hanh', 'co quan gui', 'noi ban hanh']);
  const pageTy = pageField(['trich yeu']);

  const out = [];
  let idx = 0;
  document.querySelectorAll('[data-tvb-link]').forEach(e => e.removeAttribute('data-tvb-link'));
  for (const a of Array.from(document.querySelectorAll('a'))) {
    if (!visible(a)) continue;
    const text = clean(a.innerText || a.title || '');
    const href = a.href || '';
    const onclick = a.getAttribute('onclick') || '';
    let hrefDec = href; try { hrefDec = decodeURIComponent(href); } catch (e) {}
    const textIsFile = EXT.test(text + ' ');
    const hrefIsFile = EXT.test(hrefDec);
    const handler = HANDLER.test(href + ' ' + onclick);
    if (!textIsFile && !hrefIsFile && !handler) continue;
    let name = '';
    if (textIsFile) name = text;
    else if (hrefIsFile) { const m = hrefDec.match(new RegExp('([^/\\\\?=&]+' + extRe + ')', 'i')); name = m ? m[1] : ''; }
    else name = text;
    const ri = rowInfo(a);
    a.setAttribute('data-tvb-link', String(idx));
    out.push({
      idx, name, href: href.toLowerCase().startsWith('javascript') ? '' : href,
      so: ri.so || pageSo, cq: ri.cq || pageCq, ty: ri.ty || pageTy,
    });
    idx++;
  }
  return out;
}
"""

_JS_LIST_ROWS = r"""
() => {
  const clean = s => (s || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  const deacc = s => clean(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd');
  // choose the data grid: table whose header mentions 'thong tin van ban', 'trich yeu', or 'so van ban' + 'co quan'
  let best = null, bestRows = 0;
  for (const t of Array.from(document.querySelectorAll('table'))) {
    const head = deacc((t.querySelector('thead') || t.querySelector('tr') || t).innerText);
    const isDocTable = head.includes('thong tin van ban') || head.includes('trich yeu')
                    || (head.includes('so van ban') && head.includes('co quan'));
    if (!isDocTable) continue;
    const rows = Array.from(t.querySelectorAll('tbody > tr, :scope > tr')).filter(r => r.querySelectorAll('td').length >= 3);
    if (rows.length > bestRows) { best = t; bestRows = rows.length; }
  }
  if (!best) return { ok: false, rows: [] };
  let ths = Array.from(best.querySelectorAll('thead th, thead td'));
  if (!ths.length) { const fr = best.querySelector('tr'); if (fr) ths = Array.from(fr.children); }
  const map = {};
  ths.forEach((th, i) => {
    const t = deacc(th.innerText);
    if (map.so === undefined && (t.includes('so ky hieu') || t.includes('so van ban') || t.includes('ky hieu') || t === 'so')) map.so = i;
    if (map.cq === undefined && (t.includes('co quan') || t.includes('noi gui') || t.includes('don vi ban hanh'))) map.cq = i;
    if (map.ty === undefined && (t.includes('trich yeu') || t.includes('thong tin van ban'))) map.ty = i;
  });
  document.querySelectorAll('[data-tvb-row], [data-tvb-clip]').forEach(e => {
    e.removeAttribute('data-tvb-row');
    e.removeAttribute('data-tvb-clip');
  });
  const rows = Array.from(best.querySelectorAll('tbody > tr, :scope > tr')).filter(r => {
    if (r.querySelectorAll('td').length < 3) return false;
    if (r.querySelector('input[type="text"], input[type="search"]')) return false; // skip filter row
    return clean(r.innerText).length > 5;
  });
  const out = [];
  rows.forEach((r, i) => {
    const cells = Array.from(r.children);
    const txt = cells.map(c => clean(c.innerText));
    let link = null;
    if (map.ty !== undefined && cells[map.ty]) {
      link = cells[map.ty].querySelector('a') || cells[map.ty];
    }
    if (!link) link = Array.from(r.querySelectorAll('a')).find(a => clean(a.innerText).length > 15) || r.querySelector('a');
    if (link) link.setAttribute('data-tvb-row', String(i));

    // Find paperclip / attachment icon in the row if any
    const clip = Array.from(r.querySelectorAll('a, span, i, img, button, input')).find(el => {
      const cls = (el.className || '').toLowerCase();
      const title = deacc(el.getAttribute('title') || el.getAttribute('alt') || '');
      const src = (el.getAttribute('src') || '').toLowerCase();
      const oc = (el.getAttribute('onclick') || '').toLowerCase();
      return cls.includes('paperclip') || cls.includes('attach') || title.includes('dinh kem')
          || title.includes('tep') || title.includes('toan van')
          || src.includes('attach') || src.includes('clip') || oc.includes('showtooltip');
    });
    if (clip) {
      const clickTarget = clip.closest('a, button') || clip;
      clickTarget.setAttribute('data-tvb-clip', String(i));
    }

    // Extract inline attachment links embedded in showToolTip(this, '...<a>...</a>...')
    const inlineAtts = [];
    for (const el of Array.from(r.querySelectorAll('[onclick*="showToolTip"], [onclick*="showtooltip"]'))) {
      const oc = el.getAttribute('onclick') || '';
      const m = oc.match(/showToolTip\s*\(\s*this\s*,\s*(?:'((?:\\.|[^\\'])*)'|"((?:\\.|[^\\"])*)")/i);
      if (!m) continue;
      const rawHtml = (m[1] !== undefined ? m[1] : m[2]).replace(/\\'/g, "'").replace(/\\"/g, '"');
      const box = document.createElement('div');
      box.innerHTML = rawHtml;
      for (const a of Array.from(box.querySelectorAll('a'))) {
        const rawHref = a.getAttribute('href') || '';
        if (!rawHref || rawHref.toLowerCase().startsWith('javascript')) continue;
        let absHref = rawHref;
        try { absHref = new URL(rawHref, location.href).href; } catch (e) {}
        const name = clean(a.innerText || a.textContent || a.title || '');
        inlineAtts.push({ name: name || 'tep_dinh_kem', href: absHref });
      }
    }

    let so = map.so !== undefined ? txt[map.so] : '';
    if (!so) so = txt.find(x => /\d+\s*\/\s*[\wĐđÀ-ỹ\-]+/.test(x) && x.length < 50) || '';
    let ty = map.ty !== undefined ? txt[map.ty] : '';
    const mTy = ty.match(/Trích yếu:\s*(.+)$/i);
    if (mTy) ty = mTy[1].trim();

    const href = (link && link.tagName === 'A' && link.href && !link.href.toLowerCase().startsWith('javascript')) ? link.href : '';
    out.push({
      i,
      so,
      cq: map.cq !== undefined ? txt[map.cq] : '',
      ty,
      href,
      clickable: !!link,
      hasClip: !!clip,
      inlineAtts,
    });
  });
  return { ok: true, rows: out };
}
"""


# ====================================================================== worker
class Downloader:
    def __init__(self, settings: DownloaderSettings, log: LogFn, stop: StopFn):
        self.s = settings
        self.log = log
        self.stop = stop
        self._pw = None
        self._browser = None
        self.page = None

    # ---------------------------------------------------------- connection
    def connect(self):
        from playwright.sync_api import sync_playwright

        if not is_debug_port_open(self.s.debug_port):
            raise RuntimeError("Chưa mở Chrome. Bấm '1. Mở Chrome & Đăng nhập' trước.")
        if self._pw is None:
            self._pw = sync_playwright().start()
        self._browser = self._pw.chromium.connect_over_cdp(f"http://127.0.0.1:{self.s.debug_port}")
        pages = [p for ctx in self._browser.contexts for p in ctx.pages]
        page = None
        for p in reversed(pages):
            if "quangninh.gov.vn" in (p.url or "").lower():
                page = p
                break
        if page is None:
            page = pages[-1] if pages else self._browser.contexts[0].new_page()
            if "quangninh.gov.vn" not in (page.url or ""):
                page.goto(self.s.url, wait_until="domcontentloaded")
        page.on("dialog", lambda d: d.accept())
        self.page = page
        return page

    def close(self) -> None:
        try:
            if self._pw:
                self._pw.stop()
        except Exception:
            pass
        self._pw = None

    def _frames(self, page) -> list:
        return [page.main_frame] + [f for f in page.frames if f != page.main_frame]

    def _wait_idle(self, page, timeout=15000) -> None:
        try:
            page.wait_for_load_state("domcontentloaded", timeout=timeout)
            page.wait_for_load_state("networkidle", timeout=5000)
        except Exception:
            pass

    # ---------------------------------------------------------- section
    def open_section(self, page) -> None:
        sec = self.s.section
        if not sec or sec.startswith("Trang đang mở"):
            return
        js = r"""(name) => {
            const deacc = s => (s||'').replace(/\s+/g,' ').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d');
            const target = deacc(name);
            const els = Array.from(document.querySelectorAll('a, li, span, button, div'))
              .filter(e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0; });
            let hit = els.find(e => e.tagName === 'A' && deacc(e.innerText).replace(/\(\d+\)/,'').replace(/\d+$/,'').trim() === target)
                   || els.find(e => deacc(e.innerText).replace(/\(\d+\)/,'').replace(/\d+$/,'').trim() === target && e.children.length <= 3);
            if (!hit) return false;
            hit.click();
            return true;
        }"""
        js_visible = r"""(name) => {
            const deacc = s => (s||'').replace(/\s+/g,' ').trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d');
            const target = deacc(name);
            return Array.from(document.querySelectorAll('a, li, span, button, div')).some(e => {
                const r = e.getBoundingClientRect();
                return r.width > 0 && r.height > 0 && deacc(e.innerText).replace(/\(\d+\)/,'').replace(/\d+$/,'').trim() === target;
            });
        }"""
        # Only expand 'Văn bản đến' if target subsection is not already visible (avoid toggling it closed!)
        sec_visible = any(
            f.evaluate(js_visible, sec) for f in self._frames(page) if not self._safe_skip(f)
        )
        if not sec_visible:
            for f in self._frames(page):
                try:
                    f.evaluate(js, "Văn bản đến")
                except Exception:
                    pass
            time.sleep(0.8)
        for f in self._frames(page):
            try:
                if f.evaluate(js, sec):
                    self.log(f"Đã mở mục '{sec}'.")
                    self._wait_idle(page)
                    time.sleep(1.0)
                    return
            except Exception:
                continue
        self.log(f"Không thấy mục '{sec}' trên trang - quét trang đang mở.")

    @staticmethod
    def _safe_skip(f) -> bool:
        try:
            _ = f.url
            return False
        except Exception:
            return True

    # ---------------------------------------------------------- scanning
    def _scan_links_in_page(self, page) -> List[Attachment]:
        found: List[Attachment] = []
        for f in self._frames(page):
            try:
                items = f.evaluate(_JS_SCAN_LINKS, FILE_EXT_RE)
            except Exception:
                continue
            for it in items:
                name = it.get("name") or ""
                if not re.search(FILE_EXT_RE + r"$", name, re.I):
                    # keep handler links; real name resolved during download
                    name = name or "tep_dinh_kem"
                found.append(Attachment(
                    so_van_ban=it.get("so", ""), co_quan=it.get("cq", ""), trich_yeu=it.get("ty", ""),
                    file_name=name, href=it.get("href", ""), page_url=page.url, frame_url=f.url,
                    link_index=int(it["idx"]),
                ))
        return found

    def _next_page(self, page, page_no: int) -> bool:
        js = r"""(nextNo) => {
            const clean = s => (s||'').replace(/\s+/g,' ').trim();
            const vis = e => { const r = e.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
            const links = Array.from(document.querySelectorAll('a, button, input[type=button], input[type=submit]')).filter(vis);
            const label = e => clean(e.tagName === 'INPUT' ? e.value : e.innerText);
            let hit = links.find(e => label(e) === String(nextNo));
            if (!hit) hit = links.find(e => ['>', '›', 'Sau', 'Trang sau', 'Next', 'Tiếp'].includes(label(e)) && !e.disabled && !(e.className||'').includes('disabled'));
            if (!hit) return false;
            hit.click();
            return true;
        }"""
        for f in self._frames(page):
            try:
                if f.evaluate(js, page_no + 1):
                    self._wait_idle(page)
                    time.sleep(1.0)
                    return True
            except Exception:
                continue
        return False

    def _list_rows(self, page):
        for f in self._frames(page):
            try:
                res = f.evaluate(_JS_LIST_ROWS)
            except Exception:
                continue
            if res and res.get("ok") and res.get("rows"):
                return f, res["rows"]
        return None, []

    def _scan_details(self, page) -> List[Attachment]:
        frame, rows = self._list_rows(page)
        if not rows:
            self.log("Không nhận ra bảng danh sách văn bản (cột 'Thông tin văn bản' / 'Trích yếu').")
            return []
        self.log(f"  Thấy {len(rows)} văn bản trong trang, đang quét tệp đính kèm...")
        results: List[Attachment] = []
        list_url = page.url
        ctx = page.context
        for row in rows:
            if self.stop():
                break
            atts: List[Attachment] = []
            if row.get("inlineAtts") and frame is not None:
                for idx, item in enumerate(row["inlineAtts"]):
                    atts.append(Attachment(
                        so_van_ban=row.get("so", ""),
                        co_quan=row.get("cq", ""),
                        trich_yeu=row.get("ty", ""),
                        file_name=item.get("name") or "tep_dinh_kem",
                        href=item.get("href", ""),
                        page_url=list_url,
                        frame_url=frame.url,
                        link_index=idx,
                    ))
            if not atts and row.get("hasClip") and frame is not None:
                try:
                    frame.locator(f'[data-tvb-clip="{row["i"]}"]').first.click()
                    self._wait_idle(page)
                    time.sleep(0.8)
                    atts = self._scan_links_in_page(page)
                    if page.url != list_url:
                        page.go_back(wait_until="domcontentloaded")
                    else:
                        self._close_popup(page)
                    self._wait_idle(page)
                    time.sleep(0.5)
                    frame, _ = self._list_rows(page)
                    if frame is None:
                        page.goto(list_url, wait_until="domcontentloaded")
                        self._wait_idle(page)
                        frame, _ = self._list_rows(page)
                except Exception as exc:
                    self.log(f"  ! Lỗi bấm ghim đính kèm {row.get('so')}: {exc}")

            if not atts and row.get("href"):
                detail = ctx.new_page()
                try:
                    detail.goto(row["href"], wait_until="domcontentloaded", timeout=30000)
                    self._wait_idle(detail)
                    atts = self._scan_links_in_page(detail)
                finally:
                    detail.close()
            elif not atts and row.get("clickable") and frame is not None:
                try:
                    frame.locator(f'[data-tvb-row="{row["i"]}"]').first.click()
                    self._wait_idle(page)
                    time.sleep(1.0)
                    atts = self._scan_links_in_page(page)
                    # back to list
                    if page.url != list_url:
                        page.go_back(wait_until="domcontentloaded")
                    else:
                        self._close_popup(page)
                    self._wait_idle(page)
                    time.sleep(0.6)
                    frame, _ = self._list_rows(page)
                    if frame is None:
                        page.goto(list_url, wait_until="domcontentloaded")
                        self._wait_idle(page)
                        frame, _ = self._list_rows(page)
                except Exception as exc:
                    self.log(f"  ! Lỗi mở văn bản {row.get('so')}: {exc}")
            for a in atts:
                a.so_van_ban = a.so_van_ban or row.get("so", "")
                a.co_quan = a.co_quan or row.get("cq", "")
                a.trich_yeu = a.trich_yeu or row.get("ty", "")
            self.log(f"  - {row.get('so') or '(không số)'}: {len(atts)} tệp")
            results.extend(atts)
        return results

    def _close_popup(self, page) -> None:
        for f in self._frames(page):
            try:
                f.evaluate(r"""() => {
                    const b = Array.from(document.querySelectorAll('button, a, span, input[type=button]')).find(e => {
                        const t = (e.innerText || e.value || e.title || '').trim().toLowerCase();
                        const r = e.getBoundingClientRect();
                        return r.width > 0 && ['đóng', 'close', '×', 'x', 'trở về', 'quay lại'].includes(t);
                    });
                    if (b) b.click();
                }""")
            except Exception:
                pass

    def scan(self) -> List[Attachment]:
        page = self.connect()
        try:
            page.bring_to_front()
        except Exception:
            pass
        self.open_section(page)
        all_items: List[Attachment] = []
        pages = max(1, int(self.s.max_pages)) if self.s.all_pages else 1
        for page_no in range(1, pages + 1):
            if self.stop():
                break
            self.log(f"Quét trang {page_no}...")
            items = self._scan_links_in_page(page)
            if self.s.open_detail or not items:
                detail_items = self._scan_details(page)
                if detail_items:
                    items = detail_items
            all_items.extend(items)
            if page_no < pages and not self._next_page(page, page_no):
                self.log("Hết trang.")
                break
        # dedupe
        seen, unique = set(), []
        for a in all_items:
            k = (a.so_van_ban, a.file_name, a.href or f"{a.page_url}#{a.link_index}")
            if k in seen:
                continue
            seen.add(k)
            unique.append(a)
        return unique

    # ---------------------------------------------------------- downloading
    def _target_dir(self, base: str, att: Attachment) -> Path:
        d = Path(base)
        if self.s.per_doc_folder and att.so_van_ban:
            d = d / sanitize_name(att.so_van_ban.replace("/", "-"), 80)
        d.mkdir(parents=True, exist_ok=True)
        return d

    def _save_response_file(self, headers: Dict[str, str], body: bytes, att: Attachment, tmp_dir: Path) -> Optional[Path]:
        ctype = headers.get("content-type", "").lower()
        name = filename_from_headers(headers)
        if "text/html" in ctype and not name:
            return None  # probably a viewer page or login page -> fall back to click
        if not name or not Path(name).suffix:
            name = att.file_name if Path(att.file_name).suffix else (name or att.file_name)
        if not Path(name).suffix:
            ext = {"application/pdf": ".pdf",
                   "application/msword": ".doc",
                   "application/vnd.openxmlformats-officedocument.wordprocessingml.document": ".docx",
                   "application/vnd.ms-excel": ".xls",
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": ".xlsx"}.get(ctype.split(";")[0], "")
            name += ext
        out = tmp_dir / sanitize_name(name)
        out.write_bytes(body)
        return out

    def _fetch_in_page(self, page, att: Attachment, tmp_dir: Path) -> Optional[Path]:
        import base64
        res = page.evaluate("""async (url) => {
            const r = await fetch(url, { credentials: 'include' });
            const buf = new Uint8Array(await r.arrayBuffer());
            let bin = '';
            const chunk = 0x8000;
            for (let i = 0; i < buf.length; i += chunk) {
                bin += String.fromCharCode.apply(null, buf.subarray(i, i + chunk));
            }
            return {
                ok: r.ok,
                status: r.status,
                ct: r.headers.get('content-type') || '',
                cd: r.headers.get('content-disposition') || '',
                b64: btoa(bin),
            };
        }""", att.href)
        if not res.get("ok"):
            raise RuntimeError(f"HTTP {res.get('status')}")
        headers = {"content-type": res.get("ct", ""), "content-disposition": res.get("cd", "")}
        return self._save_response_file(headers, base64.b64decode(res["b64"]), att, tmp_dir)

    def _fetch_by_request(self, page, att: Attachment, tmp_dir: Path) -> Optional[Path]:
        try:
            resp = page.context.request.get(att.href, timeout=90000)
        except Exception:
            return self._fetch_in_page(page, att, tmp_dir)
        if not resp.ok:
            raise RuntimeError(f"HTTP {resp.status}")
        headers = {k.lower(): v for k, v in resp.headers.items()}
        return self._save_response_file(headers, resp.body(), att, tmp_dir)

    def _fetch_by_click(self, page, att: Attachment, tmp_dir: Path) -> Path:
        if page.url != att.page_url:
            page.goto(att.page_url, wait_until="domcontentloaded")
            self._wait_idle(page)
        frame = next((f for f in self._frames(page) if f.url == att.frame_url), page.main_frame)
        frame.evaluate(_JS_SCAN_LINKS, FILE_EXT_RE)  # re-mark links
        loc = frame.locator(f'[data-tvb-link="{att.link_index}"]').first
        with page.expect_download(timeout=45000) as dl_info:
            loc.click()
        dl = dl_info.value
        out = tmp_dir / sanitize_name(dl.suggested_filename or att.file_name)
        dl.save_as(str(out))
        return out

    def download(self, items: List[Attachment], on_status: Callable[[Attachment], None]) -> Dict[str, int]:
        page = self.connect()
        history = load_history()
        stats = {"ok": 0, "skip": 0, "err": 0, "md": 0}
        mode = self.s.save_mode
        want_md = mode != SAVE_MODES[0]
        keep_original = mode != SAVE_MODES[2]
        tmp_root = Path(tempfile.mkdtemp(prefix="tai_vb_"))
        try:
            for att in items:
                if self.stop():
                    break
                if not att.selected:
                    continue
                name_known = bool(re.search(FILE_EXT_RE + r"$", att.file_name, re.I))
                if name_known and not self.s.wants(att.category):
                    att.status = "Bỏ qua (loại)"
                    on_status(att)
                    continue
                if self.s.skip_existing and att.key in history and Path(history[att.key]).exists():
                    att.status = "Đã có"
                    att.saved_path = history[att.key]
                    stats["skip"] += 1
                    on_status(att)
                    continue
                att.status = "Đang tải"
                on_status(att)
                tmp_dir = tmp_root / att.key
                tmp_dir.mkdir(parents=True, exist_ok=True)
                try:
                    got: Optional[Path] = None
                    if att.href.startswith("http"):
                        got = self._fetch_by_request(page, att, tmp_dir)
                    if got is None:
                        got = self._fetch_by_click(page, att, tmp_dir)
                    att.file_name = got.name
                    cat = category_of(got.name)
                    if not self.s.wants(cat):
                        att.status = "Bỏ qua (loại)"
                        on_status(att)
                        continue
                    final_paths = []
                    if keep_original or got.suffix.lower() not in CONVERTIBLE_EXT:
                        dest_dir = self._target_dir(self.s.dir_for(cat), att)
                        dest = dest_dir / got.name
                        if self.s.skip_existing and dest.exists() and dest.stat().st_size == got.stat().st_size:
                            pass
                        else:
                            dest = unique_path(dest)
                            shutil.copy2(got, dest)
                        final_paths.append(dest)
                    if want_md and got.suffix.lower() in CONVERTIBLE_EXT:
                        md_dir = self._target_dir(self.s.md_dir, att)
                        md_path = unique_path(md_dir / (got.stem + ".md"))
                        try:
                            convert_to_markdown(got, md_path, {
                                "Số văn bản": att.so_van_ban,
                                "Cơ quan": att.co_quan,
                                "Trích yếu": att.trich_yeu,
                                "Tệp gốc": got.name,
                            })
                            final_paths.append(md_path)
                            stats["md"] += 1
                        except Exception as exc:
                            self.log(f"  ! Không chuyển được .md cho {got.name}: {exc}")
                            if not keep_original:  # keep original so nothing is lost
                                dest = unique_path(self._target_dir(self.s.dir_for(cat), att) / got.name)
                                shutil.copy2(got, dest)
                                final_paths.append(dest)
                    att.saved_path = str(final_paths[0]) if final_paths else ""
                    att.status = "Xong" + (" + .md" if any(str(p).endswith(".md") for p in final_paths) and keep_original else "")
                    if att.saved_path:
                        history[att.key] = att.saved_path
                        save_history(history)
                    stats["ok"] += 1
                    self.log(f"✔ {att.so_van_ban or ''} {got.name} -> {', '.join(str(p) for p in final_paths)}")
                except Exception as exc:
                    att.status = "Lỗi"
                    stats["err"] += 1
                    self.log(f"✖ Lỗi tải '{att.file_name}': {exc}")
                on_status(att)
        finally:
            shutil.rmtree(tmp_root, ignore_errors=True)
        return stats

    # ---------------------------------------------------------- debug
    def inspect(self) -> str:
        page = self.connect()
        lines = [f"URL: {page.url}", f"Số frame: {len(page.frames)}"]
        for i, f in enumerate(page.frames):
            try:
                links = f.evaluate(_JS_SCAN_LINKS, FILE_EXT_RE)
                _, rows = self._list_rows(page) if i == 0 else (None, [])
                lines.append(f"\n[Frame {i}] {f.url}\n  Link tệp: {len(links)}")
                for l in links[:40]:
                    lines.append(f"    - {l['name']} | so={l['so']} | href={l['href'][:120]}")
                if rows:
                    lines.append(f"  Dòng văn bản: {len(rows)}")
                    for r in rows[:20]:
                        lines.append(f"    - {r['so']} | {r['cq'][:40]} | href={r['href'][:100]}")
            except Exception as exc:
                lines.append(f"[Frame {i}] lỗi: {exc}")
        return "\n".join(lines)


def convert_existing_folder(
    src_dir: str,
    md_dir: str,
    log: LogFn,
    stop: StopFn,
    on_progress: Optional[Callable[[int, int], None]] = None,
) -> int:
    """Offline: convert every Word/Excel/PDF in src_dir (recursive) to Markdown."""
    src = Path(src_dir)
    files = [
        p
        for p in sorted(src.rglob("*"))
        if p.is_file() and p.suffix.lower() in CONVERTIBLE_EXT and not p.name.startswith("~$")
    ]
    total = len(files)
    count = 0
    written: set[Path] = set()
    for idx, p in enumerate(files, start=1):
        if stop():
            break
        rel = p.relative_to(src).with_suffix(".md")
        out = Path(md_dir) / rel
        if out in written:
            out = unique_path(out.with_name(f"{p.stem}_{p.suffix.lstrip('.').lower()}.md"))
        try:
            convert_to_markdown(p, out)
            written.add(out)
            count += 1
            log(f"✔ {p.name} -> {out}")
        except Exception as exc:
            log(f"✖ {p.name}: {exc}")
        if on_progress:
            on_progress(idx, total)
    return count


def convert_existing_files(
    file_paths: List[str],
    md_dir: str,
    log: LogFn,
    stop: StopFn,
    on_progress: Optional[Callable[[int, int], None]] = None,
) -> int:
    """Offline: convert selected individual Word/Excel/PDF files to Markdown."""
    total = len(file_paths)
    count = 0
    out_root = Path(md_dir)
    written: set[Path] = set()
    for idx, fp in enumerate(file_paths, start=1):
        if stop():
            break
        p = Path(fp)
        if not p.is_file():
            log(f"✖ Không tìm thấy tệp: {fp}")
        elif p.name.startswith("~$"):
            log(f"✖ Bỏ qua tệp tạm Office: {p.name}")
        elif p.suffix.lower() not in CONVERTIBLE_EXT:
            log(f"✖ Không hỗ trợ định dạng '{p.suffix}': {p.name}")
        else:
            out = out_root / (p.stem + ".md")
            if out in written:
                out = unique_path(out_root / f"{p.stem}_{p.suffix.lstrip('.').lower()}.md")
            try:
                convert_to_markdown(p, out)
                written.add(out)
                count += 1
                log(f"✔ {p.name} -> {out}")
            except Exception as exc:
                log(f"✖ {p.name}: {exc}")
        if on_progress:
            on_progress(idx, total)
    return count
