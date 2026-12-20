"""Tool Tự Động Tải Văn Bản (Word / Excel / PDF / Markdown) - congchuc.quangninh.gov.vn"""
from __future__ import annotations

import os
import queue
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, font as tkfont, messagebox, ttk
from typing import Dict, List, Optional, Tuple

from PIL import Image, ImageDraw, ImageTk

from converters import category_of
from downloader_worker import (
    APP_DIR,
    SAVE_MODES,
    SECTIONS,
    Attachment,
    Downloader,
    DownloaderSettings,
    convert_existing_files,
    convert_existing_folder,
    launch_chrome,
)

# Enable crisp High-DPI rendering on Windows
try:
    import ctypes

    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

# =====================================================================
# Fluent Light Design System (Windows 11 / Linear Inspired)
# =====================================================================
C_APP_BG = "#F6F8FB"          # Main workspace canvas
C_SIDEBAR = "#FFFFFF"         # Sidebar surface
C_SIDEBAR_BD = "#E4E9F2"      # Sidebar right divider
C_NAV_HOVER = "#F1F5F9"       # Sidebar item hover
C_NAV_ACTIVE = "#EEF2FF"      # Sidebar active item bg
C_NAV_ACTIVE_FG = "#4338CA"   # Sidebar active item text

C_CARD = "#FFFFFF"            # Card surface
C_CARD_BD = "#E4E9F2"         # Subtle card border
C_SURFACE_SUB = "#F8FAFC"     # Subtle tinted sub-surface
C_DIVIDER = "#EDF2F7"         # Hairline divider

C_TEXT = "#0F172A"            # Slate 900 - primary text
C_TEXT_2 = "#475569"          # Slate 600 - secondary text
C_MUTED = "#64748B"           # Slate 500 - muted labels

C_PRIMARY = "#4F46E5"         # Indigo 600 - primary CTA
C_PRIMARY_H = "#4338CA"       # Indigo 700 - hover
C_PRIMARY_P = "#3730A3"       # Indigo 800 - pressed
C_PRIMARY_SOFT = "#EEF2FF"    # Indigo 50 - soft CTA / pill
C_PRIMARY_SOFT_H = "#E0E7FF"  # Indigo 100 - hover
C_PRIMARY_SOFT_BD = "#C7D2FE" # Indigo 200 - border

C_SUCCESS = "#059669"         # Emerald 600 - download CTA
C_SUCCESS_H = "#047857"       # Emerald 700
C_SUCCESS_P = "#065F46"       # Emerald 800
C_SUCCESS_SOFT = "#ECFDF5"    # Emerald 50
C_SUCCESS_FG = "#047857"

C_DANGER = "#E11D48"          # Rose 600 - stop CTA
C_DANGER_H = "#BE123C"        # Rose 700
C_DANGER_P = "#9F1239"        # Rose 800
C_DANGER_SOFT = "#FFF1F2"
C_DANGER_FG = "#BE123C"

C_SEC_BG = "#FFFFFF"          # Secondary button
C_SEC_H = "#F1F5F9"
C_SEC_P = "#E2E8F0"
C_SEC_BD = "#CBD5E1"

C_DISABLED_BG = "#E2E8F0"
C_DISABLED_FG = "#94A3B8"
C_DISABLED_BD = "#E2E8F0"

C_INPUT_BG = "#FFFFFF"
C_INPUT_BD = "#CBD5E1"
C_INPUT_FOCUS = "#6366F1"

C_LOG_BG = "#0F172A"
C_LOG_HEADER = "#1E293B"
C_LOG_FG = "#E2E8F0"

FONT_FAMILY = "Segoe UI"


def _hex_to_rgba(color: str, alpha: int = 255) -> Tuple[int, int, int, int]:
    c = color.lstrip("#")
    return (int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16), alpha)


def _make_rounded_rect_img(
    width: int,
    height: int,
    radius: int,
    fill: str,
    border: Optional[str] = None,
    bg: str = C_CARD,
    border_width: int = 1,
) -> ImageTk.PhotoImage:
    """Create a 3x supersampled anti-aliased rounded rectangle PhotoImage."""
    scale = 3
    w, h = max(2, width) * scale, max(2, height) * scale
    r = min(radius * scale, w // 2, h // 2)
    img = Image.new("RGBA", (w, h), _hex_to_rgba(bg, 255))
    draw = ImageDraw.Draw(img)
    pad = scale // 2
    box = [pad, pad, w - 1 - pad, h - 1 - pad]
    if border and border != fill:
        draw.rounded_rectangle(
            box,
            radius=r,
            fill=_hex_to_rgba(fill),
            outline=_hex_to_rgba(border),
            width=max(1, border_width * scale),
        )
    else:
        draw.rounded_rectangle(box, radius=r, fill=_hex_to_rgba(fill))
    img = img.resize((max(2, width), max(2, height)), Image.Resampling.LANCZOS)
    return ImageTk.PhotoImage(img)


def _apply_win11_titlebar(root: tk.Tk) -> None:
    """Style Windows 11 native title bar to blend with the light Fluent theme."""
    try:
        import ctypes

        root.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(root.winfo_id())
        if not hwnd:
            hwnd = root.winfo_id()
        # COLORREF is 0x00BBGGRR -> #FFFFFF = 0x00FFFFFF, #0F172A = 0x002A170F
        caption_color = ctypes.c_int(0x00FBF8F6)  # #F6F8FB in BGR
        text_color = ctypes.c_int(0x002A170F)     # #0F172A in BGR
        border_color = ctypes.c_int(0x00F2E9E4)   # #E4E9F2 in BGR
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(caption_color), 4)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 36, ctypes.byref(text_color), 4)
        ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 34, ctypes.byref(border_color), 4)
    except Exception:
        pass


# =====================================================================
# Custom Modern Widgets
# =====================================================================
class RoundedButton(tk.Canvas):
    """Crisp anti-aliased rounded button using PIL surfaces + native ClearType text."""

    VARIANTS = {
        "primary": (C_PRIMARY, "#FFFFFF", C_PRIMARY_H, C_PRIMARY_P, C_PRIMARY),
        "success": (C_SUCCESS, "#FFFFFF", C_SUCCESS_H, C_SUCCESS_P, C_SUCCESS),
        "danger": (C_DANGER, "#FFFFFF", C_DANGER_H, C_DANGER_P, C_DANGER),
        "soft": (C_PRIMARY_SOFT, C_PRIMARY_H, C_PRIMARY_SOFT_H, "#C7D2FE", C_PRIMARY_SOFT_BD),
        "secondary": (C_SEC_BG, C_TEXT, C_SEC_H, C_SEC_P, C_SEC_BD),
        "ghost": (C_SURFACE_SUB, C_TEXT_2, C_NAV_HOVER, C_SEC_P, C_CARD_BD),
    }

    def __init__(
        self,
        master,
        text: str,
        command=None,
        variant: str = "secondary",
        font_spec=(FONT_FAMILY, 9, "bold"),
        padx: int = 14,
        height: int = 34,
        radius: int = 8,
        min_width: int = 0,
        parent_bg: Optional[str] = None,
        state: str = tk.NORMAL,
    ):
        self._text = text
        self._command = command
        self._variant = variant
        self._font_spec = font_spec
        self._padx = padx
        self._height = height
        self._radius = radius
        self._min_width = min_width
        self._state = state
        self._hovered = False
        self._pressed = False

        if parent_bg is None:
            try:
                parent_bg = master.cget("bg")
            except Exception:
                parent_bg = C_CARD
        self._parent_bg = parent_bg

        self._font = tkfont.Font(
            family=font_spec[0],
            size=font_spec[1],
            weight=font_spec[2] if len(font_spec) > 2 else "normal",
        )
        w = self._calc_width(text)
        super().__init__(
            master,
            width=w,
            height=height,
            bg=self._parent_bg,
            highlightthickness=0,
            bd=0,
            cursor="hand2" if state == tk.NORMAL else "arrow",
        )
        self._width = w
        self._imgs: Dict[str, ImageTk.PhotoImage] = {}
        self._bg_item = self.create_image(0, 0, anchor=tk.NW)
        self._txt_item = self.create_text(w // 2, height // 2, text=text, font=self._font)

        self._rebuild_images()
        self._render()

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)

    def _calc_width(self, text: str) -> int:
        return max(self._min_width, self._font.measure(text) + self._padx * 2)

    def _rebuild_images(self) -> None:
        bg_n, _fg, bg_h, bg_p, bd = self.VARIANTS[self._variant]
        w, h, r, pbg = self._width, self._height, self._radius, self._parent_bg
        self._imgs = {
            "normal": _make_rounded_rect_img(w, h, r, bg_n, bd, pbg),
            "hover": _make_rounded_rect_img(w, h, r, bg_h, bd if self._variant in ("secondary", "soft", "ghost") else bg_h, pbg),
            "pressed": _make_rounded_rect_img(w, h, r, bg_p, bd if self._variant in ("secondary", "soft", "ghost") else bg_p, pbg),
            "disabled": _make_rounded_rect_img(w, h, r, C_DISABLED_BG, C_DISABLED_BD, pbg),
        }

    def _render(self) -> None:
        _bg_n, fg_n, _bg_h, _bg_p, _bd = self.VARIANTS[self._variant]
        if self._state == tk.DISABLED:
            key, fg, cur = "disabled", C_DISABLED_FG, "arrow"
        elif self._pressed:
            key, fg, cur = "pressed", fg_n, "hand2"
        elif self._hovered:
            key, fg, cur = "hover", fg_n, "hand2"
        else:
            key, fg, cur = "normal", fg_n, "hand2"
        self.itemconfigure(self._bg_item, image=self._imgs[key])
        self.itemconfigure(self._txt_item, fill=fg)
        self.configure(cursor=cur)

    def _on_enter(self, _e) -> None:
        self._hovered = True
        self._render()

    def _on_leave(self, _e) -> None:
        self._hovered = False
        self._pressed = False
        self._render()

    def _on_press(self, _e) -> None:
        if self._state == tk.DISABLED:
            return
        self._pressed = True
        self._render()

    def _on_release(self, e) -> None:
        if self._state == tk.DISABLED:
            return
        was_pressed = self._pressed
        self._pressed = False
        inside = 0 <= e.x <= self._width and 0 <= e.y <= self._height
        self._hovered = inside
        self._render()
        if was_pressed and inside and self._command:
            self._command()

    def set_state(self, state: str) -> None:
        self._state = state
        if state == tk.DISABLED:
            self._hovered = False
            self._pressed = False
        self._render()

    def set_text(self, text: str) -> None:
        if text == self._text:
            return
        self._text = text
        new_w = self._calc_width(text)
        if new_w != self._width:
            self._width = new_w
            self.configure(width=new_w)
            self._rebuild_images()
        self.coords(self._txt_item, self._width // 2, self._height // 2)
        self.itemconfigure(self._txt_item, text=text)
        self._render()

    def cget_text(self) -> str:
        return self._text


class SidebarNavItem(tk.Frame):
    """Fluent sidebar navigation button with active indicator pill and optional badge."""

    def __init__(self, master, icon: str, title: str, command, parent_bg: str = C_SIDEBAR):
        super().__init__(master, bg=parent_bg, cursor="hand2")
        self._command = command
        self._active = False
        self._hovered = False
        self._parent_bg = parent_bg

        self.inner = tk.Frame(self, bg=parent_bg, padx=10, pady=9)
        self.inner.pack(fill=tk.X, padx=10, pady=2)

        self.pill = tk.Frame(self.inner, bg=parent_bg, width=3, height=18)
        self.pill.pack(side=tk.LEFT, padx=(0, 10))
        self.pill.pack_propagate(False)

        self.lbl_icon = tk.Label(self.inner, text=icon, font=(FONT_FAMILY, 11), bg=parent_bg, fg=C_MUTED)
        self.lbl_icon.pack(side=tk.LEFT, padx=(0, 8))

        self.lbl_text = tk.Label(self.inner, text=title, font=(FONT_FAMILY, 10), bg=parent_bg, fg=C_TEXT_2, anchor=tk.W)
        self.lbl_text.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.lbl_badge = tk.Label(
            self.inner,
            text="",
            font=(FONT_FAMILY, 8, "bold"),
            bg=C_PRIMARY_SOFT,
            fg=C_PRIMARY_H,
            padx=6,
            pady=1,
        )

        for w in (self, self.inner, self.pill, self.lbl_icon, self.lbl_text, self.lbl_badge):
            w.bind("<Enter>", self._on_enter)
            w.bind("<Leave>", self._on_leave)
            w.bind("<Button-1>", self._on_click)

    def set_active(self, active: bool) -> None:
        self._active = active
        self._refresh()

    def set_badge(self, text: str) -> None:
        if text:
            self.lbl_badge.config(text=text)
            if not self.lbl_badge.winfo_ismapped():
                self.lbl_badge.pack(side=tk.RIGHT)
        else:
            if self.lbl_badge.winfo_ismapped():
                self.lbl_badge.pack_forget()

    def _refresh(self) -> None:
        if self._active:
            bg = C_NAV_ACTIVE
            fg = C_NAV_ACTIVE_FG
            icon_fg = C_PRIMARY
            pill_bg = C_PRIMARY
            font = (FONT_FAMILY, 10, "bold")
        elif self._hovered:
            bg = C_NAV_HOVER
            fg = C_TEXT
            icon_fg = C_TEXT
            pill_bg = C_NAV_HOVER
            font = (FONT_FAMILY, 10)
        else:
            bg = self._parent_bg
            fg = C_TEXT_2
            icon_fg = C_MUTED
            pill_bg = self._parent_bg
            font = (FONT_FAMILY, 10)

        self.inner.config(bg=bg)
        self.pill.config(bg=pill_bg)
        self.lbl_icon.config(bg=bg, fg=icon_fg)
        self.lbl_text.config(bg=bg, fg=fg, font=font)

    def _on_enter(self, _e) -> None:
        self._hovered = True
        self._refresh()

    def _on_leave(self, _e) -> None:
        self._hovered = False
        self._refresh()

    def _on_click(self, _e) -> None:
        if self._command:
            self._command()


# =====================================================================
# Main Application
# =====================================================================
class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title("Tải Văn Bản · Word / Excel / PDF / Markdown")
        root.configure(bg=C_APP_BG)

        sw = root.winfo_screenwidth()
        sh = root.winfo_screenheight()
        w = min(1240, max(1020, sw - 80))
        h = min(860, max(720, sh - 80))
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2 - 15)
        root.geometry(f"{w}x{h}+{x}+{y}")
        root.minsize(980, 680)

        ico = self._resource_path("document_logo.ico")
        if ico.exists():
            try:
                root.iconbitmap(str(ico))
            except Exception:
                pass

        self.s = DownloaderSettings.load()
        self.items: List[Attachment] = []
        self.conv_results: List[Tuple[str, str, str, str]] = []  # (name, cat, status, out_path)
        self.q: queue.Queue = queue.Queue()
        self.stop_event = threading.Event()
        self.worker: threading.Thread | None = None
        self._logo_img = None
        self._log_visible = True
        self._current_page = "download"
        self._dl_total = 0
        self._dl_done = 0
        self._action_buttons: List[RoundedButton] = []

        self._setup_styles()
        self._build()
        _apply_win11_titlebar(root)
        self._switch_page("download")
        self._refresh_tree()
        root.after(100, self._poll)
        root.protocol("WM_DELETE_WINDOW", self._on_close)

    # ================================================================ Styles
    def _setup_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(".", font=(FONT_FAMILY, 9), background=C_CARD, foreground=C_TEXT)
        style.configure("TFrame", background=C_CARD)
        style.configure("App.TFrame", background=C_APP_BG)
        style.configure("Sub.TFrame", background=C_SURFACE_SUB)
        style.configure("TLabel", background=C_CARD, foreground=C_TEXT, font=(FONT_FAMILY, 9))
        style.configure("Muted.TLabel", background=C_CARD, foreground=C_MUTED, font=(FONT_FAMILY, 9))
        style.configure("SubMuted.TLabel", background=C_SURFACE_SUB, foreground=C_MUTED, font=(FONT_FAMILY, 9))
        style.configure("CardTitle.TLabel", background=C_CARD, foreground=C_TEXT, font=(FONT_FAMILY, 10, "bold"))

        style.configure(
            "TCheckbutton",
            background=C_CARD,
            foreground=C_TEXT,
            font=(FONT_FAMILY, 9),
            indicatorsize=15,
            padding=(2, 2),
        )
        style.map(
            "TCheckbutton",
            background=[("active", C_CARD)],
            foreground=[("active", C_PRIMARY)],
        )

        style.configure(
            "TEntry",
            fieldbackground=C_INPUT_BG,
            foreground=C_TEXT,
            bordercolor=C_INPUT_BD,
            lightcolor=C_INPUT_BD,
            darkcolor=C_INPUT_BD,
            insertcolor=C_PRIMARY,
            padding=(8, 6),
        )
        style.map(
            "TEntry",
            bordercolor=[("focus", C_INPUT_FOCUS)],
            lightcolor=[("focus", C_INPUT_FOCUS)],
            darkcolor=[("focus", C_INPUT_FOCUS)],
        )

        style.configure(
            "TCombobox",
            fieldbackground=C_INPUT_BG,
            background=C_SURFACE_SUB,
            foreground=C_TEXT,
            bordercolor=C_INPUT_BD,
            arrowcolor=C_MUTED,
            padding=(8, 5),
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", C_INPUT_BG)],
            selectbackground=[("readonly", C_INPUT_BG)],
            selectforeground=[("readonly", C_TEXT)],
            bordercolor=[("focus", C_INPUT_FOCUS)],
        )

        style.configure(
            "TSpinbox",
            fieldbackground=C_INPUT_BG,
            background=C_SURFACE_SUB,
            foreground=C_TEXT,
            bordercolor=C_INPUT_BD,
            arrowcolor=C_MUTED,
            padding=(6, 4),
        )

        style.configure(
            "Treeview",
            background=C_CARD,
            fieldbackground=C_CARD,
            foreground=C_TEXT,
            bordercolor=C_CARD_BD,
            lightcolor=C_CARD_BD,
            darkcolor=C_CARD_BD,
            rowheight=32,
            font=(FONT_FAMILY, 9),
        )
        style.configure(
            "Treeview.Heading",
            background=C_SURFACE_SUB,
            foreground=C_TEXT_2,
            bordercolor=C_CARD_BD,
            relief=tk.FLAT,
            font=(FONT_FAMILY, 9, "bold"),
            padding=(8, 8),
        )
        style.map(
            "Treeview.Heading",
            background=[("active", C_NAV_HOVER)],
        )
        style.map(
            "Treeview",
            background=[("selected", C_NAV_ACTIVE)],
            foreground=[("selected", C_NAV_ACTIVE_FG)],
        )

        style.configure(
            "Fluent.Horizontal.TProgressbar",
            troughcolor="#E2E8F0",
            background=C_PRIMARY,
            bordercolor="#E2E8F0",
            lightcolor=C_PRIMARY,
            darkcolor=C_PRIMARY,
            thickness=6,
        )

        style.configure(
            "Vertical.TScrollbar",
            background="#CBD5E1",
            troughcolor=C_SURFACE_SUB,
            bordercolor=C_SURFACE_SUB,
            arrowcolor=C_MUTED,
            relief=tk.FLAT,
            width=10,
        )
        style.map("Vertical.TScrollbar", background=[("active", "#94A3B8")])

    @staticmethod
    def _resource_path(name: str) -> Path:
        p = APP_DIR / name
        if p.exists():
            return p
        return Path(getattr(sys, "_MEIPASS", APP_DIR)) / name

    def _make_card(self, parent, pad_inner=(16, 14), pack_opts=None):
        card = tk.Frame(
            parent,
            bg=C_CARD,
            highlightthickness=1,
            highlightbackground=C_CARD_BD,
            highlightcolor=C_CARD_BD,
        )
        if pack_opts is not None:
            card.pack(**pack_opts)
        inner = tk.Frame(card, bg=C_CARD, padx=pad_inner[0], pady=pad_inner[1])
        inner.pack(fill=tk.BOTH, expand=True)
        return card, inner

    # ================================================================ Build Shell
    def _build(self) -> None:
        # ---- Shared Tk Variables (used across pages)
        self.v_url = tk.StringVar(value=self.s.url)
        self.v_section = tk.StringVar(value=self.s.section)
        self.v_detail = tk.BooleanVar(value=self.s.open_detail)
        self.v_allpages = tk.BooleanVar(value=self.s.all_pages)
        self.v_maxpages = tk.StringVar(value=str(self.s.max_pages))
        self.v_mode = tk.StringVar(value=self.s.save_mode)
        self.v_perdoc = tk.BooleanVar(value=self.s.per_doc_folder)
        self.v_skip = tk.BooleanVar(value=self.s.skip_existing)

        self.v_dirs: Dict[str, tk.StringVar] = {
            "word": tk.StringVar(value=self.s.word_dir),
            "excel": tk.StringVar(value=self.s.excel_dir),
            "pdf": tk.StringVar(value=self.s.pdf_dir),
            "other": tk.StringVar(value=self.s.other_dir),
            "md": tk.StringVar(value=self.s.md_dir),
        }
        self.v_gets: Dict[str, tk.BooleanVar] = {
            "word": tk.BooleanVar(value=self.s.get_word),
            "excel": tk.BooleanVar(value=self.s.get_excel),
            "pdf": tk.BooleanVar(value=self.s.get_pdf),
            "other": tk.BooleanVar(value=self.s.get_other),
        }

        # ---- Root Split: Sidebar (Left) + Workspace (Right)
        shell = tk.Frame(self.root, bg=C_APP_BG)
        shell.pack(fill=tk.BOTH, expand=True)

        self._build_sidebar(shell)

        # Thin vertical divider between sidebar and main content
        tk.Frame(shell, bg=C_SIDEBAR_BD, width=1).pack(side=tk.LEFT, fill=tk.Y)

        # ---- Right Column: Status Bar & Log Drawer pinned at bottom, Page Container fills rest
        right = tk.Frame(shell, bg=C_APP_BG)
        right.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self._build_status_bar(right)
        self._build_log_drawer(right)

        self.page_host = tk.Frame(right, bg=C_APP_BG)
        self.page_host.pack(fill=tk.BOTH, expand=True, padx=20, pady=(16, 10))

        self.pages: Dict[str, tk.Frame] = {
            "download": tk.Frame(self.page_host, bg=C_APP_BG),
            "convert": tk.Frame(self.page_host, bg=C_APP_BG),
            "settings": tk.Frame(self.page_host, bg=C_APP_BG),
        }

        self._build_download_page(self.pages["download"])
        self._build_convert_page(self.pages["convert"])
        self._build_settings_page(self.pages["settings"])

    # ================================================================ Sidebar
    def _build_sidebar(self, parent) -> None:
        sb = tk.Frame(parent, bg=C_SIDEBAR, width=232)
        sb.pack(side=tk.LEFT, fill=tk.Y)
        sb.pack_propagate(False)

        # Brand Header
        brand = tk.Frame(sb, bg=C_SIDEBAR, padx=16, pady=18)
        brand.pack(fill=tk.X)

        ico_path = self._resource_path("document_logo.ico")
        if ico_path.exists():
            try:
                im = Image.open(ico_path).resize((34, 34), Image.Resampling.LANCZOS)
                self._logo_img = ImageTk.PhotoImage(im)
                tk.Label(brand, image=self._logo_img, bg=C_SIDEBAR).pack(side=tk.LEFT, padx=(0, 10))
            except Exception:
                pass

        btxt = tk.Frame(brand, bg=C_SIDEBAR)
        btxt.pack(side=tk.LEFT, fill=tk.X)
        tk.Label(
            btxt,
            text="Tải Văn Bản",
            font=(FONT_FAMILY, 12, "bold"),
            fg=C_TEXT,
            bg=C_SIDEBAR,
        ).pack(anchor=tk.W)
        tk.Label(
            btxt,
            text="Quảng Ninh · Office → .md",
            font=(FONT_FAMILY, 8),
            fg=C_MUTED,
            bg=C_SIDEBAR,
        ).pack(anchor=tk.W)

        tk.Frame(sb, bg=C_DIVIDER, height=1).pack(fill=tk.X, padx=14, pady=(0, 12))

        tk.Label(
            sb,
            text="CHỨC NĂNG",
            font=(FONT_FAMILY, 8, "bold"),
            fg=C_MUTED,
            bg=C_SIDEBAR,
            padx=20,
        ).pack(anchor=tk.W, pady=(0, 4))

        self.nav_items: Dict[str, SidebarNavItem] = {
            "download": SidebarNavItem(sb, "⬇", "Tải văn bản", lambda: self._switch_page("download")),
            "convert": SidebarNavItem(sb, "✦", "Chuyển đổi .md", lambda: self._switch_page("convert")),
            "settings": SidebarNavItem(sb, "⚙", "Cài đặt thư mục", lambda: self._switch_page("settings")),
        }
        for item in self.nav_items.values():
            item.pack(fill=tk.X)

        # Spacer
        tk.Frame(sb, bg=C_SIDEBAR).pack(fill=tk.BOTH, expand=True)

        # Bottom Quick Tools & Live Status
        tk.Frame(sb, bg=C_DIVIDER, height=1).pack(fill=tk.X, padx=14, pady=(8, 12))

        tools = tk.Frame(sb, bg=C_SIDEBAR, padx=16)
        tools.pack(fill=tk.X, pady=(0, 10))

        self.btn_chrome = RoundedButton(
            tools,
            text="Mở Chrome & Đăng nhập",
            command=self._on_chrome,
            variant="soft",
            font_spec=(FONT_FAMILY, 9, "bold"),
            height=34,
            min_width=200,
            parent_bg=C_SIDEBAR,
        )
        self.btn_chrome.pack(fill=tk.X, pady=(0, 6))

        self.btn_dbg = RoundedButton(
            tools,
            text="Kiểm tra trang web",
            command=self._on_debug,
            variant="ghost",
            font_spec=(FONT_FAMILY, 9),
            height=32,
            min_width=200,
            parent_bg=C_SIDEBAR,
        )
        self.btn_dbg.pack(fill=tk.X)
        self._action_buttons.append(self.btn_dbg)

        # Status Pill
        status_wrap = tk.Frame(sb, bg=C_SURFACE_SUB, padx=14, pady=10, highlightbackground=C_DIVIDER, highlightthickness=1)
        status_wrap.pack(fill=tk.X, padx=14, pady=(6, 14))
        self.lbl_badge = tk.Label(
            status_wrap,
            text="●  Sẵn sàng",
            font=(FONT_FAMILY, 9, "bold"),
            fg=C_SUCCESS_FG,
            bg=C_SURFACE_SUB,
            anchor=tk.W,
        )
        self.lbl_badge.pack(fill=tk.X)

    def _switch_page(self, key: str) -> None:
        self._current_page = key
        for k, frame in self.pages.items():
            if k == key:
                frame.pack(fill=tk.BOTH, expand=True)
            else:
                frame.pack_forget()
        for k, nav in self.nav_items.items():
            nav.set_active(k == key)

    # ================================================================ Page 1: Tải văn bản
    def _build_download_page(self, parent) -> None:
        # Page Header
        hdr = tk.Frame(parent, bg=C_APP_BG)
        hdr.pack(fill=tk.X, pady=(0, 12))

        hl = tk.Frame(hdr, bg=C_APP_BG)
        hl.pack(side=tk.LEFT)
        tk.Label(hl, text="Tải văn bản đính kèm", font=(FONT_FAMILY, 15, "bold"), fg=C_TEXT, bg=C_APP_BG).pack(anchor=tk.W)
        tk.Label(
            hl,
            text="Quét danh sách văn bản đến và tải tự động theo định dạng Word, Excel, PDF, Markdown",
            font=(FONT_FAMILY, 9),
            fg=C_MUTED,
            bg=C_APP_BG,
        ).pack(anchor=tk.W, pady=(2, 0))

        hr = tk.Frame(hdr, bg=C_APP_BG)
        hr.pack(side=tk.RIGHT, anchor=tk.S)

        self.btn_scan = RoundedButton(
            hr,
            text="Quét danh sách",
            command=self._on_scan,
            variant="primary",
            height=36,
            padx=16,
            parent_bg=C_APP_BG,
        )
        self.btn_dl = RoundedButton(
            hr,
            text="Tải file đã chọn",
            command=self._on_download,
            variant="success",
            height=36,
            padx=16,
            parent_bg=C_APP_BG,
        )
        self.btn_stop = RoundedButton(
            hr,
            text="Dừng lại",
            command=self._on_stop,
            variant="danger",
            height=36,
            padx=14,
            state=tk.DISABLED,
            parent_bg=C_APP_BG,
        )
        self.btn_scan.pack(side=tk.LEFT, padx=(0, 8))
        self.btn_dl.pack(side=tk.LEFT, padx=(0, 8))
        self.btn_stop.pack(side=tk.LEFT)
        self._action_buttons.extend([self.btn_scan, self.btn_dl])

        # Compact Scan Controls Card
        _, ctrl = self._make_card(parent, pad_inner=(14, 11), pack_opts=dict(fill=tk.X, pady=(0, 12)))

        row1 = tk.Frame(ctrl, bg=C_CARD)
        row1.pack(fill=tk.X)

        tk.Label(row1, text="Mục văn bản:", bg=C_CARD, fg=C_TEXT_2, font=(FONT_FAMILY, 9, "bold")).pack(side=tk.LEFT)
        ttk.Combobox(row1, textvariable=self.v_section, values=SECTIONS, width=22).pack(side=tk.LEFT, padx=(6, 14))

        tk.Label(row1, text="Định dạng lưu:", bg=C_CARD, fg=C_TEXT_2, font=(FONT_FAMILY, 9, "bold")).pack(side=tk.LEFT)
        ttk.Combobox(row1, textvariable=self.v_mode, values=SAVE_MODES, state="readonly", width=18).pack(
            side=tk.LEFT, padx=(6, 14)
        )

        ttk.Checkbutton(row1, text="Mở chi tiết", variable=self.v_detail).pack(side=tk.LEFT, padx=(0, 10))
        ttk.Checkbutton(row1, text="Nhiều trang, tối đa:", variable=self.v_allpages).pack(side=tk.LEFT)
        ttk.Spinbox(row1, from_=1, to=200, textvariable=self.v_maxpages, width=4).pack(side=tk.LEFT, padx=(5, 0))

        # Attachments Table Card
        _, tf = self._make_card(parent, pad_inner=(14, 12), pack_opts=dict(fill=tk.BOTH, expand=True))

        # Filter & Search Toolbar
        tb = tk.Frame(tf, bg=C_CARD)
        tb.pack(fill=tk.X, pady=(0, 10))

        RoundedButton(
            tb,
            text="Chọn tất cả",
            command=lambda: self._select_all(True),
            variant="secondary",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=28,
            padx=10,
            radius=6,
            parent_bg=C_CARD,
        ).pack(side=tk.LEFT, padx=(0, 6))
        RoundedButton(
            tb,
            text="Bỏ chọn",
            command=lambda: self._select_all(False),
            variant="secondary",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=28,
            padx=10,
            radius=6,
            parent_bg=C_CARD,
        ).pack(side=tk.LEFT, padx=(0, 12))

        tk.Label(tb, text="Lọc nhanh:", bg=C_CARD, fg=C_MUTED, font=(FONT_FAMILY, 8)).pack(side=tk.LEFT, padx=(0, 6))
        for cat in ("Word", "Excel", "PDF", "Khác"):
            RoundedButton(
                tb,
                text=cat,
                command=lambda c=cat: self._select_cat(c),
                variant="soft",
                font_spec=(FONT_FAMILY, 8, "bold"),
                height=26,
                padx=10,
                radius=13,
                parent_bg=C_CARD,
            ).pack(side=tk.LEFT, padx=(0, 5))

        search_box = tk.Frame(tb, bg=C_CARD)
        search_box.pack(side=tk.RIGHT)
        self.v_search = tk.StringVar()
        self.v_search.trace_add("write", lambda *_: self._refresh_tree())
        tk.Label(search_box, text="Tìm kiếm:", bg=C_CARD, fg=C_MUTED, font=(FONT_FAMILY, 8)).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Entry(search_box, textvariable=self.v_search, width=24).pack(side=tk.LEFT)
        RoundedButton(
            search_box,
            text="✕",
            command=lambda: self.v_search.set(""),
            variant="ghost",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=28,
            padx=8,
            radius=6,
            parent_bg=C_CARD,
        ).pack(side=tk.LEFT, padx=(4, 0))

        # Treeview
        cols = ("chk", "idx", "so", "cq", "loai", "ten", "tt")
        wrap = tk.Frame(tf, bg=C_CARD_BD, padx=1, pady=1)
        wrap.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="extended", height=6)
        for c, t, w, st in [
            ("chk", "☑", 40, False),
            ("idx", "#", 42, False),
            ("so", "Số văn bản", 135, False),
            ("cq", "Cơ quan ban hành", 210, True),
            ("loai", "Loại", 68, False),
            ("ten", "Tên tệp đính kèm", 310, True),
            ("tt", "Trạng thái", 115, False),
        ]:
            anc = tk.CENTER if c in ("chk", "idx", "loai", "tt") else tk.W
            self.tree.heading(c, text=t, anchor=anc)
            self.tree.column(c, width=w, stretch=st, anchor=anc)

        vsb = ttk.Scrollbar(wrap, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Button-1>", self._on_tree_click)
        self.tree.bind("<Double-1>", self._on_tree_double)
        self.tree.bind("<space>", self._on_tree_space)

        self.tree.tag_configure("even", background="#FFFFFF")
        self.tree.tag_configure("odd", background="#FAFBFC")
        self.tree.tag_configure("ok", foreground=C_SUCCESS_FG, background=C_SUCCESS_SOFT)
        self.tree.tag_configure("err", foreground=C_DANGER_FG, background=C_DANGER_SOFT)

        # Table Footer
        tfoot = tk.Frame(tf, bg=C_CARD)
        tfoot.pack(fill=tk.X, pady=(8, 0))
        tk.Label(
            tfoot,
            text="Click ☑ hoặc nhấn Space để chọn/bỏ chọn · Double-click dòng để mở tệp đã tải",
            bg=C_CARD,
            fg=C_MUTED,
            font=(FONT_FAMILY, 8),
        ).pack(side=tk.LEFT)
        self.lbl_count = tk.Label(tfoot, text="Chưa quét dữ liệu.", bg=C_CARD, fg=C_TEXT_2, font=(FONT_FAMILY, 8, "bold"))
        self.lbl_count.pack(side=tk.RIGHT)

    # ================================================================ Page 2: Chuyển đổi .md
    def _build_convert_page(self, parent) -> None:
        hdr = tk.Frame(parent, bg=C_APP_BG)
        hdr.pack(fill=tk.X, pady=(0, 12))

        hl = tk.Frame(hdr, bg=C_APP_BG)
        hl.pack(side=tk.LEFT)
        tk.Label(hl, text="Chuyển đổi sang Markdown (.md)", font=(FONT_FAMILY, 15, "bold"), fg=C_TEXT, bg=C_APP_BG).pack(
            anchor=tk.W
        )
        tk.Label(
            hl,
            text="Chuyển nhanh Word (.doc, .docx), Excel (.xls, .xlsx, .csv) và PDF sang định dạng Markdown sạch",
            font=(FONT_FAMILY, 9),
            fg=C_MUTED,
            bg=C_APP_BG,
        ).pack(anchor=tk.W, pady=(2, 0))

        hr = tk.Frame(hdr, bg=C_APP_BG)
        hr.pack(side=tk.RIGHT, anchor=tk.S)
        self.btn_stop_conv = RoundedButton(
            hr,
            text="Dừng lại",
            command=self._on_stop,
            variant="danger",
            height=36,
            padx=14,
            state=tk.DISABLED,
            parent_bg=C_APP_BG,
        )
        self.btn_stop_conv.pack(side=tk.RIGHT)

        # Output Folder Card
        _, out_card = self._make_card(parent, pad_inner=(16, 12), pack_opts=dict(fill=tk.X, pady=(0, 12)))
        tk.Label(out_card, text="Thư mục lưu file .md đầu ra:", bg=C_CARD, fg=C_TEXT, font=(FONT_FAMILY, 9, "bold")).pack(
            side=tk.LEFT, padx=(0, 10)
        )
        ttk.Entry(out_card, textvariable=self.v_dirs["md"]).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        RoundedButton(
            out_card,
            text="Chọn thư mục...",
            command=lambda: self._pick_dir(self.v_dirs["md"]),
            variant="secondary",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=30,
            padx=12,
            parent_bg=C_CARD,
        ).pack(side=tk.LEFT, padx=(0, 6))
        RoundedButton(
            out_card,
            text="Mở thư mục",
            command=lambda: self._open_dir(self.v_dirs["md"]),
            variant="soft",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=30,
            padx=12,
            parent_bg=C_CARD,
        ).pack(side=tk.LEFT)

        # Two Mode Cards Side by Side
        modes = tk.Frame(parent, bg=C_APP_BG)
        modes.pack(fill=tk.X, pady=(0, 12))
        modes.columnconfigure(0, weight=1, uniform="mode")
        modes.columnconfigure(1, weight=1, uniform="mode")

        # Left Mode Card: Individual Files
        card_files = tk.Frame(modes, bg=C_CARD, highlightthickness=1, highlightbackground=C_CARD_BD)
        card_files.grid(row=0, column=0, sticky=tk.NSEW, padx=(0, 7))
        cf = tk.Frame(card_files, bg=C_CARD, padx=18, pady=16)
        cf.pack(fill=tk.BOTH, expand=True)

        badge_f = tk.Label(cf, text="  FILE RIÊNG LẺ  ", font=(FONT_FAMILY, 8, "bold"), bg=C_PRIMARY_SOFT, fg=C_PRIMARY_H, pady=2)
        badge_f.pack(anchor=tk.W)
        tk.Label(cf, text="Chọn từng file để chuyển sang .md", font=(FONT_FAMILY, 11, "bold"), fg=C_TEXT, bg=C_CARD).pack(
            anchor=tk.W, pady=(8, 4)
        )
        lbl_desc_f = tk.Label(
            cf,
            text="Chọn 1 file hoặc giữ Ctrl/Shift để chọn nhiều file Word, Excel, PDF riêng lẻ. Tự động tránh ghi đè khi trùng tên.",
            font=(FONT_FAMILY, 9),
            fg=C_MUTED,
            bg=C_CARD,
            justify=tk.LEFT,
            anchor=tk.W,
            wraplength=320,
        )
        lbl_desc_f.pack(fill=tk.X, anchor=tk.W, pady=(0, 14))
        cf.bind("<Configure>", lambda e, l=lbl_desc_f: l.config(wraplength=max(200, e.width - 36)))

        self.btn_conv_files = RoundedButton(
            cf,
            text="Chọn file → .md",
            command=self._on_convert_files,
            variant="primary",
            height=36,
            padx=18,
            parent_bg=C_CARD,
        )
        self.btn_conv_files.pack(anchor=tk.W)
        self._action_buttons.append(self.btn_conv_files)

        # Right Mode Card: Entire Folder
        card_dir = tk.Frame(modes, bg=C_CARD, highlightthickness=1, highlightbackground=C_CARD_BD)
        card_dir.grid(row=0, column=1, sticky=tk.NSEW, padx=(7, 0))
        cd = tk.Frame(card_dir, bg=C_CARD, padx=18, pady=16)
        cd.pack(fill=tk.BOTH, expand=True)

        badge_d = tk.Label(cd, text="  HÀNG LOẠT  ", font=(FONT_FAMILY, 8, "bold"), bg=C_SUCCESS_SOFT, fg=C_SUCCESS_FG, pady=2)
        badge_d.pack(anchor=tk.W)
        tk.Label(cd, text="Chuyển toàn bộ thư mục sang .md", font=(FONT_FAMILY, 11, "bold"), fg=C_TEXT, bg=C_CARD).pack(
            anchor=tk.W, pady=(8, 4)
        )
        lbl_desc_d = tk.Label(
            cd,
            text="Quét đệ quy toàn bộ file Word, Excel, PDF trong thư mục và các thư mục con, giữ nguyên cấu trúc thư mục đầu ra.",
            font=(FONT_FAMILY, 9),
            fg=C_MUTED,
            bg=C_CARD,
            justify=tk.LEFT,
            anchor=tk.W,
            wraplength=320,
        )
        lbl_desc_d.pack(fill=tk.X, anchor=tk.W, pady=(0, 14))
        cd.bind("<Configure>", lambda e, l=lbl_desc_d: l.config(wraplength=max(200, e.width - 36)))

        self.btn_conv = RoundedButton(
            cd,
            text="Chọn thư mục → .md",
            command=self._on_convert_folder,
            variant="success",
            height=36,
            padx=18,
            parent_bg=C_CARD,
        )
        self.btn_conv.pack(anchor=tk.W)
        self._action_buttons.append(self.btn_conv)

        # Conversion Results Card
        _, res = self._make_card(parent, pad_inner=(14, 12), pack_opts=dict(fill=tk.BOTH, expand=True))
        rhdr = tk.Frame(res, bg=C_CARD)
        rhdr.pack(fill=tk.X, pady=(0, 8))
        tk.Label(rhdr, text="Kết quả chuyển đổi phiên này", font=(FONT_FAMILY, 10, "bold"), fg=C_TEXT, bg=C_CARD).pack(
            side=tk.LEFT
        )
        self.lbl_conv_count = tk.Label(rhdr, text="Chưa có tệp nào được chuyển.", font=(FONT_FAMILY, 8), fg=C_MUTED, bg=C_CARD)
        self.lbl_conv_count.pack(side=tk.LEFT, padx=(10, 0))

        RoundedButton(
            rhdr,
            text="Xóa danh sách",
            command=self._clear_conv_results,
            variant="ghost",
            font_spec=(FONT_FAMILY, 8),
            height=26,
            padx=10,
            radius=6,
            parent_bg=C_CARD,
        ).pack(side=tk.RIGHT)

        rwrap = tk.Frame(res, bg=C_CARD_BD, padx=1, pady=1)
        rwrap.pack(fill=tk.BOTH, expand=True)

        self.conv_tree = ttk.Treeview(rwrap, columns=("idx", "src", "cat", "status", "out"), show="headings", height=5)
        for c, t, w, st in [
            ("idx", "#", 42, False),
            ("src", "Tệp gốc", 240, True),
            ("cat", "Loại", 72, False),
            ("status", "Trạng thái", 120, False),
            ("out", "Đường dẫn tệp .md", 360, True),
        ]:
            anc = tk.CENTER if c in ("idx", "cat", "status") else tk.W
            self.conv_tree.heading(c, text=t, anchor=anc)
            self.conv_tree.column(c, width=w, stretch=st, anchor=anc)

        cvsb = ttk.Scrollbar(rwrap, orient=tk.VERTICAL, command=self.conv_tree.yview)
        self.conv_tree.configure(yscrollcommand=cvsb.set)
        self.conv_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        cvsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.conv_tree.tag_configure("ok", foreground=C_SUCCESS_FG, background=C_SUCCESS_SOFT)
        self.conv_tree.tag_configure("err", foreground=C_DANGER_FG, background=C_DANGER_SOFT)
        self.conv_tree.bind("<Double-1>", self._on_conv_double)

        tk.Label(
            res,
            text="Mẹo: Double-click vào một dòng đã chuyển thành công để mở nhanh tệp .md",
            bg=C_CARD,
            fg=C_MUTED,
            font=(FONT_FAMILY, 8),
        ).pack(anchor=tk.W, pady=(6, 0))

    # ================================================================ Page 3: Cài đặt
    def _build_settings_page(self, parent) -> None:
        hdr = tk.Frame(parent, bg=C_APP_BG)
        hdr.pack(fill=tk.X, pady=(0, 12))

        hl = tk.Frame(hdr, bg=C_APP_BG)
        hl.pack(side=tk.LEFT)
        tk.Label(hl, text="Cài đặt & Thư mục lưu", font=(FONT_FAMILY, 15, "bold"), fg=C_TEXT, bg=C_APP_BG).pack(anchor=tk.W)
        tk.Label(
            hl,
            text="Cấu hình thư mục lưu trữ từng loại tệp, chế độ tải và địa chỉ cổng văn bản",
            font=(FONT_FAMILY, 9),
            fg=C_MUTED,
            bg=C_APP_BG,
        ).pack(anchor=tk.W, pady=(2, 0))

        hr = tk.Frame(hdr, bg=C_APP_BG)
        hr.pack(side=tk.RIGHT, anchor=tk.S)
        RoundedButton(
            hr,
            text="Lưu cài đặt",
            command=self._on_save_settings,
            variant="primary",
            height=36,
            padx=18,
            parent_bg=C_APP_BG,
        ).pack(side=tk.RIGHT)

        # Folders Card
        _, fd = self._make_card(parent, pad_inner=(18, 16), pack_opts=dict(fill=tk.X, pady=(0, 12)))
        tk.Label(fd, text="Thư mục lưu tệp theo định dạng", font=(FONT_FAMILY, 10, "bold"), fg=C_TEXT, bg=C_CARD).grid(
            row=0, column=0, columnspan=4, sticky=tk.W, pady=(0, 10)
        )

        rows = [
            ("word", "Word (.doc, .docx):", self.v_dirs["word"], self.v_gets["word"]),
            ("excel", "Excel (.xls, .xlsx, .csv):", self.v_dirs["excel"], self.v_gets["excel"]),
            ("pdf", "PDF (.pdf):", self.v_dirs["pdf"], self.v_gets["pdf"]),
            ("other", "Tệp khác (.zip, ảnh...):", self.v_dirs["other"], self.v_gets["other"]),
        ]
        for idx, (_key, label, dv, gv) in enumerate(rows, start=1):
            ttk.Checkbutton(fd, text=label, variable=gv, width=25).grid(row=idx, column=0, sticky=tk.W, pady=4)
            ttk.Entry(fd, textvariable=dv).grid(row=idx, column=1, sticky=tk.EW, padx=8, pady=4)
            RoundedButton(
                fd,
                text="Chọn...",
                command=lambda v=dv: self._pick_dir(v),
                variant="secondary",
                font_spec=(FONT_FAMILY, 8, "bold"),
                height=30,
                padx=12,
                parent_bg=C_CARD,
            ).grid(row=idx, column=2, padx=(0, 6), pady=3)
            RoundedButton(
                fd,
                text="Mở",
                command=lambda v=dv: self._open_dir(v),
                variant="ghost",
                font_spec=(FONT_FAMILY, 8, "bold"),
                height=30,
                padx=12,
                parent_bg=C_CARD,
            ).grid(row=idx, column=3, pady=3)

        tk.Frame(fd, bg=C_DIVIDER, height=1).grid(row=5, column=0, columnspan=4, sticky=tk.EW, pady=10)

        tk.Label(fd, text="Markdown (.md):", bg=C_CARD, fg=C_PRIMARY_H, font=(FONT_FAMILY, 9, "bold"), width=24, anchor=tk.W).grid(
            row=6, column=0, sticky=tk.W, pady=4
        )
        ttk.Entry(fd, textvariable=self.v_dirs["md"]).grid(row=6, column=1, sticky=tk.EW, padx=8, pady=4)
        RoundedButton(
            fd,
            text="Chọn...",
            command=lambda: self._pick_dir(self.v_dirs["md"]),
            variant="secondary",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=30,
            padx=12,
            parent_bg=C_CARD,
        ).grid(row=6, column=2, padx=(0, 6), pady=3)
        RoundedButton(
            fd,
            text="Mở",
            command=lambda: self._open_dir(self.v_dirs["md"]),
            variant="soft",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=30,
            padx=12,
            parent_bg=C_CARD,
        ).grid(row=6, column=3, pady=3)
        fd.columnconfigure(1, weight=1)

        # Portal & Behavior Card
        _, cfg = self._make_card(parent, pad_inner=(18, 16), pack_opts=dict(fill=tk.X))
        tk.Label(cfg, text="Nguồn cổng thông tin & Tùy chọn lưu", font=(FONT_FAMILY, 10, "bold"), fg=C_TEXT, bg=C_CARD).grid(
            row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 10)
        )

        tk.Label(cfg, text="Địa chỉ trang:", bg=C_CARD, fg=C_TEXT_2, font=(FONT_FAMILY, 9)).grid(
            row=1, column=0, sticky=tk.W, pady=4
        )
        ttk.Entry(cfg, textvariable=self.v_url).grid(row=1, column=1, sticky=tk.EW, padx=(10, 0), pady=4)

        opt_row = tk.Frame(cfg, bg=C_CARD)
        opt_row.grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=(10, 0))
        ttk.Checkbutton(opt_row, text="Mỗi số văn bản tạo 1 thư mục riêng", variable=self.v_perdoc).pack(
            side=tk.LEFT, padx=(0, 20)
        )
        ttk.Checkbutton(opt_row, text="Bỏ qua file đã tải trước đó", variable=self.v_skip).pack(side=tk.LEFT)
        cfg.columnconfigure(1, weight=1)

    # ================================================================ Log Drawer & Status Bar
    def _build_log_drawer(self, parent) -> None:
        self.log_outer = tk.Frame(parent, bg=C_APP_BG, padx=20)
        self.log_outer.pack(side=tk.BOTTOM, fill=tk.X, pady=(0, 8))

        self.log_card = tk.Frame(self.log_outer, bg=C_CARD, highlightthickness=1, highlightbackground=C_CARD_BD)
        self.log_card.pack(fill=tk.X)

        lhdr = tk.Frame(self.log_card, bg=C_SURFACE_SUB, padx=12, pady=6)
        lhdr.pack(fill=tk.X)

        self.btn_toggle_log = RoundedButton(
            lhdr,
            text="▾  Nhật ký hoạt động",
            command=self._toggle_log,
            variant="ghost",
            font_spec=(FONT_FAMILY, 8, "bold"),
            height=24,
            padx=10,
            radius=6,
            parent_bg=C_SURFACE_SUB,
        )
        self.btn_toggle_log.pack(side=tk.LEFT)

        RoundedButton(
            lhdr,
            text="Xóa nhật ký",
            command=self._clear_log,
            variant="ghost",
            font_spec=(FONT_FAMILY, 8),
            height=24,
            padx=10,
            radius=6,
            parent_bg=C_SURFACE_SUB,
        ).pack(side=tk.RIGHT)

        self.log_body = tk.Frame(self.log_card, bg=C_LOG_BG)
        self.log_body.pack(fill=tk.X)

        self.txt = tk.Text(
            self.log_body,
            height=5,
            wrap=tk.WORD,
            state=tk.DISABLED,
            font=("Consolas", 9),
            bg=C_LOG_BG,
            fg=C_LOG_FG,
            insertbackground=C_LOG_FG,
            relief=tk.FLAT,
            padx=10,
            pady=8,
        )
        self.txt.tag_configure("ok", foreground="#34D399")
        self.txt.tag_configure("err", foreground="#FB7185")
        self.txt.tag_configure("info", foreground="#38BDF8")
        lsb = ttk.Scrollbar(self.log_body, command=self.txt.yview)
        self.txt.configure(yscrollcommand=lsb.set)
        self.txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        lsb.pack(side=tk.RIGHT, fill=tk.Y)

    def _build_status_bar(self, parent) -> None:
        sbar = tk.Frame(parent, bg=C_CARD, height=32, highlightbackground=C_CARD_BD, highlightthickness=1)
        sbar.pack(fill=tk.X, side=tk.BOTTOM)
        sbar.pack_propagate(False)

        self.v_status = tk.StringVar(value="Sẵn sàng")
        tk.Label(
            sbar,
            textvariable=self.v_status,
            bg=C_CARD,
            fg=C_TEXT_2,
            font=(FONT_FAMILY, 8),
            anchor=tk.W,
        ).pack(side=tk.LEFT, padx=16)

        self.progress = ttk.Progressbar(
            sbar,
            style="Fluent.Horizontal.TProgressbar",
            mode="determinate",
            length=200,
        )
        self.progress.pack(side=tk.RIGHT, padx=16, pady=12)

    def _toggle_log(self) -> None:
        if self._log_visible:
            self.log_body.pack_forget()
            self._log_visible = False
            self.btn_toggle_log.set_text("▸  Nhật ký hoạt động")
        else:
            self.log_body.pack(fill=tk.X)
            self._log_visible = True
            self.btn_toggle_log.set_text("▾  Nhật ký hoạt động")

    def _clear_log(self) -> None:
        self.txt.config(state=tk.NORMAL)
        self.txt.delete("1.0", tk.END)
        self.txt.config(state=tk.DISABLED)

    def _clear_conv_results(self) -> None:
        self.conv_results.clear()
        self.conv_tree.delete(*self.conv_tree.get_children())
        self.lbl_conv_count.config(text="Chưa có tệp nào được chuyển.")

    # ================================================================ Settings
    def _collect(self) -> DownloaderSettings:
        s = self.s
        s.url = self.v_url.get().strip() or s.url
        s.section = self.v_section.get().strip()
        s.open_detail = self.v_detail.get()
        s.all_pages = self.v_allpages.get()
        try:
            s.max_pages = max(1, int(self.v_maxpages.get()))
        except ValueError:
            s.max_pages = 5
        s.word_dir = self.v_dirs["word"].get().strip()
        s.excel_dir = self.v_dirs["excel"].get().strip()
        s.pdf_dir = self.v_dirs["pdf"].get().strip()
        s.other_dir = self.v_dirs["other"].get().strip()
        s.md_dir = self.v_dirs["md"].get().strip()
        s.get_word = self.v_gets["word"].get()
        s.get_excel = self.v_gets["excel"].get()
        s.get_pdf = self.v_gets["pdf"].get()
        s.get_other = self.v_gets["other"].get()
        s.save_mode = self.v_mode.get()
        s.per_doc_folder = self.v_perdoc.get()
        s.skip_existing = self.v_skip.get()
        s.save()
        return s

    def _on_save_settings(self) -> None:
        self._collect()
        self._log("✔ Đã lưu cài đặt thư mục và tùy chọn.")
        self.v_status.set("Đã lưu cài đặt thành công")

    def _pick_dir(self, var: tk.StringVar) -> None:
        d = filedialog.askdirectory(initialdir=var.get() or os.path.expanduser("~"))
        if d:
            var.set(os.path.normpath(d))

    def _open_dir(self, var: tk.StringVar) -> None:
        p = var.get().strip()
        if not p:
            return
        os.makedirs(p, exist_ok=True)
        os.startfile(p)

    # ================================================================ Table (Downloads)
    def _row_tag(self, a: Attachment, visual_idx: int) -> str:
        if a.status.startswith(("Xong", "Đã có")):
            return "ok"
        if a.status == "Lỗi":
            return "err"
        return "even" if visual_idx % 2 == 0 else "odd"

    def _update_count(self) -> None:
        if self.items:
            cnt = {c: sum(1 for a in self.items if a.category == c) for c in ("Word", "Excel", "PDF", "Khác")}
            sel = sum(1 for a in self.items if a.selected)
            self.lbl_count.config(
                text=f"Tổng {len(self.items)} tệp  ·  Word {cnt['Word']} · Excel {cnt['Excel']} · "
                f"PDF {cnt['PDF']} · Khác {cnt['Khác']}  |  Đang chọn: {sel}"
            )
            self.nav_items["download"].set_badge(str(len(self.items)))
        else:
            self.lbl_count.config(text="Chưa quét dữ liệu.")
            self.nav_items["download"].set_badge("")

    def _refresh_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        q = self.v_search.get().strip().lower() if hasattr(self, "v_search") else ""
        vis = 0
        for i, a in enumerate(self.items):
            if q and q not in f"{a.so_van_ban} {a.co_quan} {a.file_name} {a.category} {a.status}".lower():
                continue
            tag = self._row_tag(a, vis)
            self.tree.insert(
                "",
                tk.END,
                iid=str(i),
                tags=(tag,),
                values=("☑" if a.selected else "☐", i + 1, a.so_van_ban, a.co_quan, a.category, a.file_name, a.status),
            )
            vis += 1
        self._update_count()

    def _update_row(self, idx: int) -> None:
        if not self.tree.exists(str(idx)):
            return
        a = self.items[idx]
        vis = self.tree.index(str(idx))
        tag = self._row_tag(a, vis)
        self.tree.item(
            str(idx),
            tags=(tag,),
            values=("☑" if a.selected else "☐", idx + 1, a.so_van_ban, a.co_quan, a.category, a.file_name, a.status),
        )
        self.tree.see(str(idx))
        self._update_count()

    def _on_tree_click(self, e):
        if self.tree.identify("region", e.x, e.y) != "cell" or self.tree.identify_column(e.x) != "#1":
            return
        iid = self.tree.identify_row(e.y)
        if iid:
            a = self.items[int(iid)]
            a.selected = not a.selected
            self._update_row(int(iid))
            return "break"

    def _on_tree_space(self, _e):
        sel = self.tree.selection()
        if not sel:
            return
        for iid in sel:
            a = self.items[int(iid)]
            a.selected = not a.selected
            self._update_row(int(iid))
        return "break"

    def _on_tree_double(self, e):
        iid = self.tree.identify_row(e.y)
        if iid and self.items[int(iid)].saved_path and os.path.exists(self.items[int(iid)].saved_path):
            os.startfile(self.items[int(iid)].saved_path)

    def _select_all(self, flag: bool) -> None:
        for a in self.items:
            a.selected = flag
        self._refresh_tree()

    def _select_cat(self, cat: str) -> None:
        for a in self.items:
            a.selected = a.category == cat
        self._refresh_tree()

    # ================================================================ Table (Conversions)
    def _record_conv_log(self, msg: str) -> None:
        self.q.put(("log", msg))
        if msg.startswith("✔ ") and " -> " in msg:
            left, out_path = msg[2:].split(" -> ", 1)
            self.q.put(("conv_row", left.strip(), category_of(left.strip()), "✔ Đã chuyển", out_path.strip(), "ok"))
        elif msg.startswith("✖ "):
            body = msg[2:]
            name = body.split(":", 1)[0].strip() if ":" in body else body
            self.q.put(("conv_row", name, category_of(name), "✖ Lỗi", body, "err"))

    def _on_conv_double(self, e) -> None:
        iid = self.conv_tree.identify_row(e.y)
        if not iid:
            return
        idx = int(iid)
        if 0 <= idx < len(self.conv_results):
            out_path = self.conv_results[idx][3]
            if out_path and os.path.exists(out_path):
                os.startfile(out_path)

    # ================================================================ Actions
    def _busy(self, busy: bool, text: str = "", determinate: bool = False) -> None:
        st = tk.DISABLED if busy else tk.NORMAL
        for b in self._action_buttons:
            b.set_state(st)
        stop_st = tk.NORMAL if busy else tk.DISABLED
        self.btn_stop.set_state(stop_st)
        self.btn_stop_conv.set_state(stop_st)

        status_text = text or ("Đang chạy..." if busy else "Sẵn sàng")
        self.v_status.set(status_text)

        if busy:
            self.lbl_badge.config(text=f"●  {status_text}", fg=C_PRIMARY)
            if determinate and self._dl_total > 0:
                self.progress.stop()
                self.progress.config(mode="determinate", maximum=self._dl_total, value=self._dl_done)
            else:
                self.progress.config(mode="indeterminate")
                self.progress.start(12)
        else:
            self.lbl_badge.config(text="●  Sẵn sàng", fg=C_SUCCESS_FG)
            self.progress.stop()
            self.progress.config(mode="determinate", value=0)

    def _run(self, target, text: str, determinate: bool = False) -> None:
        if self.worker and self.worker.is_alive():
            return
        self.stop_event.clear()
        self._busy(True, text, determinate=determinate)
        self.worker = threading.Thread(target=target, daemon=True)
        self.worker.start()

    def _on_chrome(self) -> None:
        s = self._collect()
        try:
            launch_chrome(s, self._log)
        except Exception as exc:
            messagebox.showerror("Lỗi", str(exc))

    def _on_scan(self) -> None:
        s = self._collect()

        def job():
            bot = Downloader(s, lambda m: self.q.put(("log", m)), self.stop_event.is_set)
            try:
                items = bot.scan()
                self.q.put(("items", items))
                self.q.put(("log", f"Quét xong: {len(items)} tệp đính kèm."))
            except Exception as exc:
                self.q.put(("error", f"Lỗi quét: {exc}"))
            finally:
                bot.close()
                self.q.put(("done",))

        self._run(job, "Đang quét danh sách văn bản...")

    def _on_download(self) -> None:
        if not self.items:
            messagebox.showinfo("Chưa có dữ liệu", "Bấm 'Quét danh sách' trước.")
            return
        s = self._collect()
        self._dl_total = sum(1 for a in self.items if a.selected)
        self._dl_done = 0
        index = {id(a): i for i, a in enumerate(self.items)}

        def job():
            bot = Downloader(s, lambda m: self.q.put(("log", m)), self.stop_event.is_set)
            try:
                stats = bot.download(self.items, lambda a: self.q.put(("row", index[id(a)])))
                self.q.put(
                    ("log", f"HOÀN TẤT: tải {stats['ok']} · đã có {stats['skip']} · lỗi {stats['err']} · .md {stats['md']}")
                )
            except Exception as exc:
                self.q.put(("error", f"Lỗi tải: {exc}"))
            finally:
                bot.close()
                self.q.put(("done",))

        self._run(job, "Đang tải file...", determinate=True)

    def _on_convert_folder(self) -> None:
        s = self._collect()
        src = filedialog.askdirectory(title="Chọn thư mục chứa file Word/Excel/PDF cần chuyển sang .md")
        if not src:
            return
        md_dir = s.md_dir or os.path.join(src, "Markdown")

        def job():
            try:
                n = convert_existing_folder(
                    src,
                    md_dir,
                    self._record_conv_log,
                    self.stop_event.is_set,
                    lambda done, total: self.q.put(("progress", done, total, "Đang chuyển thư mục sang .md...")),
                )
                self.q.put(("log", f"Đã chuyển {n} file sang .md tại: {md_dir}"))
            finally:
                self.q.put(("done",))

        self._run(job, "Đang chuyển thư mục sang .md...")

    def _on_convert_files(self) -> None:
        s = self._collect()
        filetypes = [
            (
                "Tất cả tệp hỗ trợ (Word, Excel, PDF)",
                "*.doc *.docx *.docm *.rtf *.odt *.xls *.xlsx *.xlsm *.csv *.ods *.pdf",
            ),
            ("Word (*.doc, *.docx, *.docm, *.rtf, *.odt)", "*.doc *.docx *.docm *.rtf *.odt"),
            ("Excel (*.xls, *.xlsx, *.xlsm, *.csv, *.ods)", "*.xls *.xlsx *.xlsm *.csv *.ods"),
            ("PDF (*.pdf)", "*.pdf"),
            ("Tất cả tệp", "*.*"),
        ]
        picked = filedialog.askopenfilenames(
            title="Chọn một hoặc nhiều file Word/Excel/PDF cần chuyển sang .md",
            filetypes=filetypes,
        )
        if not picked:
            return
        files = list(picked)
        md_dir = s.md_dir or os.path.join(str(Path(files[0]).parent), "Markdown")
        self._dl_total = len(files)
        self._dl_done = 0

        def job():
            try:
                n = convert_existing_files(
                    files,
                    md_dir,
                    self._record_conv_log,
                    self.stop_event.is_set,
                    lambda done, total: self.q.put(("progress", done, total, "Đang chuyển file sang .md...")),
                )
                self.q.put(("log", f"Đã chuyển {n}/{len(files)} file sang .md tại: {md_dir}"))
            finally:
                self.q.put(("done",))

        self._run(job, f"Đang chuyển {len(files)} file sang .md...", determinate=True)

    def _on_debug(self) -> None:
        s = self._collect()

        def job():
            bot = Downloader(s, lambda m: self.q.put(("log", m)), self.stop_event.is_set)
            try:
                rep = bot.inspect()
                out = APP_DIR / "kiem_tra_trang.txt"
                out.write_text(rep, encoding="utf-8")
                self.q.put(("log", rep[:3000]))
                self.q.put(("log", f"(Đã lưu đầy đủ: {out})"))
            except Exception as exc:
                self.q.put(("error", str(exc)))
            finally:
                bot.close()
                self.q.put(("done",))

        self._run(job, "Đang kiểm tra trang...")

    def _on_stop(self) -> None:
        self.stop_event.set()
        self._log("Đang dừng sau bước hiện tại...")

    # ================================================================ Queue
    def _log(self, msg: str) -> None:
        tag = None
        if msg.startswith(("✖", "Lỗi")):
            tag = "err"
        elif msg.startswith(("HOÀN TẤT", "Quét xong", "Đã chuyển", "✔")):
            tag = "ok"
        elif msg.startswith(("Đang", "Mở")):
            tag = "info"

        self.txt.config(state=tk.NORMAL)
        if tag:
            self.txt.insert(tk.END, msg + "\n", tag)
        else:
            self.txt.insert(tk.END, msg + "\n")
        self.txt.see(tk.END)
        self.txt.config(state=tk.DISABLED)

    def _poll(self) -> None:
        try:
            while True:
                m = self.q.get_nowait()
                k = m[0]
                if k == "log":
                    self._log(m[1])
                elif k == "items":
                    self.items = m[1]
                    self._refresh_tree()
                elif k == "row":
                    idx = m[1]
                    self._update_row(idx)
                    if self._dl_total > 0 and self.items[idx].status != "Đang tải":
                        self._dl_done = min(self._dl_total, self._dl_done + 1)
                        self.progress.config(value=self._dl_done)
                        self.v_status.set(f"Đang tải file... ({self._dl_done}/{self._dl_total})")
                elif k == "conv_row":
                    name, cat, st, out_path, tag = m[1], m[2], m[3], m[4], m[5]
                    idx = len(self.conv_results)
                    self.conv_results.append((name, cat, st, out_path))
                    iid = str(idx)
                    self.conv_tree.insert("", tk.END, iid=iid, tags=(tag,), values=(idx + 1, name, cat, st, out_path))
                    self.conv_tree.see(iid)
                    ok_n = sum(1 for r in self.conv_results if r[2].startswith("✔"))
                    self.lbl_conv_count.config(text=f"Thành công: {ok_n} / Tổng: {len(self.conv_results)}")
                    self.nav_items["convert"].set_badge(str(ok_n) if ok_n else "")
                elif k == "progress":
                    done, total, label = m[1], m[2], m[3]
                    if total > 0:
                        self.progress.stop()
                        self.progress.config(mode="determinate", maximum=total, value=done)
                        self.v_status.set(f"{label} ({done}/{total})")
                elif k == "error":
                    self._log("✖ " + m[1])
                    messagebox.showerror("Lỗi", m[1])
                elif k == "done":
                    self._busy(False)
                    self._refresh_tree()
        except queue.Empty:
            pass
        self.root.after(100, self._poll)

    def _on_close(self) -> None:
        self.stop_event.set()
        try:
            self._collect()
        except Exception:
            pass
        self.root.destroy()


def main() -> None:
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
