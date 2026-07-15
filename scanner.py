import sys
import os
import io
import json
import threading
import concurrent.futures
import tkinter as tk
from tkinter import ttk, filedialog
from datetime import datetime
from urllib.request import urlopen, Request
from PIL import Image, ImageTk
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

try:
    from wbsdk import WBClient
    HAS_WBSDK = True
except ImportError:
    HAS_WBSDK = False
import requests

# ══ DESIGN SYSTEM ══
BG="#001117"; BG2="#161b22"; BG3="#21262d"; BG4="#30363d"
BORDER="#30363d"; ACCENT="#FF8A4C"; GOLD="#FFBA08"
GREEN="#3FB950"; RED="#FB5149"; ORANGE="#FF8A4C"
TXT="#E6D0F3"; TXT2="#8B949E"; TXT3="#6e7681"
HIGHLIGHT="#FF8A4C"; PURPLE="#FF8A4C"
WARN_BG="#D29922"

# Fonts - try system fonts, fallback to Segoe UI
FONT_TITLE = ("Orbitron", 18, "bold") if "Orbitron" in ["Orbitron"] else ("Segoe UI", 18, "bold")
FONT_SUBTITLE = ("Exo 2", 12, "bold") if "Exo 2" in ["Exo 2"] else ("Segoe UI", 12, "bold")
FONT_TEXT = ("Exo 2", 11) if "Exo 2" in ["Exo 2"] else ("Segoe UI", 11)
FONT_MONO = ("JetBrains Mono", 11) if "JetBrains Mono" in ["JetBrains Mono"] else ("Consolas", 11)

_executor = concurrent.futures.ThreadPoolExecutor(max_workers=4)


class PhotoCarousel:
    def __init__(self, parent):
        self.urls = []
        self.index = 0
        self.cache = {}
        self._zoom = 1.0
        self._orig_img = None
        self._drag_data = {"x": 0, "y": 0}

        self.frame = tk.Frame(parent, bg="#0d1117")

        self.canvas = tk.Canvas(self.frame, bg="#0d1117", highlightthickness=0, cursor="fleur")
        self.canvas.pack(fill="both", expand=True)

        self.arrow_l = tk.Label(self.canvas, text="‹", bg=BG4, fg="#fff",
                                 font=("Arial", 36, "bold"), cursor="hand2", padx=10)
        self.arrow_r = tk.Label(self.canvas, text="›", bg=BG4, fg="#fff",
                                 font=("Arial", 36, "bold"), cursor="hand2", padx=10)
        self.arrow_l.bind("<Button-1>", lambda e: self.prev())
        self.arrow_r.bind("<Button-1>", lambda e: self.next())

        # Zoom buttons
        self.btn_zin = tk.Label(self.canvas, text="+", bg=BG4, fg="#fff",
                                 font=("Arial", 18, "bold"), cursor="hand2", padx=8, pady=2)
        self.btn_zout = tk.Label(self.canvas, text="−", bg=BG4, fg="#fff",
                                  font=("Arial", 18, "bold"), cursor="hand2", padx=8, pady=2)
        self.btn_zreset = tk.Label(self.canvas, text="1:1", bg=BG4, fg=TXT2,
                                    font=("Consolas", 9, "bold"), cursor="hand2", padx=6, pady=2)
        self.btn_zin.bind("<Button-1>", lambda e: self.zoom_in())
        self.btn_zout.bind("<Button-1>", lambda e: self.zoom_out())
        self.btn_zreset.bind("<Button-1>", lambda e: self.zoom_reset())

        # Mouse wheel zoom
        self.canvas.bind("<MouseWheel>", self._on_wheel)
        self.canvas.bind("<Button-4>", lambda e: self.zoom_in())
        self.canvas.bind("<Button-5>", lambda e: self.zoom_out())

        # Drag to pan
        self.canvas.bind("<ButtonPress-2>", self._drag_start)
        self.canvas.bind("<B2-Motion>", self._drag_move)
        self.canvas.bind("<ButtonPress-1>", self._drag_start)
        self.canvas.bind("<B1-Motion>", self._drag_move)

        # Double-click reset
        self.canvas.bind("<Double-Button-1>", lambda e: self.zoom_reset())

        self.thumb_frame = tk.Frame(self.frame, bg="#0d1117")
        self.thumb_frame.pack(fill="x", padx=8, pady=(6, 8))

        self._photo_ref = None
        self._thumb_refs = []
        self._thumb_rects = []

    def set_urls(self, urls):
        self.urls = urls or []
        self.index = 0
        self.cache.clear()
        self._zoom = 1.0
        self._orig_img = None
        for w in self.thumb_frame.winfo_children():
            w.destroy()
        self._thumb_refs = []
        self._thumb_rects = []
        self._place_nav()
        self._build_thumbs()
        if self.urls:
            self._show()
        else:
            self.canvas.delete("all")
            w = self.canvas.winfo_width() or 400
            h = self.canvas.winfo_height() or 300
            self.canvas.create_text(w//2, h//2, text="Нет фото", fill=TXT3, font=("Segoe UI", 16))

    def prev(self):
        if self.index > 0:
            self.index -= 1
            self._zoom = 1.0
            self._show()
            self._highlight_thumb()

    def next(self):
        if self.index < len(self.urls) - 1:
            self.index += 1
            self._zoom = 1.0
            self._show()
            self._highlight_thumb()

    # ── Zoom ──────────────────────────────────────────────
    def zoom_in(self):
        if self._zoom < 5.0:
            self._zoom = min(self._zoom * 1.3, 5.0)
            self._redraw_zoomed()

    def zoom_out(self):
        if self._zoom > 0.3:
            self._zoom = max(self._zoom / 1.3, 0.3)
            self._redraw_zoomed()

    def zoom_reset(self):
        self._zoom = 1.0
        self._redraw_zoomed()

    def _on_wheel(self, event):
        if event.delta > 0:
            self.zoom_in()
        else:
            self.zoom_out()

    def _redraw_zoomed(self):
        if self._orig_img is None:
            return
        cw = self.canvas.winfo_width() or 600
        ch = self.canvas.winfo_height() or 450
        img = self._orig_img
        ratio = min((cw - 30) / img.width, (ch - 30) / img.height) * self._zoom
        w, h = max(int(img.width * ratio), 1), max(int(img.height * ratio), 1)
        resized = img.resize((w, h), Image.LANCZOS)
        self._photo_ref = ImageTk.PhotoImage(resized)
        self.canvas.delete("all")
        self.canvas.create_image(cw//2, ch//2, image=self._photo_ref, anchor="center")
        self._place_nav()
        self._place_zoom_btns()

    def _drag_start(self, event):
        self._drag_data["x"] = event.x
        self._drag_data["y"] = event.y

    def _drag_move(self, event):
        if self._zoom <= 1.0:
            return
        dx = event.x - self._drag_data["x"]
        dy = event.y - self._drag_data["y"]
        self._drag_data["x"] = event.x
        self._drag_data["y"] = event.y
        self.canvas.move("all", dx, dy)

    def _place_zoom_btns(self):
        self.btn_zin.place_forget()
        self.btn_zout.place_forget()
        self.btn_zreset.place_forget()
        if self._orig_img:
            self.canvas.update_idletasks()
            self.btn_zin.place(relx=1.0, x=-50, rely=1.0, y=-40, anchor="se")
            self.btn_zout.place(relx=1.0, x=-50, rely=1.0, y=-10, anchor="se")
            self.btn_zreset.config(text=f"{int(self._zoom*100)}%")
            self.btn_zreset.place(relx=1.0, x=-10, rely=1.0, y=-25, anchor="se")

    def _place_nav(self):
        self.arrow_l.place_forget()
        self.arrow_r.place_forget()
        if len(self.urls) > 1:
            self.canvas.update_idletasks()
            self.arrow_l.place(x=10, rely=0.5, anchor="w")
            self.arrow_r.place(relx=1.0, x=-10, rely=0.5, anchor="e")

    def _build_thumbs(self):
        for w in self.thumb_frame.winfo_children():
            w.destroy()
        self._thumb_refs = []
        self._thumb_rects = []
        self.thumbs_canvas = tk.Canvas(self.thumb_frame, bg="#0d1117", highlightthickness=0, height=64)
        self.thumbs_canvas.pack(fill="x")
        self.thumbs_canvas.after(100, self._draw_thumbs)

    def _draw_thumbs(self):
        self.thumbs_canvas.update_idletasks()
        cw = self.thumbs_canvas.winfo_width() or 600
        sz, gap = 56, 6
        total = len(self.urls) * (sz + gap) - gap
        sx = max((cw - total) // 2, 4)
        for i in range(len(self.urls)):
            x = sx + i * (sz + gap)
            r = self.thumbs_canvas.create_rectangle(x, 2, x+sz, 2+sz, outline=BORDER, width=2, tags=f"t{i}")
            self.thumbs_canvas.tag_bind(f"t{i}", "<Button-1>", lambda e, idx=i: self._click_thumb(idx))
            t = self.thumbs_canvas.create_text(x+sz//2, 2+sz//2, text="…", fill=TXT3, font=("Consolas", 8))
            self._thumb_rects.append((r, x, sz))
            self._thumb_refs.append(t)
            self._preload_thumb(i, x, sz)
        self._highlight_thumb()

    def _preload_thumb(self, idx, x, sz):
        url = self.urls[idx]
        def go():
            try:
                data = urlopen(Request(url, headers={"User-Agent": "M"}), timeout=10).read()
                img = Image.open(io.BytesIO(data)).convert("RGB").resize((sz, sz), Image.LANCZOS)
                tkimg = ImageTk.PhotoImage(img)
                self.frame.after(0, self._place_thumb, idx, tkimg)
            except Exception:
                pass
        _executor.submit(go)

    def _place_thumb(self, idx, tkimg):
        if idx < len(self._thumb_refs) and idx < len(self._thumb_rects):
            self.cache[f"th{idx}"] = tkimg
            self.thumbs_canvas.delete(self._thumb_refs[idx])
            r, x, sz = self._thumb_rects[idx]
            self._thumb_refs[idx] = self.thumbs_canvas.create_image(x+sz//2, 2+sz//2, image=tkimg)

    def _highlight_thumb(self):
        for i, item in enumerate(self._thumb_rects):
            r = item[0] if isinstance(item, tuple) else item
            self.thumbs_canvas.itemconfig(r, outline=ACCENT if i == self.index else BORDER)

    def _click_thumb(self, idx):
        self.index = idx
        self._show()
        self._highlight_thumb()

    def _show(self):
        url = self.urls[self.index]
        if url in self.cache and isinstance(self.cache[url], Image.Image):
            self._draw_img(self.cache[url])
            return
        self.canvas.delete("all")
        w = self.canvas.winfo_width() or 600
        h = self.canvas.winfo_height() or 450
        self.canvas.create_text(w//2, h//2, text="Загрузка…", fill=TXT3, font=("Segoe UI", 14))

        def go():
            try:
                data = urlopen(Request(url, headers={"User-Agent": "M"}), timeout=15).read()
                img = Image.open(io.BytesIO(data)).convert("RGB")
                self.cache[url] = img
                self.frame.after(0, self._draw_img, img)
            except Exception as e:
                self.frame.after(0, self._draw_err, str(e))
        _executor.submit(go)

    def _draw_img(self, img):
        self._orig_img = img
        cw = self.canvas.winfo_width() or 600
        ch = self.canvas.winfo_height() or 450
        ratio = min((cw - 30) / img.width, (ch - 30) / img.height) * self._zoom
        w, h = max(int(img.width * ratio), 1), max(int(img.height * ratio), 1)
        self._photo_ref = ImageTk.PhotoImage(img.resize((w, h), Image.LANCZOS))
        self.canvas.delete("all")
        self.canvas.create_image(cw//2, ch//2, image=self._photo_ref, anchor="center")
        self._place_nav()
        self._place_zoom_btns()

    def _draw_err(self, msg):
        self.canvas.delete("all")
        cw = self.canvas.winfo_width() or 400
        ch = self.canvas.winfo_height() or 300
        self.canvas.create_text(cw//2, ch//2, text=f"Ошибка\n{msg[:40]}", fill=RED, font=("Segoe UI", 12), justify="center")

    def preload_all(self):
        for i, url in enumerate(self.urls):
            if url not in self.cache:
                self._preload_thumb(i, 0, 56)


# Config file - save next to the EXE or script
if getattr(sys, 'frozen', False):
    CONFIG_FILE = os.path.join(os.path.dirname(sys.executable), "scanner_config.json")
else:
    CONFIG_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scanner_config.json")


class ScannerApp:
    def __init__(self):
        self.config = self._load_config()
        self.stores = self.config.get("stores", [])
        self.current_store_idx = self.config.get("current_store", 0)
        self.scan_list = []  # [{barcode, qty, size, brand, title, nm_id}, ...]
        self.imported_data = []  # [{barcode, qty, size}, ...] from old file

        self.root = tk.Tk()
        self.root.title("WB Barcode Scanner - AETHERKODE")
        self.root.geometry("1400x950")
        self.root.configure(bg=BG)
        self.root.minsize(1200, 800)
        
        # Set window icon (handles PyInstaller bundled files)
        try:
            if getattr(sys, 'frozen', False):
                base_path = sys._MEIPASS
            else:
                base_path = os.path.dirname(os.path.abspath(__file__))
            
            # Load PNG as icon for both taskbar and title bar
            icon_path = os.path.join(base_path, "logo.png")
            if os.path.exists(icon_path):
                icon_img = Image.open(icon_path).resize((64, 64), Image.LANCZOS)
                self._icon_photo = ImageTk.PhotoImage(icon_img)
                self.root.iconphoto(True, self._icon_photo)
            else:
                # Fallback to ICO
                ico_path = os.path.join(base_path, "logo.ico")
                if os.path.exists(ico_path):
                    self.root.iconbitmap(ico_path)
        except Exception as e:
            pass
        
        self._build_ui()
        self._bind_events()
        self._load_store()
        self.barcode_entry.focus_set()

    def _load_config(self):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {"stores": [], "current_store": 0}

    def _save_config(self):
        self.config["stores"] = self.stores
        self.config["current_store"] = self.current_store_idx
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(self.config, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    def _build_ui(self):
        # ══ TOP HEADER ══
        top = tk.Frame(self.root, bg=BG2, padx=20, pady=12)
        top.pack(fill="x")
        
        # Logo + Title (left side)
        logo_frame = tk.Frame(top, bg=BG2)
        logo_frame.pack(side="left")
        
        # Load and display logo image (handles PyInstaller bundled files)
        try:
            if getattr(sys, 'frozen', False):
                base_path = sys._MEIPASS
            else:
                base_path = os.path.dirname(os.path.abspath(__file__))
            logo_path = os.path.join(base_path, "logo.png")
            if os.path.exists(logo_path):
                self._logo_img = ImageTk.PhotoImage(Image.open(logo_path).resize((50, 50), Image.LANCZOS))
                tk.Label(logo_frame, image=self._logo_img, bg=BG2).pack(side="left")
            else:
                raise FileNotFoundError
        except:
            # Fallback to canvas logo
            logo_circle = tk.Canvas(logo_frame, width=50, height=50, bg=BG2, highlightthickness=0)
            logo_circle.pack(side="left")
            logo_circle.create_oval(2, 2, 48, 48, outline=ACCENT, width=2)
            logo_circle.create_text(25, 25, text="WB", fill=ACCENT, font=("Segoe UI", 14, "bold"))
        
        # Title
        title_frame = tk.Frame(logo_frame, bg=BG2)
        title_frame.pack(side="left", padx=(12,0))
        tk.Label(title_frame, text="WB BARCODE SCANNER", bg=BG2, fg=TXT, 
                 font=("Segoe UI", 18, "bold")).pack(anchor="w")
        tk.Label(title_frame, text="AETHERKODE", bg=BG2, fg=TXT3, 
                 font=("Segoe UI", 10)).pack(anchor="w")

        # API section (right side)
        api_wrap = tk.Frame(top, bg=BG2)
        api_wrap.pack(side="right")
        
        # API label + Store selector row
        store_row = tk.Frame(api_wrap, bg=BG2)
        store_row.pack(anchor="e", pady=(0,4))
        tk.Label(store_row, text="API ключ продавца:", bg=BG2, fg=TXT2, font=FONT_TEXT).pack(side="left")
        
        self.store_var = tk.StringVar()
        self.store_menu = tk.OptionMenu(store_row, self.store_var, [])
        self.store_menu.config(bg=BG3, fg=TXT, font=FONT_TEXT, highlightthickness=0,
                               activebackground=ACCENT, activeforeground="#fff",
                               relief="flat", bd=0, indicatoron=True, width=15)
        self.store_menu["menu"].config(bg=BG3, fg=TXT, activebackground=ACCENT,
                                        activeforeground="#fff", font=FONT_TEXT)
        self.store_menu.pack(side="left", padx=(6,4))
        
        add_btn = tk.Label(store_row, text="+", bg=BG3, fg=GREEN, font=("Arial", 14, "bold"),
                            cursor="hand2", padx=6, pady=1)
        add_btn.pack(side="left", padx=(0,2))
        add_btn.bind("<Button-1>", lambda e: self._add_store())
        del_btn = tk.Label(store_row, text="-", bg=BG3, fg=RED, font=("Arial", 14, "bold"),
                            cursor="hand2", padx=6, pady=1)
        del_btn.pack(side="left")
        del_btn.bind("<Button-1>", lambda e: self._del_store())
        self.store_var.trace_add("write", self._on_store_change)

        # API key entry row
        api_row = tk.Frame(api_wrap, bg=BG2)
        api_row.pack(anchor="e")
        
        self.api_entry = tk.Entry(api_row, show="*", width=40, font=FONT_MONO,
                                   bg=BG3, fg=TXT, insertbackground=TXT, relief="flat", bd=0,
                                   highlightthickness=1, highlightbackground=BORDER, highlightcolor=ACCENT)
        self.api_entry.pack(side="left", ipady=4, padx=(0,4))
        
        self._api_visible = False
        eye = tk.Label(api_row, text="[=]", bg=BG3, fg=TXT2, font=("Consolas", 12), 
                       cursor="hand2", padx=6, pady=4)
        eye.pack(side="left", padx=(0,4))
        eye.bind("<Button-1>", lambda e: self._toggle_api())
        
        load_btn = tk.Label(api_row, text="Загрузить из файла", bg=ACCENT, fg="#fff", 
                            font=FONT_TEXT, cursor="hand2", padx=12, pady=6)
        load_btn.pack(side="left", padx=(0,4))
        load_btn.bind("<Button-1>", lambda e: self._save_store())

        # ══ SCAN BAR ══
        scan_outer = tk.Frame(self.root, bg=BG)
        scan_outer.pack(fill="x", padx=20, pady=(12,6))
        scan_card = tk.Frame(scan_outer, bg=BG2, highlightbackground=ACCENT, highlightthickness=2)
        scan_card.pack(fill="x")
        si = tk.Frame(scan_card, bg=BG2)
        si.pack(fill="x", padx=16, pady=12)
        
        # Barcode icon
        barcode_icon = tk.Canvas(si, width=30, height=30, bg=BG2, highlightthickness=0)
        barcode_icon.pack(side="left")
        for x in [6, 10, 14, 18, 22]:
            barcode_icon.create_line(x, 5, x, 25, fill=ACCENT, width=2)
        
        tk.Label(si, text="SCAN BARCODE", bg=BG2, fg=ACCENT, 
                 font=("Segoe UI", 14, "bold")).pack(side="left", padx=(8,0))
        
        self.barcode_var = tk.StringVar()
        self.barcode_entry = tk.Entry(si, textvariable=self.barcode_var,
                                       font=("Consolas", 22, "bold"), bg=BG2, fg=GREEN,
                                       insertbackground=GREEN, relief="flat", bd=0)
        self.barcode_entry.pack(side="left", fill="x", expand=True, padx=(16,0), ipady=2)
        
        # Status indicator
        sf = tk.Frame(si, bg=BG3, padx=12, pady=6)
        sf.pack(side="right", padx=(10,0))
        self.status_dot = tk.Label(sf, text="", bg=BG3, fg=GREEN, font=("Arial", 10))
        self.status_dot.pack(side="left", padx=(0,4))
        self.status_lbl = tk.Label(sf, text="READY", bg=BG3, fg=GREEN, 
                                   font=("Segoe UI", 11, "bold"))
        self.status_lbl.pack(side="left")

        hf = tk.Frame(scan_outer, bg=BG)
        hf.pack(fill="x")
        tk.Label(hf, text="Как использовать: 1. Сканируйте штрихкод  2. Или введите вручную + Enter",
                 bg=BG, fg=TXT3, font=("Segoe UI", 9)).pack(anchor="w")

        # ══ MAIN ══
        main = tk.Frame(self.root, bg=BG)
        main.pack(fill="both", expand=True, padx=16, pady=6)

        # Photo
        left = tk.Frame(main, bg=BG)
        left.pack(side="left", fill="both", expand=True, padx=(0,8))
        tk.Label(left, text="Фото товара", bg=BG, fg=TXT, font=FONT_SUBTITLE).pack(anchor="w", pady=(0,4))
        photo_card = tk.Frame(left, bg=BG3, highlightbackground=ACCENT, highlightthickness=1)
        photo_card.pack(fill="both", expand=True)
        self.carousel = PhotoCarousel(photo_card)
        self.carousel.frame.pack(fill="both", expand=True)
        self.carousel.set_urls([])

        # Info section
        right = tk.Frame(main, bg=BG, width=340)
        right.pack(side="right", fill="y")
        right.pack_propagate(False)
        tk.Label(right, text="Информация о товаре", bg=BG, fg=TXT, 
                 font=FONT_SUBTITLE).pack(anchor="w", pady=(0,4))

        # Scrollable canvas for info
        info_canvas = tk.Canvas(right, bg=BG, highlightthickness=0)
        info_scrollbar = tk.Scrollbar(right, orient="vertical", command=info_canvas.yview)
        info_scrollbar.pack(side="right", fill="y")
        info_canvas.pack(side="left", fill="both", expand=True)
        info_canvas.configure(yscrollcommand=info_scrollbar.set)
        ic = tk.Frame(info_canvas, bg=BG2, highlightbackground=ACCENT, highlightthickness=1)
        info_canvas.create_window((0, 0), window=ic, anchor="nw", tags="ic_window")
        def configure_ic(event):
            info_canvas.configure(scrollregion=info_canvas.bbox("all"))
            info_canvas.itemconfig("ic_window", width=event.width)
        ic.bind("<Configure>", configure_ic)
        info_canvas.bind("<Configure>", lambda e: info_canvas.itemconfig("ic_window", width=e.width))

        self.info_rows = {}
        fields = [
            ("barcode","Barcode (штрихкод)","|||",ACCENT),
            ("nm_id","nmId","[ID]",ACCENT),
            ("vendor_code","Vendor Code","[VC]",ORANGE),
            ("brand","Brand (бренд)","[BR]",GREEN),
            ("title","Title (название)","[NM]",TXT),
            ("all_barcodes","All Barcodes","[BC]",TXT2),
        ]
        for key,label,icon,color in fields:
            row = tk.Frame(ic, bg=BG2, padx=14, pady=6)
            row.pack(fill="x")
            # Icon with colored background
            icon_canvas = tk.Canvas(row, width=28, height=28, bg=BG3, highlightthickness=0)
            icon_canvas.pack(side="left", padx=(0,8))
            icon_canvas.create_text(14, 14, text=icon, fill=color, font=("Consolas", 10, "bold"))
            
            lf2 = tk.Frame(row, bg=BG2)
            lf2.pack(side="left", fill="x", expand=True)
            tk.Label(lf2, text=label, bg=BG2, fg=TXT2, font=FONT_TEXT).pack(anchor="w")
            fnt = ("Consolas", 12, "bold") if key == "nm_id" else FONT_TEXT
            vl = tk.Label(lf2, text="--", bg=BG2, fg=color, font=fnt, anchor="w", wraplength=260, justify="left")
            vl.pack(anchor="w")
            self.info_rows[key] = vl
            cb = tk.Label(row, text="[COPY]", bg=BG2, fg=TXT3, font=("Consolas", 9), cursor="hand2", padx=4)
            cb.pack(side="right")
            cb.bind("<Button-1>", lambda e, k=key: self._copy(k))

        # Buttons
        self.wb_btn = tk.Button(ic, text="Open on Wildberries", bg=ACCENT, fg="#fff",
                                 font=("Segoe UI", 11, "bold"), relief="flat", bd=0,
                                 activebackground=GOLD, activeforeground="#000",
                                 cursor="hand2", command=self._open_wb, pady=8)
        self.wb_btn.pack(fill="x", padx=14, pady=(12,4))

        self.mismatch_btn = tk.Button(ic, text="Несовпадение баркода и принта",
                                       bg=RED, fg="#fff", font=("Segoe UI", 11, "bold"),
                                       relief="flat", bd=0, activebackground="#c62828",
                                       activeforeground="#fff", cursor="hand2",
                                       command=self._mark_mismatch, pady=8)
        self.mismatch_btn.pack(fill="x", padx=14, pady=(0,4))

        self.defect_btn = tk.Button(ic, text="Брак",
                                     bg=WARN_BG, fg="#000", font=("Segoe UI", 11, "bold"),
                                     relief="flat", bd=0, activebackground="#b8860b",
                                     activeforeground="#000", cursor="hand2",
                                     command=self._mark_defect, pady=8)
        self.defect_btn.pack(fill="x", padx=14, pady=(0,12))
        self._current_link = ""
        self._last_barcode = ""

        # ══ HISTORY ══
        ho = tk.Frame(self.root, bg=BG)
        ho.pack(fill="x", padx=16, pady=(6,4))

        hh = tk.Frame(ho, bg=BG)
        hh.pack(fill="x", pady=(0,4))
        tk.Label(hh, text="История сканирований", bg=BG, fg=TXT, font=("Segoe UI", 12, "bold")).pack(side="left")

        self.hist_search_var = tk.StringVar()
        se = tk.Entry(hh, textvariable=self.hist_search_var, font=("Segoe UI", 10), bg=BG3, fg=TXT,
                       insertbackground=TXT, relief="flat", bd=0, width=22,
                       highlightthickness=1, highlightbackground=BORDER)
        se.pack(side="right", ipady=3, padx=(0,6))
        cb2 = tk.Label(hh, text="Очистить", bg=BG, fg=RED, font=FONT_TEXT, cursor="hand2")
        cb2.pack(side="right", padx=(0,10))
        cb2.bind("<Button-1>", lambda e: self._clear_history())
        imp_btn = tk.Label(hh, text="Импорт", bg=BG, fg=ACCENT, font=FONT_SUBTITLE, cursor="hand2")
        imp_btn.pack(side="right", padx=(0,10))
        imp_btn.bind("<Button-1>", lambda e: self._import_old())

        hc = tk.Frame(ho, bg=BG2, highlightbackground=ACCENT, highlightthickness=1)
        hc.pack(fill="x")
        cols = ("time","barcode","nm_id","brand","title")
        self.hist_tree = ttk.Treeview(hc, columns=cols, show="headings", height=4)
        s = ttk.Style()
        s.configure("Treeview", background=BG2, foreground=TXT, fieldbackground=BG2, font=FONT_TEXT, rowheight=30)
        s.configure("Treeview.Heading", background=BG3, foreground=ACCENT, font=FONT_SUBTITLE)
        s.map("Treeview", background=[("selected", ACCENT)])
        for c,t in [("time","Время"),("barcode","Штрихкод"),("nm_id","nmId"),("brand","Бренд"),("title","Название товара")]:
            self.hist_tree.heading(c, text=t)
        self.hist_tree.column("time", width=100, anchor="center")
        self.hist_tree.column("barcode", width=160)
        self.hist_tree.column("nm_id", width=90, anchor="center")
        self.hist_tree.column("brand", width=130)
        self.hist_tree.column("title", width=420)
        self.hist_tree.pack(fill="x", padx=1, pady=1)

        # ══ STATUS BAR ══
        bot = tk.Frame(self.root, bg=BG2, padx=20, pady=8)
        bot.pack(fill="x", side="bottom")
        tk.Label(bot, text="Статус:", bg=BG2, fg=TXT2, font=FONT_TEXT).pack(side="left")
        self.sbar = tk.Label(bot, text="READY", bg=BG2, fg=GREEN, font=FONT_SUBTITLE)
        self.sbar.pack(side="left", padx=(4,20))
        tk.Label(bot, text=f"API: {'Seller' if HAS_WBSDK else 'Public'}", bg=BG2,
                 fg=GREEN if HAS_WBSDK else TXT3, font=FONT_TEXT).pack(side="left", padx=(0,20))
        self.found_lbl = tk.Label(bot, text="Найдено: 0", bg=BG2, fg=TXT2, font=FONT_TEXT)
        self.found_lbl.pack(side="right")
        self.found_count = 0

    # ─── Focus & Bindings ─────────────────────────────────
    def _ensure_focus(self):
        if self.focus_get() != self.api_entry:
            self.barcode_entry.focus_set()

    def _bind_events(self):
        self.barcode_var.trace_add("write", self._on_type)
        self.barcode_entry.bind("<Return>", self._on_scan)
        self.barcode_entry.bind("<Control-v>", self._paste_barcode)
        self.barcode_entry.bind("<Button-3>", self._barcode_menu)
        self.api_entry.bind("<Control-v>", self._paste_api)
        self.api_entry.bind("<Button-3>", self._api_menu)
        self.hist_search_var.trace_add("write", self._filter_history)
        self.root.bind("<Button-1>", self._on_click)

    def _on_type(self, *args):
        v = self.barcode_var.get()
        if "\r" in v or "\n" in v:
            clean = v.replace("\r", "").replace("\n", "")
            self.barcode_var.set(clean)
            if len(clean) >= 3:
                self.root.after(10, self._on_scan)

    def _on_click(self, event):
        if event.widget not in (self.api_entry, self.api_entry):
            self.root.after(100, lambda: self.barcode_entry.focus_set())

    def _on_scan(self, event=None):
        barcode = self.barcode_var.get().strip()
        if not barcode or len(barcode) < 3:
            return
        self.status_lbl.config(text="ПОИСК", fg=ORANGE)
        self.status_dot.config(fg=ORANGE)
        self.sbar.config(text="SEARCHING", fg=ORANGE)
        threading.Thread(target=self._do_search, args=(barcode,), daemon=True).start()

    def _paste_barcode(self, event=None):
        try:
            text = self.root.clipboard_get().strip()
            self.barcode_var.set(text)
            if len(text) >= 3:
                self.root.after(50, self._on_scan)
        except tk.TclError:
            pass
        return "break"

    def _paste_api(self, event=None):
        try:
            self.api_entry.delete(0, "end")
            self.api_entry.insert(0, self.root.clipboard_get())
        except tk.TclError:
            pass
        return "break"

    def _toggle_api(self):
        self._api_visible = not self._api_visible
        self.api_entry.config(show="" if self._api_visible else "•")

    # ─── Store Management ─────────────────────────────────
    def _load_store(self):
        self._update_store_menu()
        if self.stores and 0 <= self.current_store_idx < len(self.stores):
            store = self.stores[self.current_store_idx]
            self.api_entry.delete(0, "end")
            self.api_entry.insert(0, store.get("key", ""))
            self.store_var.set(store.get("name", f"Магазин {self.current_store_idx + 1}"))
        else:
            self.store_var.set("")

    def _update_store_menu(self):
        names = [s.get("name", f"Магазин {i+1}") for i, s in enumerate(self.stores)]
        self.store_menu["menu"].delete(0, "end")
        for n in names:
            self.store_menu["menu"].add_command(label=n, command=lambda v=n: self.store_var.set(v))
        if names and 0 <= self.current_store_idx < len(names):
            self.store_var.set(names[self.current_store_idx])

    def _on_store_change(self, *args):
        name = self.store_var.get()
        for i, s in enumerate(self.stores):
            if s.get("name") == name:
                self.current_store_idx = i
                self.api_entry.delete(0, "end")
                self.api_entry.insert(0, s.get("key", ""))
                self._save_config()
                break

    def _add_store(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("Новый магазин")
        dialog.geometry("400x150")
        dialog.configure(bg=BG2)
        dialog.transient(self.root)
        dialog.grab_set()

        tk.Label(dialog, text="Название магазина:", bg=BG2, fg=TXT, font=("Segoe UI", 11)).pack(padx=16, pady=(16,4), anchor="w")
        name_entry = tk.Entry(dialog, font=("Segoe UI", 11), bg=BG3, fg=TXT, insertbackground=TXT, relief="flat")
        name_entry.pack(fill="x", padx=16, ipady=4)
        name_entry.focus_set()

        tk.Label(dialog, text="API ключ:", bg=BG2, fg=TXT, font=("Segoe UI", 11)).pack(padx=16, pady=(8,4), anchor="w")
        key_entry = tk.Entry(dialog, font=("Consolas", 10), bg=BG3, fg=TXT, insertbackground=TXT, relief="flat")
        key_entry.pack(fill="x", padx=16, ipady=4)

        btn_frame = tk.Frame(dialog, bg=BG2)
        btn_frame.pack(fill="x", padx=16, pady=12)

        def confirm():
            name = name_entry.get().strip() or f"Магазин {len(self.stores) + 1}"
            key = key_entry.get().strip()
            self.stores.append({"name": name, "key": key})
            self.current_store_idx = len(self.stores) - 1
            self._update_store_menu()
            self._load_store()
            self._save_config()
            dialog.destroy()

        tk.Button(btn_frame, text="Добавить", bg=GREEN, fg="#fff", font=("Segoe UI", 10, "bold"),
                  relief="flat", command=confirm, cursor="hand2").pack(side="right")
        tk.Button(btn_frame, text="Отмена", bg=BG3, fg=TXT, font=("Segoe UI", 10),
                  relief="flat", command=dialog.destroy, cursor="hand2").pack(side="right", padx=(0,8))

    def _del_store(self):
        if not self.stores:
            return
        idx = self.current_store_idx
        name = self.stores[idx].get("name", "")
        self.stores.pop(idx)
        self.current_store_idx = max(0, idx - 1)
        self._update_store_menu()
        self._load_store()
        self._save_config()

    def _save_store(self):
        if not self.stores:
            self.stores.append({"name": "Магазин 1", "key": ""})
            self.current_store_idx = 0
        self.stores[self.current_store_idx]["key"] = self.api_entry.get().strip()
        name = self.store_var.get()
        if name:
            self.stores[self.current_store_idx]["name"] = name
        self._save_config()
        self.status_lbl.config(text="СОХРАНЕНО", fg=GREEN)
        self.sbar.config(text=f"Saved: {name}", fg=GREEN)

    def _load_api_file(self):
        path = filedialog.askopenfilename(filetypes=[("Text","*.txt"),("All","*.*")])
        if path:
            try:
                with open(path, "r", encoding="utf-8") as f:
                    self.api_entry.delete(0, "end")
                    self.api_entry.insert(0, f.read().strip())
            except Exception:
                pass

    def _barcode_menu(self, event):
        m = tk.Menu(self.root, tearoff=0, bg=BG3, fg=TXT, activebackground=HIGHLIGHT, font=("Segoe UI", 10))
        m.add_command(label="Вставить", command=self._paste_barcode)
        m.add_separator()
        m.add_command(label="Очистить", command=lambda: self.barcode_var.set(""))
        m.tk_popup(event.x_root, event.y_root)

    def _api_menu(self, event):
        m = tk.Menu(self.root, tearoff=0, bg=BG3, fg=TXT, activebackground=HIGHLIGHT, font=("Segoe UI", 10))
        m.add_command(label="Вставить", command=self._paste_api)
        m.add_separator()
        m.add_command(label="Из файла...", command=self._load_api_file)
        m.tk_popup(event.x_root, event.y_root)

    def _copy(self, key):
        v = self.info_rows[key].cget("text")
        if v and v != "—":
            self.root.clipboard_clear()
            self.root.clipboard_append(v)

    def _open_wb(self):
        if self._current_link:
            import webbrowser; webbrowser.open(self._current_link)

    def _import_old(self):
        path = filedialog.askopenfilename(
            title="Выберите старый файл Excel",
            filetypes=[("Excel", "*.xlsx"), ("All", "*.*")])
        if not path:
            return
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, read_only=True)
            ws = wb.active
            self.imported_data = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0]:
                    self.imported_data.append({
                        "barcode": str(row[0]).strip(),
                        "qty": int(row[1]) if row[1] else 1,
                        "size": str(row[2]) if row[2] else "",
                    })
            wb.close()
            self.sbar.config(text=f"Импорт: {len(self.imported_data)} записей из {os.path.basename(path)}", fg=ACCENT)
        except Exception as ex:
            self.sbar.config(text=f"Ошибка импорта: {ex}", fg=RED)

    def _mark_mismatch(self):
        if not self._last_barcode:
            return
        # Find good entry and take 1 from qty
        entry_ref = None
        for item in reversed(self.scan_list):
            if (item["barcode"] == self._last_barcode
                    and not item.get("mismatch") and not item.get("defect")):
                entry_ref = item
                break
        if not entry_ref or entry_ref["qty"] < 1:
            return
        entry_ref["qty"] -= 1
        if entry_ref["qty"] <= 0:
            self.scan_list.remove(entry_ref)
        # Create new mismatch entry
        self.scan_list.append({
            "barcode": self._last_barcode,
            "qty": 1,
            "size": entry_ref.get("size", ""),
            "brand": entry_ref.get("brand", ""),
            "title": entry_ref.get("title", ""),
            "nm_id": entry_ref.get("nm_id", ""),
            "mismatch": True,
        })
        self._save_excel()
        self.sbar.config(text=f"⚠️ Несовпадение: {self._last_barcode}", fg=RED)
        self.status_lbl.config(text="⚠️ MISMATCH", fg=RED)

    def _mark_defect(self):
        if not self._last_barcode:
            return
        # Find good entry and take 1 from qty
        entry_ref = None
        for item in reversed(self.scan_list):
            if (item["barcode"] == self._last_barcode
                    and not item.get("mismatch") and not item.get("defect")):
                entry_ref = item
                break
        if not entry_ref or entry_ref["qty"] < 1:
            return
        # Show reason dialog
        reason = self._ask_defect_reason()
        if not reason:
            return
        entry_ref["qty"] -= 1
        if entry_ref["qty"] <= 0:
            self.scan_list.remove(entry_ref)
        # Create new defect entry
        self.scan_list.append({
            "barcode": self._last_barcode,
            "qty": 1,
            "size": entry_ref.get("size", ""),
            "brand": entry_ref.get("brand", ""),
            "title": entry_ref.get("title", ""),
            "nm_id": entry_ref.get("nm_id", ""),
            "mismatch": False,
            "defect": reason,
        })
        self._save_excel()
        self.sbar.config(text=f"🔧 Брак: {self._last_barcode} — {reason}", fg="#d29922")
        self.status_lbl.config(text="🔧 DEFECT", fg="#d29922")

    def _ask_defect_reason(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("Причина брака")
        dialog.geometry("500x520")
        dialog.configure(bg=BG2)
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()
        dialog.update_idletasks()
        x = (dialog.winfo_screenwidth() // 2) - 250
        y = (dialog.winfo_screenheight() // 2) - 260
        dialog.geometry(f"500x520+{x}+{y}")

        # Header
        hdr = tk.Frame(dialog, bg=ACCENT, height=50)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="Укажите причину брака", bg=ACCENT, fg="#fff",
                 font=("Segoe UI", 13, "bold")).pack(pady=12)

        # Barcode display
        tk.Label(dialog, text=f"Штрихкод: {self._last_barcode}", bg=BG2, fg=TXT2,
                 font=FONT_MONO).pack(anchor="w", padx=20, pady=(12,4))

        tk.Label(dialog, text="Выберите причину:", bg=BG2, fg=TXT,
                 font=FONT_SUBTITLE).pack(anchor="w", padx=20, pady=(8,4))

        reasons = ["Повреждена ткань", "Пятна", "Порвана", "Неверный размер",
                    "Другой принт", "Дефект печати"]
        var = tk.StringVar(value=reasons[0])

        btn_frame = tk.Frame(dialog, bg=BG2)
        btn_frame.pack(fill="x", padx=20)

        for r_text in reasons:
            b = tk.Radiobutton(btn_frame, text=r_text, variable=var, value=r_text,
                               bg=BG2, fg=TXT, selectcolor=BG3, activebackground=BG2,
                               activeforeground=TXT, font=FONT_TEXT,
                               indicatoron=True, padx=8, pady=4)
            b.pack(anchor="w")

        tk.Label(dialog, text="Своя причина:", bg=BG2, fg=TXT2,
                 font=FONT_SUBTITLE).pack(anchor="w", padx=20, pady=(12,4))
        custom_entry = tk.Entry(dialog, font=FONT_TEXT, bg=BG3, fg=TXT,
                                insertbackground=TXT, relief="flat", bd=0,
                                highlightthickness=2, highlightbackground=BORDER,
                                highlightcolor=ACCENT)
        custom_entry.pack(fill="x", padx=20, ipady=6)

        result = [None]
        def ok():
            custom = custom_entry.get().strip()
            result[0] = custom if custom else var.get()
            dialog.destroy()
        def cancel():
            dialog.destroy()

        bf = tk.Frame(dialog, bg=BG2)
        bf.pack(fill="x", padx=20, pady=20)
        tk.Button(bf, text="Подтвердить", bg=ACCENT, fg="#fff", font=FONT_SUBTITLE,
                  relief="flat", bd=0, command=ok, padx=24, pady=8, cursor="hand2").pack(side="left", padx=(0,12))
        tk.Button(bf, text="Отмена", bg=BG3, fg=TXT2, font=FONT_TEXT,
                  relief="flat", bd=0, command=cancel, padx=24, pady=8, cursor="hand2").pack(side="left")

        self.root.wait_window(dialog)
        return result[0]

    def _filter_history(self, *args):
        q = self.hist_search_var.get().lower()
        for item in self.hist_tree.get_children():
            vals = self.hist_tree.item(item, "values")
            if q and not any(q in str(v).lower() for v in vals):
                self.hist_tree.detach(item)
            else:
                self.hist_tree.reattach(item, "", "end")

    def _clear_history(self):
        for item in self.hist_tree.get_children():
            self.hist_tree.delete(item)
        self.found_count = 0
        self.found_lbl.config(text="Найдено: 0")

    # ─── Search ───────────────────────────────────────────
    def _do_search(self, barcode):
        result = None
        found_store_idx = -1

        # Try all configured stores first
        if self.stores and HAS_WBSDK:
            for i, store in enumerate(self.stores):
                key = store.get("key", "").strip()
                if not key:
                    continue
                result = self._sdk(barcode, key)
                if result:
                    found_store_idx = i
                    break

        # Fallback to current API entry (if manual input)
        if not result:
            api_key = self.api_entry.get().strip()
            if api_key and HAS_WBSDK:
                result = self._sdk(barcode, api_key)

        # Fallback to public API
        if not result:
            result = self._pub(barcode)

        if result:
            self.root.after(0, self._show_result, barcode, result, found_store_idx)
        else:
            self.root.after(0, self._show_miss, barcode)

    def _sdk(self, barcode, key):
        try:
            c = WBClient(token=key)
            raw = c.content.post("/content/v2/get/cards/list",
                json={"settings":{"filter":{"textSearch":str(barcode),"withPhoto":-1},"cursor":{"limit":10}}},
                response_model=None)
            cards = raw.get("cards",[]) if isinstance(raw,dict) else []
            if not cards: return None
            card = cards[0]
            photos = []
            for ph in card.get("photos",[]):
                u = ph.get("big","") or ph.get("c516x688","") or ph.get("c246x328","")
                if u: photos.append(u)
            skus = set()
            size = ""
            for sz in card.get("sizes",[]):
                skus.update(sz.get("skus",[]))
                if barcode in sz.get("skus",[]):
                    size = sz.get("techSize","") or sz.get("wbSize","")
            return {"nm_id":str(card.get("nmID","")),"vendor_code":card.get("vendorCode",""),
                    "brand":card.get("brand",""),"title":card.get("title",""),
                    "size":size,"all_barcodes":", ".join(sorted(skus)),"photos":photos,
                    "link":f"https://www.wildberries.ru/catalog/{card.get('nmID','')}/detail.aspx"}
        except: return None

    def _pub(self, barcode):
        try:
            r = requests.get("https://u-search.wb.ru/exactmatch/ru/common/v18/search",
                params={"appType":1,"curr":"rub","dest":-1257786,"lang":"ru","page":1,
                         "query":str(barcode),"resultset":"catalog","sort":"popular","spp":30},
                headers={"User-Agent":"Mozilla/5.0","Accept":"*/*",
                          "Origin":"https://www.wildberries.ru","Referer":"https://www.wildberries.ru/"},
                timeout=10)
            if r.status_code != 200: return None
            prods = r.json().get("products",[])
            if not prods: return None
            p = prods[0]; nm = p.get("id",""); v = nm//100000; pt = nm//1000
            pics = p.get("pics",1)
            photos = [f"https://basket-{v}.wbbasket.ru/vol{v}/part{pt}/{nm}/images/big/{i}.webp" for i in range(1, pics + 1)]
            size = ""
            for sz in p.get("sizes",[]):
                if barcode in sz.get("skus",[]):
                    size = sz.get("origName","") or sz.get("name","")
            return {"nm_id":str(nm),"vendor_code":"","brand":p.get("brand",""),
                    "title":p.get("name",""),"size":size,"all_barcodes":"","photos":photos,
                    "link":f"https://www.wildberries.ru/catalog/{nm}/detail.aspx"}
        except: return None

    # ─── Show ─────────────────────────────────────────────
    def _show_result(self, barcode, result, found_store_idx=-1):
        self.status_lbl.config(text="НАЙДЕНО", fg=GREEN)
        self.status_dot.config(fg=GREEN)
        self.sbar.config(text="READY", fg=GREEN)

        # Auto-switch to found store
        if found_store_idx >= 0 and found_store_idx < len(self.stores):
            store_name = self.stores[found_store_idx].get("name", "")
            self.current_store_idx = found_store_idx
            self.store_var.set(store_name)
            self.api_entry.delete(0, "end")
            self.api_entry.insert(0, self.stores[found_store_idx].get("key", ""))
            self.sbar.config(text=f"Магазин: {store_name}", fg=ACCENT)

        for k,v in [("barcode",barcode),("nm_id",result["nm_id"]),
                     ("vendor_code",result["vendor_code"]),("brand",result["brand"]),
                     ("title",result["title"]),("all_barcodes",result["all_barcodes"])]:
            d = v if v else "—"
            if k=="title" and len(d)>50: d=d[:47]+"..."
            self.info_rows[k].config(text=d)

        self._current_link = result.get("link","")
        self.carousel.set_urls(result.get("photos",[]))
        self.carousel.preload_all()
        self._last_barcode = barcode

        # Add to scan list - always new entry
        size = result.get("size","")
        self.scan_list.append({
            "barcode": barcode,
            "qty": 1,
            "size": size,
            "brand": result.get("brand",""),
            "title": result.get("title",""),
            "nm_id": result.get("nm_id",""),
            "mismatch": False,
        })
        self._save_excel()

        now = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
        self.hist_tree.insert("","end",values=(now,barcode,result["nm_id"],result["brand"],result["title"][:50]))
        self.found_count += 1
        self.found_lbl.config(text=f"Найдено: {self.found_count}")

        self.barcode_var.set("")
        self.barcode_entry.focus_set()

    def _show_miss(self, barcode):
        self.status_lbl.config(text="НЕ НАЙДЕНО", fg=RED)
        self.status_dot.config(fg=RED)
        self.sbar.config(text="NOT FOUND", fg=RED)
        for k in self.info_rows: self.info_rows[k].config(text="—")
        self.carousel.set_urls([])
        self._current_link = ""
        self.barcode_var.set("")
        self.barcode_entry.focus_set()

    def _save_excel(self):
        if not self.scan_list:
            return
        # Save Excel next to the EXE or script
        if getattr(sys, 'frozen', False):
            script_dir = os.path.dirname(sys.executable)
        else:
            script_dir = os.path.dirname(os.path.abspath(__file__))
        today = datetime.now().strftime("%Y-%m-%d")
        filepath = os.path.join(script_dir, f"scan_{today}.xlsx")

        wb = Workbook()
        hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        hdr_fill = PatternFill(start_color="FF8A4C", end_color="FF8A4C", fill_type="solid")
        hdr_align = Alignment(horizontal="center", vertical="center")
        cell_align = Alignment(horizontal="center", vertical="center")
        border = Border(
            left=Side(style="thin"), right=Side(style="thin"),
            top=Side(style="thin"), bottom=Side(style="thin"))
        red_fill = PatternFill(start_color="FB5149", end_color="FB5149", fill_type="solid")
        red_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")

        # ── Sheet 1: Сканирование ──
        ws = wb.active
        ws.title = "Сканирование"

        defect_fill = PatternFill(start_color="D29922", end_color="D29922", fill_type="solid")
        defect_font = Font(name="Calibri", size=11, bold=True, color="000000")
        defect_hdr_fill = PatternFill(start_color="D29922", end_color="D29922", fill_type="solid")
        mismatch_hdr_fill = PatternFill(start_color="FB5149", end_color="FB5149", fill_type="solid")
        mis_bg = PatternFill(start_color="3d1214", end_color="3d1214", fill_type="solid")
        def_bg = PatternFill(start_color="3d2e00", end_color="3d2e00", fill_type="solid")

        headers = [
            ("A", "Штрихкод",              20, hdr_fill),
            ("B", "Кол-во",                10, hdr_fill),
            ("C", "Размер",                10, hdr_fill),
            ("D", "Штрихкод (нет совпадения)", 22, mismatch_hdr_fill),
            ("E", "Кол-во",                10, mismatch_hdr_fill),
            ("F", "Размер",                10, mismatch_hdr_fill),
            ("G", "Штрихкод (брак)",       20, defect_hdr_fill),
            ("H", "Кол-во",                10, defect_hdr_fill),
            ("I", "Размер",                10, defect_hdr_fill),
            ("J", "Причина брака",         22, defect_hdr_fill),
        ]
        for col, title, w, fill in headers:
            c = ws[f"{col}1"]
            c.value = title; c.font = hdr_font; c.fill = fill
            c.alignment = hdr_align; c.border = border
            ws.column_dimensions[col].width = w

        # Normal: ALL non-mismatch, non-defect entries, grouped by barcode
        from collections import OrderedDict
        normal_merged = OrderedDict()
        for item in self.scan_list:
            if not item.get("mismatch") and not item.get("defect"):
                bc = item["barcode"]
                if bc in normal_merged:
                    normal_merged[bc]["qty"] += item["qty"]
                else:
                    normal_merged[bc] = {
                        "barcode": bc, "qty": item["qty"],
                        "size": item.get("size", "")}

        # Mismatch: group by barcode (all mismatches same type)
        mismatch_merged = OrderedDict()
        for item in self.scan_list:
            if item.get("mismatch"):
                bc = item["barcode"]
                if bc in mismatch_merged:
                    mismatch_merged[bc]["qty"] += item["qty"]
                else:
                    mismatch_merged[bc] = {
                        "barcode": bc, "qty": item["qty"],
                        "size": item.get("size", "")}

        # Defect: group by barcode + reason
        defect_merged = OrderedDict()
        for item in self.scan_list:
            if item.get("defect"):
                bc = item["barcode"]
                reason = item["defect"]
                key = (bc, reason)
                if key in defect_merged:
                    defect_merged[key]["qty"] += item["qty"]
                else:
                    defect_merged[key] = {
                        "barcode": bc, "qty": item["qty"],
                        "size": item.get("size", ""),
                        "defect": reason}

        normal_list = list(normal_merged.values())
        mismatch_list = list(mismatch_merged.values())
        defect_list = list(defect_merged.values())

        max_rows = max(len(normal_list), len(mismatch_list), len(defect_list))
        for i in range(max_rows):
            row = i + 2

            # Normal (A-C) — NO color
            if i < len(normal_list):
                item = normal_list[i]
                ws[f"A{row}"] = item["barcode"]
                ws[f"B{row}"] = item["qty"]
                ws[f"C{row}"] = item["size"] or "—"

            # Mismatch (D-F) — red bg
            if i < len(mismatch_list):
                item = mismatch_list[i]
                ws[f"D{row}"] = item["barcode"]
                ws[f"E{row}"] = item["qty"]
                ws[f"F{row}"] = item["size"] or "—"

            # Defect (G-J) — yellow bg
            if i < len(defect_list):
                item = defect_list[i]
                ws[f"G{row}"] = item["barcode"]
                ws[f"H{row}"] = item["qty"]
                ws[f"I{row}"] = item["size"] or "—"
                ws[f"J{row}"] = item.get("defect", "")

            for col_idx in range(1, 11):
                c = ws.cell(row=row, column=col_idx)
                c.alignment = cell_align
                c.border = border
                if i < len(mismatch_list) and 4 <= col_idx <= 6:
                    c.fill = mis_bg; c.font = Font(name="Calibri", size=11, color="FB5149")
                if i < len(defect_list) and 7 <= col_idx <= 10:
                    c.fill = def_bg; c.font = Font(name="Calibri", size=11, color="D29922")
                if i < len(defect_list) and col_idx == 10:
                    c.fill = defect_fill; c.font = defect_font

        ws.freeze_panes = "A2"

        # ── Sheet 2: Свод ──
        ss = wb.create_sheet("Свод")

        green_fill = PatternFill(start_color="3FB950", end_color="3FB950", fill_type="solid")
        green_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        title_font = Font(name="Calibri", size=14, bold=True, color="FF8A4C")
        label_font = Font(name="Calibri", size=11, bold=True)

        # Title
        ss.merge_cells("A1:D1")
        ss["A1"].value = f"Свод за {today}"
        ss["A1"].font = title_font
        ss["A1"].alignment = Alignment(horizontal="center")

        # Stats
        total_barcodes = len(set(item["barcode"] for item in self.scan_list))
        total_qty = sum(item["qty"] for item in self.scan_list)
        mismatched = [item for item in self.scan_list if item.get("mismatch", False)]
        matched = [item for item in self.scan_list if not item.get("mismatch", False)]
        defect_items = [item for item in self.scan_list if item.get("defect")]
        mismatch_count = len(mismatched)
        mismatch_qty = sum(item["qty"] for item in mismatched)
        defect_qty = sum(item["qty"] for item in defect_items)

        stats = [
            ("Уникальных штрихкодов", total_barcodes),
            ("Всего единиц", total_qty),
            ("Совпадение (кол-во записей)", len(matched) - len(defect_items)),
            ("Несовпадение (кол-во записей)", mismatch_count),
            ("Брак (кол-во записей)", len(defect_items)),
            ("Единиц совпадение", sum(item["qty"] for item in matched) - defect_qty),
            ("Единиц несовпадение", mismatch_qty),
            ("Единиц брак", defect_qty),
        ]

        for i, (label, value) in enumerate(stats):
            r = i + 3
            ss[f"A{r}"] = label
            ss[f"A{r}"].font = label_font
            ss[f"A{r}"].border = border
            ss[f"A{r}"].alignment = Alignment(horizontal="left")
            ss[f"B{r}"] = value
            ss[f"B{r}"].font = Font(name="Calibri", size=11, bold=True)
            ss[f"B{r}"].border = border
            ss[f"B{r}"].alignment = cell_align
            if "Несовпадение" in label:
                ss[f"A{r}"].fill = PatternFill(start_color="3d1214", end_color="3d1214", fill_type="solid")
                ss[f"A{r}"].font = Font(name="Calibri", size=11, bold=True, color="FB5149")
                ss[f"B{r}"].fill = PatternFill(start_color="3d1214", end_color="3d1214", fill_type="solid")
                ss[f"B{r}"].font = Font(name="Calibri", size=11, bold=True, color="FB5149")
            if "брак" in label.lower():
                ss[f"A{r}"].fill = PatternFill(start_color="3d2e00", end_color="3d2e00", fill_type="solid")
                ss[f"A{r}"].font = Font(name="Calibri", size=11, bold=True, color="D29922")
                ss[f"B{r}"].fill = PatternFill(start_color="3d2e00", end_color="3d2e00", fill_type="solid")
                ss[f"B{r}"].font = Font(name="Calibri", size=11, bold=True, color="D29922")

        ss.column_dimensions["A"].width = 32
        ss.column_dimensions["B"].width = 14

        # Detail table
        detail_row = len(stats) + 5
        ss[f"A{detail_row}"] = "Детали по штрихкодам"
        ss[f"A{detail_row}"].font = title_font

        detail_row += 1
        for col, title in [("A","Штрихкод"), ("B","Кол-во"), ("C","Размер"), ("D","Статус"), ("E","Брак")]:
            c = ss[f"{col}{detail_row}"]
            c.value = title
            c.font = hdr_font
            c.fill = hdr_fill
            c.alignment = hdr_align
            c.border = border

        for item in self.scan_list:
            detail_row += 1
            mismatch = item.get("mismatch", False)
            defect = item.get("defect", "")
            ss[f"A{detail_row}"] = item["barcode"]
            ss[f"B{detail_row}"] = item["qty"]
            ss[f"C{detail_row}"] = item["size"] or "—"
            if defect:
                ss[f"D{detail_row}"] = "🔧 Брак"
                ss[f"E{detail_row}"] = defect
            elif mismatch:
                ss[f"D{detail_row}"] = "⚠ Несовпадение"
            else:
                ss[f"D{detail_row}"] = "✓ OK"
            for col in range(1, 6):
                c = ss.cell(row=detail_row, column=col)
                c.alignment = cell_align
                c.border = border
                if defect:
                    c.fill = PatternFill(start_color="3d2e00", end_color="3d2e00", fill_type="solid")
                    if col == 5:
                        c.fill = defect_fill
                        c.font = defect_font
                    else:
                        c.font = Font(name="Calibri", size=11, color="d29922")
                elif mismatch:
                    c.fill = PatternFill(start_color="3d1214", end_color="3d1214", fill_type="solid")
                    if col == 4:
                        c.fill = red_fill
                        c.font = red_font
                    else:
                        c.font = Font(name="Calibri", size=11, color="FB5149")
                else:
                    if col == 4:
                        c.fill = PatternFill(start_color="12261e", end_color="12261e", fill_type="solid")
                        c.font = green_font

        ss.column_dimensions["C"].width = 10
        ss.column_dimensions["D"].width = 16

        # ── Sheet 3: Сравнение (если есть импорт) ──
        if self.imported_data:
            cs = wb.create_sheet("Сравнение")

            # Build lookup: current scans by barcode (non-mismatch)
            current_by_bc = {}
            for item in self.scan_list:
                bc = item["barcode"]
                if not item.get("mismatch", False):
                    current_by_bc[bc] = current_by_bc.get(bc, 0) + item["qty"]

            # Build lookup: old data by barcode
            old_by_bc = {}
            for item in self.imported_data:
                bc = item["barcode"]
                old_by_bc[bc] = old_by_bc.get(bc, 0) + item["qty"]

            all_barcodes = sorted(set(list(old_by_bc.keys()) + list(current_by_bc.keys())))

            # Title
            cs.merge_cells("A1:F1")
            cs["A1"].value = "Сравнение: старый файл vs текущее сканирование"
            cs["A1"].font = title_font
            cs["A1"].alignment = Alignment(horizontal="center")

            # Headers
            comp_headers = [("A","Штрихкод",20), ("B","Было (кол-во)",14), ("C","Стало (кол-во)",14),
                            ("D","Разница",12), ("E","Статус",18), ("F","Размер",10), ("G","Брак",22)]
            for col, title, w in comp_headers:
                c = cs[f"{col}3"]
                c.value = title
                c.font = hdr_font
                c.fill = hdr_fill
                c.alignment = hdr_align
                c.border = border
                cs.column_dimensions[col].width = w

            matched_count = 0
            missing_count = 0
            extra_count = 0
            diff_count = 0
            defect_count = 0

            r = 4
            for bc in all_barcodes:
                old_qty = old_by_bc.get(bc, 0)
                new_qty = current_by_bc.get(bc, 0)
                # Check if this barcode has any defect entries
                defect_reasons = []
                for item in self.scan_list:
                    if item["barcode"] == bc and item.get("defect"):
                        defect_reasons.append(item["defect"])

                if old_qty > 0 and new_qty > 0:
                    diff = new_qty - old_qty
                    if diff == 0:
                        status = "✓ Совпадение"
                        sfill = PatternFill(start_color="12261e", end_color="12261e", fill_type="solid")
                        sfont = green_font
                        matched_count += 1
                    else:
                        status = f"⚠ Разница {diff:+d}"
                        sfill = PatternFill(start_color="3d2e00", end_color="3d2e00", fill_type="solid")
                        sfont = Font(name="Calibri", size=11, bold=True, color="f0c000")
                        diff_count += 1
                elif old_qty > 0 and new_qty == 0:
                    status = "✗ Потеряно"
                    sfill = PatternFill(start_color="3d1214", end_color="3d1214", fill_type="solid")
                    sfont = red_font
                    missing_count += 1
                    diff = -old_qty
                else:
                    status = "＋ Лишний"
                    sfill = PatternFill(start_color="0d2d4a", end_color="0d2d4a", fill_type="solid")
                    sfont = Font(name="Calibri", size=11, bold=True, color="58a6ff")
                    extra_count += 1
                    diff = new_qty

                cs[f"A{r}"] = bc
                cs[f"B{r}"] = old_qty if old_qty else "—"
                cs[f"C{r}"] = new_qty if new_qty else "—"
                cs[f"D{r}"] = diff if old_qty and new_qty else ("+" + str(new_qty) if new_qty else "")
                cs[f"E{r}"] = status
                # Get size from current or imported
                size = ""
                for item in self.scan_list:
                    if item["barcode"] == bc:
                        size = item.get("size", "")
                        break
                if not size:
                    for item in self.imported_data:
                        if item["barcode"] == bc:
                            size = item.get("size", "")
                            break
                cs[f"F{r}"] = size or "—"
                # Defect info
                if defect_reasons:
                    cs[f"G{r}"] = ", ".join(set(defect_reasons))
                    defect_count += 1

                for col in range(1, 8):
                    c = cs.cell(row=r, column=col)
                    c.alignment = cell_align
                    c.border = border
                cs[f"E{r}"].fill = sfill
                cs[f"E{r}"].font = sfont
                if defect_reasons:
                    cs[f"G{r}"].fill = defect_fill
                    cs[f"G{r}"].font = defect_font
                r += 1

            # Summary stats
            r += 1
            cs[f"A{r}"] = "Итого:"
            cs[f"A{r}"].font = Font(name="Calibri", size=12, bold=True)
            r += 1
            for label, val, color in [
                ("✓ Совпадение", matched_count, GREEN),
                ("⚠ Разница в количестве", diff_count, "#f0c000"),
                ("✗ Потеряно (было — нет)", missing_count, RED),
                ("＋ Лишнее (нет — появилось)", extra_count, "#58a6ff"),
                ("🔧 Брак", defect_count, "#d29922"),
            ]:
                cs[f"A{r}"] = label
                cs[f"A{r}"].font = Font(name="Calibri", size=11, bold=True, fg=color)
                cs[f"B{r}"] = val
                cs[f"B{r}"].font = Font(name="Calibri", size=11, bold=True)
                cs[f"B{r}"].alignment = cell_align
                r += 1

        wb.save(filepath)
        self.sbar.config(text=f"Excel: scan_{today}.xlsx", fg=GREEN)

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = ScannerApp()
    app.run()
