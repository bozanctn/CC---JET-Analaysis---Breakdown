# -*- coding: utf-8 -*-
"""
Breakdown Automation — GTTURKEY
--------------------------------
Rehber dosyasından General Information, Trial Balance ve Currency
verilerini alıp Breakdown.xlsm makrosuna yapıştırır ve çalıştırır.

Requirements: pip install pandas pywin32 openpyxl
"""
""" BREAKDOWN APP """
import os
import re
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd

# ── MACRO PATH ────────────────────────────────────────────────────────────────
def _resolve_breakdown_path() -> str:
    import configparser
    base = (os.path.dirname(sys.executable) if getattr(sys, "frozen", False)
            else os.path.dirname(os.path.abspath(__file__)))
    cfg_file = os.path.join(base, "jet_config.ini")
    if os.path.isfile(cfg_file):
        cfg = configparser.ConfigParser()
        cfg.read(cfg_file, encoding="utf-8")
        p = cfg.get("paths", "breakdown_path", fallback="").strip()
        if p:
            candidate = p if os.path.isabs(p) else os.path.join(base, p)
            if os.path.isfile(candidate):
                return candidate
    for candidate in [
        r"C:\Users\Ozan.Cetin\Desktop\BD V5.1.2.xlsm",
        os.path.join(os.path.expanduser("~"), "Desktop", "BD V5.1.2.xlsm"),
        os.path.join(os.path.expanduser("~"), "Desktop", "BD V5.1.xlsm"),
        os.path.join(base, "Breakdown.xlsm"),
    ]:
        if os.path.isfile(candidate):
            return candidate
    return r"C:\Users\Ozan.Cetin\Desktop\BD V5.1.2.xlsm"

BREAKDOWN_PATH = _resolve_breakdown_path()

# ── UI COLORS & FONTS ─────────────────────────────────────────────────────────
BG        = "#f5f2fb"
PANEL_BG  = "#ffffff"
ACCENT    = "#5b0089"
ACCENT2   = "#7c3aad"
LIGHT_ACC = "#f3eeff"
BORDER    = "#e8e0f5"
TEXT      = "#18182e"
SUBTEXT   = "#8888a0"
GREEN     = "#1a7a4a"
RED       = "#c0392b"

FONT_TITLE = ("Segoe UI", 15, "bold")
FONT_HEAD  = ("Segoe UI", 10, "bold")
FONT_BODY  = ("Segoe UI", 10)
FONT_SMALL = ("Segoe UI", 9)

# ── FILENAME HELPERS ──────────────────────────────────────────────────────────
_FILE_LABELS = re.compile(
    r'\b(rehber|muavin|mizan|gl|yevmiye|general\s*ledger|muhasebe|journal|defteri|entries)\b',
    re.IGNORECASE
)

def _extract_from_filename(fname: str):
    """Dosya adından firma adı ve dönemi çıkarır. (company_str, period_str) döndürür; bulunamazsa ""."""
    stem = re.sub(r'\.[^.]+$', '', fname).strip()
    date_str = ""
    cut_pos = len(stem)

    m = re.search(r'\b(\d{1,2})\.(\d{1,2})\.(\d{4})\b', stem)
    if m:
        date_str = f"{m.group(1).zfill(2)}/{m.group(2).zfill(2)}/{m.group(3)}"
        cut_pos = m.start()

    if not date_str:
        m = re.search(r'\b(\d{4})-(\d{2})-(\d{2})\b', stem)
        if m:
            date_str = f"{m.group(3)}/{m.group(2)}/{m.group(1)}"
            cut_pos = m.start()

    if not date_str:
        m = re.search(r'\b(\d{4})\.(\d{2})\.(\d{2})\b', stem)
        if m:
            date_str = f"{m.group(3)}/{m.group(2)}/{m.group(1)}"
            cut_pos = m.start()

    if not date_str:
        m = re.search(r'\b(19\d{2}|20\d{2})\b', stem)
        if m:
            date_str = f"31/12/{m.group(1)}"
            cut_pos = m.start()

    company = _FILE_LABELS.sub('', stem[:cut_pos])
    company = re.sub(r'[\s_\-]+', ' ', company).strip(' _-')
    return company, date_str

# ── CARD HELPER ───────────────────────────────────────────────────────────────
def card(parent, title: str) -> tk.Frame:
    wrap = tk.Frame(parent, bg=BORDER)
    wrap.pack(fill="x", padx=16, pady=5)
    inner = tk.Frame(wrap, bg=PANEL_BG)
    inner.pack(fill="both", padx=1, pady=1)
    hdr = tk.Frame(inner, bg=PANEL_BG)
    hdr.pack(fill="x")
    tk.Frame(hdr, bg=ACCENT, width=4).pack(side="left", fill="y")
    tk.Label(hdr, text=f"  {title}", font=FONT_HEAD, bg=PANEL_BG,
             fg=TEXT, pady=11).pack(side="left")
    tk.Frame(inner, bg=BORDER, height=1).pack(fill="x")
    content = tk.Frame(inner, bg=PANEL_BG, padx=16, pady=12)
    content.pack(fill="x")
    return content

def _entry_row(parent, label, var=None, readonly=False, width=44):
    row = tk.Frame(parent, bg=PANEL_BG)
    row.pack(fill="x", pady=3)
    tk.Label(row, text=label, font=FONT_BODY, bg=PANEL_BG,
             fg=TEXT, width=22, anchor="w").pack(side="left")
    if var is None:
        var = tk.StringVar()
    state = "readonly" if readonly else "normal"
    bg = LIGHT_ACC if readonly else BG
    e = tk.Entry(row, textvariable=var, font=FONT_BODY, relief="flat",
                 bg=bg, highlightbackground=BORDER, highlightthickness=1,
                 width=width, state=state)
    e.pack(side="left", ipady=4)
    return var, row

def _dropdown_row(parent, label, var, values=(), width=43):
    row = tk.Frame(parent, bg=PANEL_BG)
    row.pack(fill="x", pady=3)
    tk.Label(row, text=label, font=FONT_BODY, bg=PANEL_BG,
             fg=TEXT, width=22, anchor="w").pack(side="left")
    cb = ttk.Combobox(row, textvariable=var, values=values,
                      width=width, state="readonly", font=FONT_BODY)
    cb.pack(side="left")
    return cb

# ── ANA UYGULAMA ──────────────────────────────────────────────────────────────
class BreakdownApp:

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Breakdown Aracı — GTTURKEY")
        self.root.geometry("780x720")
        self.root.minsize(700, 600)
        self.root.configure(bg=BG)

        # Rehber dosya
        self.rehber_path   = tk.StringVar()
        self.rehber_sheets = []
        self.tb_sheets     = []

        # Sheet seçimleri
        self.tb_x_var = tk.StringVar()
        self.tb_y_var = tk.StringVar()
        self.tb_z_var = tk.StringVar()

        for v in (self.tb_x_var, self.tb_y_var, self.tb_z_var):
            v.trace_add("write", lambda *_: self._update_tb_dropdowns())

        # General Information (rehberden okunur, önizleme)
        self.gi_client    = tk.StringVar()
        self.gi_term      = tk.StringVar()   # N10: Interim / Year-end
        self.gi_period_x  = tk.StringVar()   # N12
        self.gi_period_y  = tk.StringVar()   # N14
        self.gi_period_z  = tk.StringVar()   # N16
        self.gi_mat       = tk.StringVar()   # N18
        self.gi_preparer  = tk.StringVar()   # N20

        self.status_var = tk.StringVar(value="Hazır — rehber dosyayı yükleyin.")

        self._build_ui()

    # ── UI ────────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # Header
        header = tk.Frame(self.root, bg=ACCENT, height=54)
        header.pack(fill="x")
        header.pack_propagate(False)
        left = tk.Frame(header, bg=ACCENT)
        left.pack(side="left", fill="y", padx=24)
        tk.Label(left, text="Breakdown Aracı", font=FONT_TITLE,
                 bg=ACCENT, fg="white").pack(side="left")
        tk.Label(left, text="  ·  Denetim", font=("Segoe UI", 10),
                 bg=ACCENT, fg="#c8a8f0").pack(side="left")

        right = tk.Frame(header, bg=ACCENT)
        right.pack(side="right", fill="y", padx=20)

        # Kaydırılabilir gövde
        outer = tk.Frame(self.root, bg=BG)
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        self.body = tk.Frame(canvas, bg=BG)
        win_id = canvas.create_window((0, 0), window=self.body, anchor="nw")
        self.body.bind("<Configure>",
                       lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
                    lambda e: canvas.itemconfig(win_id, width=e.width))
        canvas.bind_all("<MouseWheel>",
                        lambda e: canvas.yview_scroll(-1 * (e.delta // 120), "units"))

        self._build_rehber_section()
        self._build_preview_section()
        self._build_tb_section()
        self._build_run_section()

    # 1 · Rehber Dosya ────────────────────────────────────────────────────────

    def _build_rehber_section(self):
        f = card(self.body, "1 · Rehber Dosyası")

        row = tk.Frame(f, bg=PANEL_BG)
        row.pack(fill="x", pady=2)
        tk.Label(row, text="Rehber Dosya:", font=FONT_BODY, bg=PANEL_BG,
                 fg=TEXT, width=22, anchor="w").pack(side="left")
        tk.Entry(row, textvariable=self.rehber_path, font=FONT_BODY, relief="flat",
                 bg=BG, highlightbackground=BORDER, highlightthickness=1,
                 width=40).pack(side="left", ipady=4)
        tk.Button(row, text="Gözat", font=FONT_BODY, bg=ACCENT, fg="white",
                  relief="flat", cursor="hand2",
                  command=self._browse_rehber).pack(side="left", padx=(8, 0),
                                                    ipady=2, ipadx=10)
        tk.Button(row, text="⬇  To Do List İndir", font=FONT_BODY, bg="#7c3aad", fg="white",
                  relief="flat", cursor="hand2",
                  command=self._download_todo_list).pack(side="left", padx=(8, 0),
                                                         ipady=2, ipadx=10)

        self.rehber_status = tk.Label(f, text="", font=FONT_SMALL,
                                      bg=PANEL_BG, fg=GREEN)
        self.rehber_status.pack(anchor="w", pady=(4, 0))

    def _download_todo_list(self):
        import shutil
        base = (os.path.dirname(sys.executable) if getattr(sys, "frozen", False)
                else os.path.dirname(os.path.abspath(__file__)))
        desktop = os.path.join(os.path.expanduser("~"), "Desktop")

        template_name = "Breakdown To Do List.xlsx"
        src = None
        for candidate in [
            os.path.join(base, template_name),
            os.path.join(desktop, template_name),
        ]:
            if os.path.isfile(candidate):
                src = candidate
                break

        if not src:
            messagebox.showerror(
                "Şablon Bulunamadı",
                f"'{template_name}' şablon dosyası bulunamadı.\n\n"
                f"Lütfen dosyayı şu konuma koyun:\n{os.path.join(base, template_name)}")
            return

        dst = filedialog.asksaveasfilename(
            title="To Do List'i Kaydet",
            initialdir=desktop,
            initialfile=template_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx")])
        if not dst:
            return

        try:
            shutil.copy2(src, dst)
            messagebox.showinfo("Kaydedildi", f"Dosya kaydedildi:\n{dst}")
        except Exception as e:
            messagebox.showerror("Hata", f"Dosya kopyalanamadı:\n{e}")

    def _browse_rehber(self):
        path = filedialog.askopenfilename(
            title="Rehber Dosyasını Seçin",
            filetypes=[("Excel Dosyaları", "*.xlsx *.xls *.xlsm")])
        if not path:
            return
        self.rehber_path.set(path)
        try:
            xl = pd.ExcelFile(path)
            self.rehber_sheets = xl.sheet_names

            _EXCLUDE = ["general", "information", "mapping", "currency"]
            self.tb_sheets = [s for s in self.rehber_sheets
                              if not any(kw in s.lower() for kw in _EXCLUDE)]

            # Sheet dropdown'larını güncelle
            for cb in [self.tb_x_cb, self.tb_y_cb, self.tb_z_cb]:
                cb["values"] = self.tb_sheets

            self.tb_x_var.set("Seçiniz")
            self.tb_y_var.set("Seçiniz")
            self.tb_z_var.set("Seçiniz")

            # General Information oku
            self._read_general_info(path)

            # GI boş kaldıysa dosya adından fallback
            company_guess, period_guess = _extract_from_filename(os.path.basename(path))
            if company_guess and not self.gi_client.get().strip():
                self.gi_client.set(company_guess)
            if period_guess and not self.gi_period_x.get().strip():
                self.gi_period_x.set(period_guess)

            self.rehber_status.config(
                text=f"✓ {len(self.rehber_sheets)} sheet bulundu", fg=GREEN)
        except Exception as e:
            self.rehber_status.config(text=f"Hata: {e}", fg=RED)

    def _read_general_info(self, path):
        try:
            gi_sheet = self._find_sheet("general information")
            df = pd.read_excel(path, sheet_name=gi_sheet,
                               header=None, usecols="N", nrows=21)
            def _get(row):
                try:
                    val = df.iloc[row, 0]
                    if pd.isna(val):
                        return ""
                    if hasattr(val, "strftime"):
                        return val.strftime("%d.%m.%Y")
                    return str(val).strip()
                except Exception:
                    return ""

            self.gi_client.set(_get(7))   # N8  → index 7
            self.gi_term.set(_get(9))     # N10 → index 9
            self.gi_period_x.set(_get(11))# N12 → index 11
            self.gi_period_y.set(_get(13))# N14 → index 13
            self.gi_period_z.set(_get(15))# N16 → index 15
            mat_val = _get(17)
            self.gi_mat.set(mat_val if mat_val else "0")   # N18 → boşsa 0
            self.gi_preparer.set(_get(19))# N20 → index 19

            self._apply_term_visibility()

        except Exception as e:
            messagebox.showwarning("General Information",
                                   f"General Information okunamadı:\n{e}")

    def _apply_term_visibility(self):
        if "interim" in self.gi_term.get().lower():
            self.gi_period_z_row.pack(fill="x", pady=3, after=self._gi_n14_row)
            self.tb_z_row.pack(fill="x", pady=3)
        else:
            self.gi_period_z_row.pack_forget()
            self.tb_z_row.pack_forget()

    # 2 · General Information ─────────────────────────────────────────────────

    def _build_preview_section(self):
        f = card(self.body, "2 · General Information")

        tk.Label(f, text="Rehberden otomatik okunur; gerekirse düzenleyebilirsiniz.",
                 font=FONT_SMALL, bg=PANEL_BG, fg=SUBTEXT).pack(anchor="w", pady=(0, 6))

        _entry_row(f, "Client Name:",    self.gi_client)
        _entry_row(f, "Audit Term:",     self.gi_term)
        _entry_row(f, "Current Period:", self.gi_period_x)
        _, self._gi_n14_row = _entry_row(f, "Prev. Year End:", self.gi_period_y)

        # N16 — sadece Interim'de görünür, başlangıçta gizli
        self.gi_period_z_row = tk.Frame(f, bg=PANEL_BG)
        tk.Label(self.gi_period_z_row, text="Prev. Interim:", font=FONT_BODY,
                 bg=PANEL_BG, fg=TEXT, width=22, anchor="w").pack(side="left")
        tk.Entry(self.gi_period_z_row, textvariable=self.gi_period_z, font=FONT_BODY,
                 relief="flat", bg=BG, highlightbackground=BORDER,
                 highlightthickness=1, width=44).pack(side="left", ipady=4)

        _entry_row(f, "Materiality:",    self.gi_mat)
        _entry_row(f, "Prepared By:",    self.gi_preparer)

        # Audit Term elle değiştirilirse Interim satırlarını güncelle
        self.gi_term.trace_add("write", lambda *_: self._apply_term_visibility())

    # 3 · Trial Balance Sheet Seçimi ──────────────────────────────────────────

    def _build_tb_section(self):
        f = card(self.body, "3 · Trial Balance Sheet Seçimi")

        tk.Label(f, text="Rehber dosyasındaki hangi sheet hangi Trial Balance'a karşılık geliyor?",
                 font=FONT_SMALL, bg=PANEL_BG, fg=SUBTEXT).pack(anchor="w", pady=(0, 8))

        self.tb_x_cb = _dropdown_row(f, "Current Period  →", self.tb_x_var)
        self.tb_y_cb = _dropdown_row(f, "Previous Year End  →", self.tb_y_var)

        # TB Z satırı — sadece Interim'de gösterilir
        self.tb_z_row = tk.Frame(f, bg=PANEL_BG)
        tk.Label(self.tb_z_row, text="Previous Period  →", font=FONT_BODY,
                 bg=PANEL_BG, fg=TEXT, width=22, anchor="w").pack(side="left")
        self.tb_z_cb = ttk.Combobox(self.tb_z_row, textvariable=self.tb_z_var,
                                    width=43, state="readonly", font=FONT_BODY)
        self.tb_z_cb.pack(side="left")
        # Başlangıçta gizli

    # 4 · Çalıştır ────────────────────────────────────────────────────────────

    def _build_run_section(self):
        self._run_frame = tk.Frame(self.body, bg=BG)
        self._run_frame.pack(fill="x", padx=16, pady=12)

        self.run_btn = tk.Button(
            self._run_frame, text="▶  Breakdown Çalıştır",
            font=FONT_HEAD, bg=ACCENT, fg="white", relief="flat",
            cursor="hand2", pady=10,
            command=self._on_run)
        self.run_btn.pack(fill="x")

        self.status_label = tk.Label(
            self._run_frame, textvariable=self.status_var,
            font=FONT_SMALL, bg=BG, fg=SUBTEXT)
        self.status_label.pack(pady=(8, 20))

    # ── SHEET BULUCU ──────────────────────────────────────────────────────────

    def _find_sheet(self, keyword: str, fallback: str = None) -> str:
        """Sheet listesinde keyword'ü (büyük/küçük harf duyarsız) içeren ilk adı döndürür."""
        kw = keyword.lower()
        for s in self.rehber_sheets:
            if kw in s.lower():
                return s
        return fallback or keyword

    def _update_tb_dropdowns(self):
        if not self.tb_sheets:
            return
        x, y, z = self.tb_x_var.get(), self.tb_y_var.get(), self.tb_z_var.get()
        self.tb_x_cb["values"] = [s for s in self.tb_sheets if s not in (y, z)]
        self.tb_y_cb["values"] = [s for s in self.tb_sheets if s not in (x, z)]
        self.tb_z_cb["values"] = [s for s in self.tb_sheets if s not in (x, y)]

    # ── TB SHEET POST-PROCESSING ──────────────────────────────────────────────

    @staticmethod
    def _postprocess_tb_sheet(excel, ws):
        """
        Paste sonrası TB sheet işleme:
        · Formüller zaten Paste=12 ile kırılmış (değer olarak geldi).
        · Boş sütunlar varsa doldurulur:
            left1, left3, len  → E sütunundan hesaplanır
            borç               → bakiye < 0 ise abs(bakiye), değilse 0
            alacak             → bakiye > 0 ise bakiye, değilse 0
            döviz borç/alacak/bakiye → boşsa borç/alacak/bakiye'den kopyalanır
        """
        import re

        # ── Son satır ────────────────────────────────────────────────────────
        last_row = ws.Cells(ws.Rows.Count, 5).End(-4162).Row   # xlUp
        if last_row < 2:
            return

        # ── Header → sütun numarası haritası ─────────────────────────────────
        def _norm(s):
            s = str(s).lower().strip()
            for a, b in [("ö","o"),("ç","c"),("ı","i"),("ş","s"),("ğ","g"),("ü","u")]:
                s = s.replace(a, b)
            return re.sub(r"\s+", " ", s)

        last_used_col = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
        headers = {}
        for c in range(1, last_used_col + 1):
            v = ws.Cells(1, c).Value
            if v is not None:
                headers[_norm(v)] = c

        def _col(*variants):
            for v in variants:
                k = _norm(v)
                if k in headers:
                    return headers[k]
            return None

        # ── Sütun boş mu? ─────────────────────────────────────────────────────
        def _empty(col_num):
            if col_num is None:
                return True
            rng = ws.Range(ws.Cells(2, col_num), ws.Cells(last_row, col_num))
            return excel.WorksheetFunction.CountA(rng) == 0

        # ── Sütun değerlerini oku → Python list ───────────────────────────────
        def _read(col_num):
            rng = ws.Range(ws.Cells(2, col_num), ws.Cells(last_row, col_num))
            raw = rng.Value
            if last_row == 2:           # tek hücre → scalar
                return [raw]
            return [row[0] for row in raw]

        # ── Sütuna değer yaz ─────────────────────────────────────────────────
        def _write(col_num, values):
            if len(values) == 1:
                ws.Cells(2, col_num).Value = values[0]
            else:
                ws.Range(ws.Cells(2, col_num),
                         ws.Cells(last_row, col_num)).Value = [[v] for v in values]

        # ── Sütunları bul ────────────────────────────────────────────────────
        col_e        = 5   # hesap kodu her zaman E'de
        col_left1    = _col("left1",  "left 1")
        col_left3    = _col("left3",  "left 3")
        col_len      = _col("len")
        col_borc     = _col("borç",    "borc",    "tl borç",   "tl borc")
        col_alacak   = _col("alacak",            "tl alacak")
        col_bakiye   = _col("bakiye",            "tl bakiye")
        col_dv_borc  = _col("döviz borç",   "doviz borc",   "döviz borc",   "doviz borç")
        col_dv_al    = _col("döviz alacak", "doviz alacak")
        col_dv_bak   = _col("döviz bakiye", "doviz bakiye")

        # ── E sütununu oku (left1 / left3 / len için) ─────────────────────────
        need_e = (col_left1 and _empty(col_left1) or
                  col_left3 and _empty(col_left3) or
                  col_len   and _empty(col_len))
        if need_e:
            e_vals = [str(v).strip() if v is not None else "" for v in _read(col_e)]

            if col_left1 and _empty(col_left1):
                _write(col_left1, [v[:1] for v in e_vals])

            if col_left3 and _empty(col_left3):
                _write(col_left3, [v[:3] for v in e_vals])

            if col_len and _empty(col_len):
                _write(col_len, [len(v) for v in e_vals])

        # ── Borç / Alacak (bakiye'den) ────────────────────────────────────────
        need_ba = col_bakiye and (_empty(col_borc) or _empty(col_alacak))
        if need_ba:
            bak_vals = [v if isinstance(v, (int, float)) else 0
                        for v in _read(col_bakiye)]

            if _empty(col_borc):
                _write(col_borc,   [b      if b > 0 else 0 for b in bak_vals])

            if _empty(col_alacak):
                _write(col_alacak, [abs(b) if b < 0 else 0 for b in bak_vals])

        # ── Döviz sütunları (boşsa TL sütunundan kopyala) ─────────────────────
        if _empty(col_dv_borc)  and col_borc:
            _write(col_dv_borc,  _read(col_borc))

        if _empty(col_dv_al)    and col_alacak:
            _write(col_dv_al,    _read(col_alacak))

        if _empty(col_dv_bak)   and col_bakiye:
            _write(col_dv_bak,   _read(col_bakiye))

    # ── DOĞRULAMA ─────────────────────────────────────────────────────────────

    def _validate(self):
        if not self.rehber_path.get():
            return "Lütfen bir rehber dosyası seçin."
        if not os.path.isfile(self.rehber_path.get()):
            return "Seçilen rehber dosyası bulunamadı."
        _ph = {"", "— seçin —", "Seçiniz"}
        if self.tb_x_var.get() in _ph:
            return "Lütfen Current Period için sheet seçiniz."
        if self.tb_y_var.get() in _ph:
            return "Lütfen Previous Year End için sheet seçiniz."
        is_interim = "interim" in self.gi_term.get().lower()
        if is_interim and self.tb_z_var.get() in _ph:
            return "Lütfen Previous Period (Interim) için sheet seçiniz."
        if not os.path.isfile(BREAKDOWN_PATH):
            return (f"Breakdown makro dosyası bulunamadı:\n{BREAKDOWN_PATH}\n\n"
                    "Lütfen jet_config.ini dosyasını kontrol edin.")
        return None

    # ── ÇALIŞTIR ──────────────────────────────────────────────────────────────

    def _on_run(self):
        err = self._validate()
        if err:
            messagebox.showerror("Çalıştırılamıyor", err)
            return
        self.run_btn.config(state="disabled")
        self._set_status("Başlatılıyor...", None)
        threading.Thread(target=self._execute, daemon=True).start()

    def _set_status(self, msg, ok=None):
        self.status_var.set(msg)
        color = GREEN if ok is True else RED if ok is False else SUBTEXT
        self.status_label.config(fg=color)

    def _execute(self):
        import shutil, tempfile
        import win32com.client as win32

        rehber   = self.rehber_path.get()
        tb_x     = self.tb_x_var.get()
        tb_y     = self.tb_y_var.get()
        tb_z     = self.tb_z_var.get()
        is_interim = "interim" in self.gi_term.get().lower()

        _tmp_dir   = tempfile.mkdtemp(prefix="BD_")
        work_macro = os.path.join(_tmp_dir, os.path.basename(BREAKDOWN_PATH))
        shutil.copy2(BREAKDOWN_PATH, work_macro)

        excel = None
        try:
            excel = win32.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False

            # ── Dosyaları aç ─────────────────────────────────────────────────
            self._set_status("Dosyalar açılıyor...")
            rehber_wb = excel.Workbooks.Open(rehber)
            macro_wb  = excel.Workbooks.Open(work_macro)

            # ── General Information kopyala ───────────────────────────────────
            self._set_status("General Information aktarılıyor...")
            gi_sheet_name = self._find_sheet("general information")
            src_gi  = rehber_wb.Sheets(gi_sheet_name)
            dst_gi  = macro_wb.Sheets("General Information")
            for cell in ["N8", "N10", "N12", "N14", "N16", "N18", "N20"]:
                dst_gi.Range(cell).Value = src_gi.Range(cell).Value

            # ── Currency kopyala ──────────────────────────────────────────────
            # (Şimdilik devre dışı — BD'deki orijinal Currency sheet kullanılır)
            # self._set_status("Currency tablosu aktarılıyor...")
            # src_cur = rehber_wb.Sheets("Currency")
            # dst_cur = macro_wb.Sheets("Currency")
            # dst_cur.Cells.Clear()
            # src_cur.UsedRange.Copy()
            # dst_cur.Cells(1, 1).PasteSpecial(Paste=12)  # xlPasteValuesAndNumberFormats
            # excel.CutCopyMode = False

            # ── Trial Balance'ları kopyala ────────────────────────────────────
            tb_map = [("Trial Balance X", tb_x),
                      ("Trial Balance Y", tb_y)]
            if is_interim:
                tb_map.append(("Trial Balance Z", tb_z))

            for dst_name, src_name in tb_map:
                self._set_status(f"{dst_name} aktarılıyor...")
                src_sheet = rehber_wb.Sheets(src_name)
                dst_sheet = macro_wb.Sheets(dst_name)
                dst_sheet.Cells.Clear()
                src_sheet.UsedRange.Copy()
                dst_sheet.Cells(1, 1).PasteSpecial(Paste=12)   # değer+format, formülsüz
                excel.CutCopyMode = False
                self._set_status(f"{dst_name} hesaplanıyor...")
                self._postprocess_tb_sheet(excel, dst_sheet)

            rehber_wb.Close(SaveChanges=False)

            # ── Makroyu arka planda çalıştır ──────────────────────────────────
            self._set_status("Makro çalıştırılıyor...")
            macro_wb.Activate()

            import threading, win32gui
            _stop_dismiss = threading.Event()
            _vba_error = threading.Event()
            def _dismiss_loop():
                _VBA_TITLES = ("Microsoft Visual Basic", "Visual Basic")
                def _cb(hwnd, _):
                    try:
                        title = win32gui.GetWindowText(hwnd)
                        if win32gui.GetClassName(hwnd) == "#32770" and any(t in title for t in _VBA_TITLES):
                            _vba_error.set()
                            _stop_dismiss.set()
                            os.system("taskkill /f /im excel.exe")
                    except: pass
                    return True
                while not _stop_dismiss.is_set():
                    try: win32gui.EnumWindows(_cb, None)
                    except: pass
                    _stop_dismiss.wait(1.0)
            threading.Thread(target=_dismiss_loop, daemon=True).start()

            try:
                excel.Run("Breakdown")
            except Exception:
                pass   # GetSaveAsFilename/MsgBox görünmez Excel'de beklenen hata
            finally:
                _stop_dismiss.set()

            if _vba_error.is_set():
                self._set_status("Breakdown sırasında hata oluştu.", False)
                self.root.after(0, lambda: messagebox.showerror(
                    "Breakdown Hatası",
                    "Breakdown sırasında bir hata oluştu.\nLütfen yöneticiniz ile iletişime geçiniz."))
            else:
                self._set_status("Breakdown tamamlandı.", True)

        except Exception as e:
            self.root.after(0, lambda: messagebox.showerror("Hata", str(e)))
            self._set_status(f"Hata: {e}", False)
        finally:
            self.root.after(0, lambda: self.run_btn.config(state="normal"))
            try:
                if excel:
                    excel.DisplayAlerts = False
                    excel.Quit()
            except Exception:
                pass
            try:
                shutil.rmtree(_tmp_dir, ignore_errors=True)
            except Exception:
                pass


# ── ENTRY POINT ───────────────────────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    app = BreakdownApp(root)
    root.mainloop()