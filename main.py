import os
import sys
import csv
import threading
import subprocess
import traceback
from datetime import datetime
from pathlib import Path


def _resource_path(relative_path):
    try:
        base = sys._MEIPASS
    except Exception:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, relative_path)

import tkinter as tk
from tkinter import filedialog, messagebox
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from scraper import GoogleMapsScraper

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

_t = ctk.ThemeManager.theme
_t["CTkCheckBox"]["checkmark_color"] = ["#DCE4EE", "#8b949e"]
_t["DropdownMenu"]["fg_color"]       = ["gray90", "#161b22"]
_t["DropdownMenu"]["hover_color"]    = ["gray75", "#21262d"]

BG_PANEL   = "#161b22"
BG_SURFACE = "#21262d"
BG_INPUT   = "#2d333b"
BG_HOVER   = "#30363d"
FG_PRIMARY = "#e6edf3"
FG_MUTED   = "#8b949e"

FONT_MAIN  = ("Segoe UI", 12)
FONT_BOLD  = ("Segoe UI", 12, "bold")
FONT_MONO  = ("Consolas", 11)


def entry(parent, textvariable) -> ctk.CTkEntry:
    return ctk.CTkEntry(
        parent, textvariable=textvariable,
        fg_color=BG_INPUT, text_color=FG_PRIMARY,
        font=FONT_MAIN, corner_radius=4,
        border_width=1, border_color=BG_SURFACE,
    )


C_HEADER      = "21262D"
C_HEADER_DARK = "161B22"
C_BG_EVEN     = "F0F2F5"
C_BG_ODD      = "FFFFFF"
C_TEXT_DARK   = "1F2937"
C_TEXT_GRAY   = "6B7280"
C_LINK        = "2563EB"
C_GREEN       = "059669"
C_BORDER      = "E5E7EB"
C_BORDER_HDR  = "161B22"

# Varsayılan/export edilebilir alanlar (scraper.FIELD_DEFS ile uyumlu tutulur)
ALL_FIELDS = [
    "İsim", "Kategori", "Puan", "Yorum Sayısı", "Adres",
    "Telefon", "E-posta", "Website", "Google Maps URL",
    "Çalışma Saatleri", "Bugün Açık mı", "Fiyat Seviyesi",
    "İşletme Durumu", "Place Kimliği", "Plus Code",
    "Aranan Terim", "Aranan Konum",
]
DEFAULT_FIELDS = [
    "Telefon", "Adres", "E-posta", "Website",
]

COL_WIDTHS = {
    "İsim": 32, "Kategori": 18, "Puan": 8, "Yorum Sayısı": 13,
    "Adres": 44, "Telefon": 18, "Website": 34, "Google Maps URL": 24,
    "Çalışma Saatleri": 34, "Bugün Açık mı": 16, "Fiyat Seviyesi": 12,
    "İşletme Durumu": 22, "Place Kimliği": 28, "Plus Code": 18,
}


def _border(color=C_BORDER, style="thin") -> Border:
    s = Side(style=style, color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=hex_color)


class ExcelExporter:

    def export(self, data: list[dict], filepath: str,
               query: str = "", location: str = "", columns: list[str] | None = None,
               multi: bool = False) -> Path:
        cols = [c for c in (columns or ALL_FIELDS) if c in ALL_FIELDS] or list(ALL_FIELDS)
        wb = openpyxl.Workbook()
        self._build_results_sheet(wb.active, data, query, location, cols, multi)
        self._build_summary_sheet(wb, data, query, location)
        path = Path(filepath)
        wb.save(path)
        return path

    def _build_results_sheet(self, ws, data, query, location, columns: list[str],
                             multi: bool = False):
        ws.title = "Sonuçlar"
        ws.sheet_view.showGridLines = False

        n_cols = len(columns)

        ws.merge_cells(start_row=1, start_column=1,
                       end_row=1, end_column=n_cols)
        title_cell = ws.cell(row=1, column=1,
                             value="GMapsX - Sonuçlar")
        title_cell.font = Font(name="Segoe UI", bold=True, size=15,
                               color="FFFFFF")
        title_cell.fill = _fill(C_HEADER)
        title_cell.alignment = Alignment(horizontal="left", vertical="center",
                                         indent=2)
        ws.row_dimensions[1].height = 38

        split = max(1, n_cols // 2)
        ws.merge_cells(start_row=2, start_column=1,
                       end_row=2, end_column=split)
        meta = ws.cell(
            row=2, column=1,
            value=f"Arama: {query}   |   Konum: {location}   |   "
                  f"Tarih: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
        )
        meta.font = Font(name="Segoe UI", size=9, color=C_TEXT_GRAY)
        meta.fill = _fill(C_BG_EVEN)
        meta.alignment = Alignment(horizontal="left", vertical="center",
                                   indent=2)

        ws.merge_cells(start_row=2, start_column=split + 1,
                       end_row=2, end_column=n_cols)
        count_cell = ws.cell(row=2, column=split + 1,
                             value=f"Toplam  {len(data)}  kayıt")
        count_cell.font = Font(name="Segoe UI", bold=True, size=10,
                               color=C_HEADER_DARK)
        count_cell.fill = _fill(C_BG_EVEN)
        count_cell.alignment = Alignment(horizontal="right", vertical="center",
                                         indent=2)
        ws.row_dimensions[2].height = 22

        ws.row_dimensions[3].height = 6

        HDR_ROW = 4
        thin_hdr = Side(style="medium", color=C_HEADER_DARK)
        for col_idx, col_name in enumerate(columns, 1):
            cell = ws.cell(row=HDR_ROW, column=col_idx, value=col_name)
            cell.font = Font(name="Segoe UI", bold=True, size=9.5,
                             color="FFFFFF")
            cell.fill = _fill(C_HEADER)
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=False)
            cell.border = Border(
                top=thin_hdr, bottom=thin_hdr,
                left=Side(style="thin", color=C_HEADER_DARK),
                right=Side(style="thin", color=C_HEADER_DARK),
            )
        ws.row_dimensions[HDR_ROW].height = 28

        r_idx = HDR_ROW + 1
        current_group = None
        for record in data:
            group = None
            if multi:
                group = (
                    str(record.get("Aranan Terim", "")).strip(),
                    str(record.get("Aranan Konum", "")).strip(),
                )
                if group != current_group:
                    current_group = group
                    group_label = "  •  ".join(x for x in group if x) or "Genel"
                    ws.merge_cells(start_row=r_idx, start_column=1,
                                   end_row=r_idx, end_column=n_cols)
                    gc = ws.cell(row=r_idx, column=1, value=group_label)
                    gc.font = Font(name="Segoe UI", bold=True, size=10,
                                   color="FFFFFF")
                    gc.fill = _fill(C_HEADER_DARK)
                    gc.alignment = Alignment(horizontal="left", vertical="center",
                                             indent=2)
                    ws.row_dimensions[r_idx].height = 24
                    r_idx += 1

            even = (r_idx - HDR_ROW) % 2 == 0
            bg = C_BG_EVEN if even else C_BG_ODD
            b = _border(C_BORDER)

            for c_idx, col_name in enumerate(columns, 1):
                value = record.get(col_name, "")
                cell = ws.cell(row=r_idx, column=c_idx, value=value)
                cell.font = Font(name="Segoe UI", size=9, color=C_TEXT_DARK)
                cell.fill = _fill(bg)
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                cell.border = b

                if col_name == "Puan" and value:
                    cell.alignment = Alignment(horizontal="center",
                                               vertical="center")

                if col_name == "Yorum Sayısı" and value:
                    cell.alignment = Alignment(horizontal="right",
                                               vertical="center")

                if col_name == "Website" and value and str(value).startswith("http"):
                    cell.hyperlink = value
                    cell.font = Font(name="Segoe UI", size=9,
                                     color=C_LINK, underline="single")

                if col_name == "Google Maps URL" and value and str(value).startswith("http"):
                    cell.hyperlink = value
                    cell.value = "Haritada Gör"
                    cell.font = Font(name="Segoe UI", size=9,
                                     color=C_GREEN, underline="single")
                    cell.alignment = Alignment(horizontal="center",
                                               vertical="center")

            ws.row_dimensions[r_idx].height = 21
            r_idx += 1

        last_data_row = r_idx - 1

        for c_idx, col_name in enumerate(columns, 1):
            ws.column_dimensions[get_column_letter(c_idx)].width = (
                COL_WIDTHS.get(col_name, 18)
            )

        ws.freeze_panes = ws.cell(row=HDR_ROW + 1, column=1)

        if last_data_row >= HDR_ROW:
            last_col_letter = get_column_letter(n_cols)
            ws.auto_filter.ref = f"A{HDR_ROW}:{last_col_letter}{last_data_row}"

    def _build_summary_sheet(self, wb, data, query, location):
        ws = wb.create_sheet("Özet")
        ws.sheet_view.showGridLines = False

        ws.merge_cells("A1:C1")
        t = ws.cell(row=1, column=1, value="Arama Özeti")
        t.font = Font(name="Segoe UI", bold=True, size=14, color="FFFFFF")
        t.fill = _fill(C_HEADER)
        t.alignment = Alignment(horizontal="left", vertical="center", indent=2)
        ws.row_dimensions[1].height = 36

        rows = [
            ("Arama Terimi", query),
            ("Konum", location),
            ("Tarih", datetime.now().strftime("%d.%m.%Y %H:%M")),
            ("", ""),
            ("Toplam Kayıt", len(data)),
            ("Telefonu Olanlar", sum(1 for d in data if d.get("Telefon"))),
            ("Websitesi Olanlar", sum(1 for d in data if d.get("Website"))),
            ("Puanı Olanlar", sum(1 for d in data if d.get("Puan"))),
            ("Adresi Olanlar", sum(1 for d in data if d.get("Adres"))),
        ]

        cats: dict[str, int] = {}
        for d in data:
            cat = d.get("Kategori", "—") or "—"
            cats[cat] = cats.get(cat, 0) + 1

        for r_off, (label, value) in enumerate(rows, 2):
            if not label:
                ws.row_dimensions[r_off].height = 8
                continue

            lbl = ws.cell(row=r_off, column=1, value=label)
            lbl.font = Font(name="Segoe UI", size=10, color=C_TEXT_GRAY)
            lbl.alignment = Alignment(horizontal="left", vertical="center",
                                      indent=1)
            lbl.fill = _fill(C_BG_EVEN if r_off % 2 == 0 else "FFFFFF")

            val = ws.cell(row=r_off, column=2, value=value)
            val.font = Font(name="Segoe UI", bold=True, size=11,
                            color=C_HEADER_DARK)
            val.alignment = Alignment(horizontal="left", vertical="center",
                                      indent=1)
            val.fill = _fill(C_BG_EVEN if r_off % 2 == 0 else "FFFFFF")
            ws.row_dimensions[r_off].height = 22

        cat_start = len(rows) + 4
        ws.cell(row=cat_start, column=1,
                value="Kategori Dağılımı").font = Font(
            name="Segoe UI", bold=True, size=10, color="FFFFFF")
        ws.cell(row=cat_start, column=1).fill = _fill(C_HEADER)
        ws.cell(row=cat_start, column=2, value="Adet").font = Font(
            name="Segoe UI", bold=True, size=10, color="FFFFFF")
        ws.cell(row=cat_start, column=2).fill = _fill(C_HEADER)

        for i, (cat, cnt) in enumerate(
            sorted(cats.items(), key=lambda x: -x[1]), cat_start + 1
        ):
            bg = C_BG_EVEN if i % 2 == 0 else "FFFFFF"
            c1 = ws.cell(row=i, column=1, value=cat)
            c1.font = Font(name="Segoe UI", size=9)
            c1.fill = _fill(bg)
            c2 = ws.cell(row=i, column=2, value=cnt)
            c2.font = Font(name="Segoe UI", size=9, bold=True,
                           color=C_HEADER_DARK)
            c2.fill = _fill(bg)
            c2.alignment = Alignment(horizontal="center")

        ws.column_dimensions["A"].width = 28
        ws.column_dimensions["B"].width = 16
        ws.column_dimensions["C"].width = 12


class App(ctk.CTk):

    LANGUAGES = {
        "Türkçe (tr)": "tr",
        "English (en)": "en",
        "Deutsch (de)": "de",
        "Français (fr)": "fr",
        "Español (es)": "es",
        "Italiano (it)": "it",
        "Português (pt)": "pt",
        "Nederlands (nl)": "nl",
        "Русский (ru)": "ru",
        "العربية (ar)": "ar",
        "中文 (zh)": "zh",
        "日本語 (ja)": "ja",
        "한국어 (ko)": "ko",
        "हिन्दी (hi)": "hi",
        "Bahasa Indonesia (id)": "id",
        "ภาษาไทย (th)": "th",
        "Tiếng Việt (vi)": "vi",
        "Polski (pl)": "pl",
        "Svenska (sv)": "sv",
        "Norsk (no)": "no",
        "Dansk (da)": "da",
        "Suomi (fi)": "fi",
        "Čeština (cs)": "cs",
        "Română (ro)": "ro",
        "Magyar (hu)": "hu",
        "Ελληνικά (el)": "el",
        "עברית (he)": "he",
    }

    def __init__(self):
        super().__init__()
        self.title("GMapsX")
        self.geometry("600x700")
        self.minsize(600, 700)
        self.resizable(False, False)
        self._set_app_icon()

        self._data: list[dict] = []
        self._scraper: GoogleMapsScraper | None = None
        self._thread: threading.Thread | None = None
        self._running = False

        self._build_ui()

    def _set_app_icon(self):
        ico = _resource_path("maps.ico")
        png = _resource_path("maps.png")
        # Windows görev çubuğu/pencere ikonu için .ico; bazı ortamlarda PNG fallback.
        try:
            if os.path.exists(ico):
                self.iconbitmap(ico)
                self.iconbitmap(default=ico)
                self.after(200, lambda: os.path.exists(ico) and self.iconbitmap(ico))
        except Exception:
            pass
        try:
            if os.path.exists(png):
                img = tk.PhotoImage(file=png)
                self._icon_img = img  # GC olmasın
                self.wm_iconphoto(True, img)
        except Exception:
            pass

    def _selected_fields(self) -> list[str]:
        selected = [name for name in ALL_FIELDS if self._field_vars.get(name) and self._field_vars[name].get()]
        return selected or list(DEFAULT_FIELDS)

    def _split_multi(self, raw: str) -> list[str]:
        return [x.strip() for x in raw.replace("\n", ";").split(";") if x.strip()]

    def _multi_mode(self) -> bool:
        # Birden fazla konum veya işletme türü girildiyse çıktı gruplanır.
        return (len(self._split_multi(self._query_var.get())) > 1 or
                len(self._split_multi(self._loc_var.get())) > 1)

    def _sorted_data(self) -> list[dict]:
        # Çoklu aramada Aranan Terim -> Aranan Konum sırasıyla grupla.
        # Tek aramada kullanıcı geliş sırasını koru.
        if not self._multi_mode():
            return list(self._data)
        return sorted(
            self._data,
            key=lambda d: (
                str(d.get("Aranan Terim", "")).casefold(),
                str(d.get("Aranan Konum", "")).casefold(),
            ),
        )

    def _export_columns(self) -> list[str]:
        cols = self._selected_fields()
        if self._multi_mode():
            # Hangi terim/konumdan geldiği görünür olsun: iki sütunu zorla ekle.
            cols = [c for c in ALL_FIELDS
                    if c in cols or c in ("Aranan Terim", "Aranan Konum")]
        return cols

    def _default_file_name(self, ext: str) -> str:
        def slug(raw: str) -> str:
            parts = self._split_multi(raw)
            s = "-".join(parts) if parts else "arama"
            for ch in ("\\", "/", ":", "*", "?", '"', "<", ">", "|"):
                s = s.replace(ch, "")
            return s.replace(" ", "_")[:48]
        ts = datetime.now().strftime("%Y%m%d_%H%M")
        return f"{slug(self._query_var.get())}_{slug(self._loc_var.get())}_{ts}.{ext}"

    def _set_all_fields(self, value: bool):
        for var in self._field_vars.values():
            var.set(value)
        if not value:
            for name in DEFAULT_FIELDS:
                self._field_vars[name].set(True)
        self._refresh_columns()

    def _set_default_fields(self):
        for name, var in self._field_vars.items():
            var.set(name in DEFAULT_FIELDS)
        self._refresh_columns()

    def _refresh_columns(self):
        cols = self._selected_fields()
        if hasattr(self, "_tree"):
            self._tree["columns"] = cols
            for col in cols:
                self._tree.heading(col, text=col)
                self._tree.column(col, width=COL_WIDTHS.get(col, 120),
                                  minwidth=70, stretch=False)
        return cols
    def _build_ui(self):
        content = ctk.CTkFrame(self, fg_color="transparent")
        content.pack(fill="both", expand=True, padx=10, pady=(22, 8))

        left = ctk.CTkFrame(content, fg_color=BG_PANEL, width=280,
                            corner_radius=6)
        left.pack(side="left", fill="y")
        left.pack_propagate(False)
        self._build_form(left)

        right = ctk.CTkFrame(content, fg_color=BG_PANEL, width=260,
                             corner_radius=6)
        right.pack(side="right", fill="y")
        right.pack_propagate(False)
        self._build_buttons(right)

        self._build_statusbar()

    def _build_form(self, pnl):
        section = ctk.CTkFrame(pnl, fg_color="transparent")
        section.pack(fill="both", expand=True, padx=14, pady=(16, 0))

        sep = tk.Frame(section, bg="#1c2128", height=1)
        sep.pack(fill="x")

        ctk.CTkLabel(section, text="ARAMA VE AYARLAR",
                      text_color=FG_PRIMARY,
                      font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(4, 10))

        ctk.CTkLabel(section, text="İşletme türü / anahtar kelime",
                      text_color=FG_MUTED, font=FONT_MAIN).pack(anchor="w")
        self._query_var = tk.StringVar(value="restoran; yazılım")
        entry(section, self._query_var).pack(fill="x", pady=(2, 8))

        ctk.CTkLabel(section, text="Konum(lar)  (; ile ayır)",
                      text_color=FG_MUTED, font=FONT_MAIN).pack(anchor="w")
        self._loc_var = tk.StringVar(value="ataşehir; arnavutköy")
        entry(section, self._loc_var).pack(fill="x", pady=(2, 2))
        ctk.CTkLabel(section, text="Örn: Ataşehir; Arnavutköy",
                      text_color=FG_MUTED, font=("Segoe UI", 9)).pack(anchor="w", pady=(0, 8))

        ctk.CTkLabel(section, text="Maksimum sonuç",
                      text_color=FG_MUTED, font=FONT_MAIN).pack(anchor="w")
        row = ctk.CTkFrame(section, fg_color="transparent")
        row.pack(fill="x", pady=(2, 6))
        self._max_var = tk.IntVar(value=1000)
        self._max_lbl = ctk.CTkLabel(row, text="1000", text_color=FG_PRIMARY,
                                      font=FONT_BOLD, width=48)
        self._max_lbl.pack(side="right")
        ctk.CTkSlider(
            row, from_=1, to=100000, number_of_steps=99999,
            variable=self._max_var, orientation="horizontal",
            fg_color="#1c2128", progress_color=FG_MUTED,
            button_color=BG_HOVER, button_hover_color=BG_SURFACE,
            command=lambda v: self._max_lbl.configure(text=str(int(round(v))))
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkLabel(section, text="Eş zamanlı thread",
                      text_color=FG_MUTED, font=FONT_MAIN).pack(anchor="w")
        row2 = ctk.CTkFrame(section, fg_color="transparent")
        row2.pack(fill="x", pady=(2, 6))
        self._thread_var = tk.IntVar(value=10)
        self._thread_lbl = ctk.CTkLabel(row2, text="10", text_color=FG_PRIMARY,
                                         font=FONT_BOLD, width=30)
        self._thread_lbl.pack(side="right")
        ctk.CTkSlider(
            row2, from_=1, to=20, number_of_steps=19,
            variable=self._thread_var, orientation="horizontal",
            fg_color="#1c2128", progress_color=FG_MUTED,
            button_color=BG_HOVER, button_hover_color=BG_SURFACE,
            command=lambda v: self._thread_lbl.configure(text=str(int(round(v))))
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))

        ctk.CTkLabel(section, text="Arama dili",
                      text_color=FG_MUTED, font=FONT_MAIN).pack(anchor="w")
        self._lang_var = tk.StringVar(value="Türkçe (tr)")
        ctk.CTkComboBox(
            section, variable=self._lang_var, values=list(self.LANGUAGES.keys()),
            fg_color=BG_INPUT, button_color=BG_SURFACE,
            button_hover_color=BG_HOVER, dropdown_fg_color=BG_INPUT,
            dropdown_hover_color=BG_HOVER, dropdown_text_color=FG_PRIMARY,
            text_color=FG_PRIMARY, corner_radius=4,
        ).pack(fill="x", pady=(2, 8))

        self._headless_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            section, text="Arka planda çalıştır (headless)",
            variable=self._headless_var,
            fg_color=BG_INPUT, hover_color=BG_HOVER,
            text_color=FG_MUTED, font=FONT_MAIN,
        ).pack(anchor="w", pady=(2, 0))

        btn_row = ctk.CTkFrame(section, fg_color="transparent")
        btn_row.pack(fill="x", pady=(10, 0))

        self._start_btn = ctk.CTkButton(
            btn_row, text="▶   Aramayı Başlat", command=self.start_scraping,
            fg_color=BG_INPUT, hover_color=BG_HOVER,
            text_color=FG_PRIMARY, font=FONT_BOLD, corner_radius=4,
        )
        self._start_btn.pack(side="left", fill="x", expand=True, padx=(0, 4))

        self._stop_btn = ctk.CTkButton(
            btn_row, text="⏹   Durdur", command=self.stop_scraping,
            fg_color=BG_INPUT, hover_color=BG_HOVER,
            text_color=FG_PRIMARY, font=FONT_BOLD, corner_radius=4,
            state="disabled",
        )
        self._stop_btn.pack(side="left", fill="x", expand=True, padx=(4, 0))


    def _build_buttons(self, parent):
        section = ctk.CTkFrame(parent, fg_color="transparent")
        section.pack(fill="both", expand=True, padx=14, pady=(16, 0))

        tk.Frame(section, bg="#1c2128", height=1).pack(fill="x")

        ctk.CTkLabel(section, text="ALINACAK VERİLER",
                      text_color=FG_PRIMARY,
                      font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(4, 6))
        hdr = ctk.CTkFrame(section, fg_color="transparent")
        hdr.pack(fill="x")
        ctk.CTkButton(
            hdr, text="Tümü", width=46, height=22,
            fg_color=BG_SURFACE, hover_color=BG_HOVER,
            text_color=FG_MUTED, font=("Segoe UI", 10),
            command=lambda: self._set_all_fields(True)
        ).pack(side="right", padx=(4, 0))
        ctk.CTkButton(
            hdr, text="Temel", width=52, height=22,
            fg_color=BG_SURFACE, hover_color=BG_HOVER,
            text_color=FG_MUTED, font=("Segoe UI", 10),
            command=self._set_default_fields
        ).pack(side="right")

        self._field_vars: dict[str, tk.BooleanVar] = {}
        grid = ctk.CTkFrame(section, fg_color="transparent")
        grid.pack(fill="x", pady=(4, 8))
        for i, name in enumerate(ALL_FIELDS):
            var = tk.BooleanVar(value=(name in DEFAULT_FIELDS))
            self._field_vars[name] = var
            cb = ctk.CTkCheckBox(
                grid, text=name, variable=var,
                fg_color=BG_INPUT, hover_color=BG_HOVER,
                text_color=FG_MUTED, font=("Segoe UI", 10),
                checkbox_width=16, checkbox_height=16,
            )
            cb.grid(row=i // 2, column=i % 2, sticky="w", padx=(0, 6), pady=1)
        grid.grid_columnconfigure(0, weight=1)
        grid.grid_columnconfigure(1, weight=1)

        tk.Frame(section, bg="#1c2128", height=1).pack(fill="x", pady=(4, 0))

        ctk.CTkLabel(section, text="İŞLEMLER",
                      text_color=FG_PRIMARY,
                      font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(4, 14))

        btn_pad = {"fill": "x", "pady": 3}

        self._export_btn = ctk.CTkButton(
            section, text="📊   Excel'e Aktar", command=self.export_excel,
            fg_color=BG_SURFACE, hover_color=BG_HOVER,
            text_color=FG_PRIMARY, font=FONT_BOLD, corner_radius=4,
            state="disabled",
        )
        self._export_btn.pack(**btn_pad)

        self._export_pdf_btn = ctk.CTkButton(
            section, text="📄   PDF'e Aktar", command=self.export_pdf,
            fg_color=BG_SURFACE, hover_color=BG_HOVER,
            text_color=FG_PRIMARY, font=FONT_BOLD, corner_radius=4,
            state="disabled",
        )
        self._export_pdf_btn.pack(**btn_pad)

        self._export_txt_btn = ctk.CTkButton(
            section, text="📝   TXT'e Aktar", command=self.export_txt,
            fg_color=BG_SURFACE, hover_color=BG_HOVER,
            text_color=FG_PRIMARY, font=FONT_BOLD, corner_radius=4,
            state="disabled",
        )
        self._export_txt_btn.pack(**btn_pad)

        self._export_csv_btn = ctk.CTkButton(
            section, text="📋   CSV'e Aktar", command=self.export_csv,
            fg_color=BG_SURFACE, hover_color=BG_HOVER,
            text_color=FG_PRIMARY, font=FONT_BOLD, corner_radius=4,
            state="disabled",
        )
        self._export_csv_btn.pack(**btn_pad)

        ctk.CTkButton(
            section, text="🗑   Sonuçları Temizle", command=self.clear_results,
            fg_color=BG_SURFACE, hover_color=BG_HOVER,
            text_color=FG_MUTED, font=FONT_MAIN, corner_radius=4,
        ).pack(**btn_pad)

    def _build_statusbar(self):
        bar = ctk.CTkFrame(self, fg_color=BG_PANEL, height=50,
                           corner_radius=4)
        bar.pack(fill="x", padx=10, pady=(0, 10))
        bar.pack_propagate(False)

        self._progress = ctk.CTkProgressBar(
            bar, mode="indeterminate",
            fg_color=BG_SURFACE, progress_color=FG_MUTED,
            corner_radius=2,
        )
        self._progress.pack(fill="x", padx=8, pady=(6, 2))

        inner = ctk.CTkFrame(bar, fg_color="transparent")
        inner.pack(fill="x", padx=10)

        self._status_var = tk.StringVar(
            value="Hazır."
        )
        ctk.CTkLabel(inner, textvariable=self._status_var,
                      text_color=FG_MUTED, font=FONT_MONO,
                      anchor="w").pack(side="left")

        ctk.CTkLabel(inner, text="WebAdHere Software",
                      text_color=FG_MUTED, font=FONT_MONO,
                      anchor="e").pack(side="right")

    def _set_status(self, msg: str):
        self.after(0, lambda: self._status_var.set(msg))

    def start_scraping(self):
        if self._running:
            return

        query = self._query_var.get().strip()
        loc   = self._loc_var.get().strip()

        if not query:
            messagebox.showwarning("Eksik bilgi", "Lütfen arama terimi girin.")
            return
        if not loc:
            messagebox.showwarning("Eksik bilgi", "Lütfen konum girin.")
            return

        self.clear_results()
        self._running = True

        self._start_btn.configure(state="disabled")
        self._stop_btn.configure(state="normal")
        self._export_btn.configure(state="disabled")
        self._export_pdf_btn.configure(state="disabled")
        self._export_txt_btn.configure(state="disabled")
        self._export_csv_btn.configure(state="disabled")
        self._progress.start()

        max_res   = int(self._max_var.get())
        threads   = int(self._thread_var.get())
        headless  = self._headless_var.get()
        lang_key  = self._lang_var.get()
        lang_code = self.LANGUAGES.get(lang_key, "tr")
        locations = self._split_multi(loc)
        if not locations:
            locations = [loc]
        queries = self._split_multi(query)
        if not queries:
            queries = [query]

        def _run():
            try:
                self._scraper = GoogleMapsScraper(
                    headless=headless,
                    on_result=lambda d, n: self._data.append(d),
                    on_log=self._set_status,
                )
                self._set_status("Chrome başlatılıyor…")
                self._scraper.setup_driver()
                self._scraper.search(
                    queries=queries,
                    locations=locations,
                    max_results=max_res,
                    language=lang_code,
                    threads=threads,
                )
                self.after(0, self._on_done)
            except Exception as exc:
                self.after(0, lambda e=exc: self._on_error(e))

        self._thread = threading.Thread(target=_run, daemon=True)
        self._thread.start()

    def stop_scraping(self):
        if self._scraper:
            self._scraper.running = False
        self._running = False
        self._set_status("Durduruluyor…")
        self.after(1500, self._on_done)

    def _on_done(self):
        self._running = False
        self._progress.stop()
        self._start_btn.configure(state="normal")
        self._stop_btn.configure(state="disabled")
        n = len(self._data)
        if n:
            self._export_btn.configure(state="normal")
            self._export_pdf_btn.configure(state="normal")
            self._export_txt_btn.configure(state="normal")
            self._export_csv_btn.configure(state="normal")
        self._set_status(f"Tamamlandı ✓  {n} kayıt bulundu.")
        if self._scraper:
            threading.Thread(target=self._scraper.close, daemon=True).start()
            self._scraper = None

    def _on_error(self, exc: Exception):
        self._on_done()
        err = str(exc)
        detail = "\n".join(traceback.format_exc().strip().splitlines()[-6:])
        self._set_status(f"Hata: {err[:120]}")
        messagebox.showerror("Hata", f"Scraping sırasında sorun oluştu:\n\n{err}\n\n{detail}")

    def clear_results(self):
        self._data.clear()
        self._status_var.set("Sonuçlar temizlendi.")

    def export_excel(self):
        if not self._data:
            messagebox.showwarning("Uyarı", "Dışa aktarılacak veri yok.")
            return

        default_name = self._default_file_name("xlsx")

        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Dosyası", "*.xlsx"),
                       ("Tüm Dosyalar", "*.*")],
            initialfile=default_name,
            title="Excel Dosyasını Kaydet",
        )
        if not path:
            return

        try:
            cols = self._export_columns()
            data = self._sorted_data()
            exporter = ExcelExporter()
            saved = exporter.export(
                data, path,
                query=self._query_var.get(),
                location=self._loc_var.get(),
                columns=cols,
                multi=self._multi_mode(),
            )
            messagebox.showinfo(
                "Başarılı",
                f"Veriler kaydedildi:\n{saved}\n\nToplam {len(self._data)} kayıt."
            )
            try:
                subprocess.Popen(
                    ["explorer", "/select,", str(saved).replace("/", "\\")]
                )
            except Exception:
                pass
        except Exception as exc:
            messagebox.showerror(
                "Excel Hatası",
                f"Dosya oluşturulurken hata:\n{exc}"
            )

    def export_csv(self):
        if not self._data:
            messagebox.showwarning("Uyarı", "Dışa aktarılacak veri yok.")
            return

        default_name = self._default_file_name("csv")

        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV Dosyası", "*.csv"),
                       ("Tüm Dosyalar", "*.*")],
            initialfile=default_name,
            title="CSV Dosyasını Kaydet",
        )
        if not path:
            return

        try:
            cols = self._export_columns()
            multi = self._multi_mode()
            current_group = None
            with open(path, "w", encoding="utf-8-sig", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerow(cols)
                for rec in self._sorted_data():
                    if multi:
                        group = (
                            str(rec.get("Aranan Terim", "")).strip(),
                            str(rec.get("Aranan Konum", "")).strip(),
                        )
                        if group != current_group:
                            current_group = group
                            label = "  •  ".join(x for x in group if x) or "Genel"
                            writer.writerow([f"### {label}"])
                    writer.writerow([rec.get(c, "") for c in cols])
            messagebox.showinfo(
                "Başarılı",
                f"Veriler kaydedildi:\n{path}\n\nToplam {len(self._data)} kayıt."
            )
            try:
                subprocess.Popen(
                    ["explorer", "/select,", str(path).replace("/", "\\")]
                )
            except Exception:
                pass
        except Exception as exc:
            messagebox.showerror(
                "CSV Hatası",
                f"Dosya oluşturulurken hata:\n{exc}"
            )

    def export_txt(self):
        if not self._data:
            messagebox.showwarning("Uyarı", "Dışa aktarılacak veri yok.")
            return

        default_name = self._default_file_name("txt")

        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Metin Dosyası", "*.txt"),
                       ("Tüm Dosyalar", "*.*")],
            initialfile=default_name,
            title="TXT Dosyasını Kaydet",
        )
        if not path:
            return

        try:
            cols = self._export_columns()
            multi = self._multi_mode()
            current_group = None
            with open(path, "w", encoding="utf-8-sig") as f:
                f.write("\t".join(cols) + "\n")
                for rec in self._sorted_data():
                    if multi:
                        group = (
                            str(rec.get("Aranan Terim", "")).strip(),
                            str(rec.get("Aranan Konum", "")).strip(),
                        )
                        if group != current_group:
                            current_group = group
                            label = "  •  ".join(x for x in group if x) or "Genel"
                            f.write(f"### {label}\n")
                    row = [str(rec.get(c, "")).replace("\t", " ") for c in cols]
                    f.write("\t".join(row) + "\n")
            messagebox.showinfo(
                "Başarılı",
                f"Veriler kaydedildi:\n{path}\n\nToplam {len(self._data)} kayıt."
            )
            try:
                subprocess.Popen(
                    ["explorer", "/select,", str(path).replace("/", "\\")]
                )
            except Exception:
                pass
        except Exception as exc:
            messagebox.showerror(
                "TXT Hatası",
                f"Dosya oluşturulurken hata:\n{exc}"
            )

    def export_pdf(self):
        if not self._data:
            messagebox.showwarning("Uyarı", "Dışa aktarılacak veri yok.")
            return

        try:
            from fpdf import FPDF
        except ImportError:
            messagebox.showerror(
                "Eksik Kütüphane",
                "PDF export için 'fpdf2' kütüphanesi gerekli.\n\nKurulum: pip install fpdf2"
            )
            return

        default_name = self._default_file_name("pdf")

        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF Dosyası", "*.pdf"), ("Tüm Dosyalar", "*.*")],
            initialfile=default_name,
            title="PDF Dosyasını Kaydet",
        )
        if not path:
            return

        try:
            pdf = FPDF()
            pdf.add_page()

            font_paths = [
                "C:\\Windows\\Fonts\\segoeui.ttf",
                "C:\\Windows\\Fonts\\calibri.ttf",
                "C:\\Windows\\Fonts\\arial.ttf",
            ]
            font_name = "Custom"
            name_map = {"segoeui": "segoeuib", "calibri": "calibrib", "arial": "arialbd"}
            for fp in font_paths:
                if os.path.exists(fp):
                    pdf.add_font(font_name, "", fp, uni=True)
                    base = os.path.splitext(os.path.basename(fp))[0]
                    bold_name = name_map.get(base)
                    if bold_name:
                        bold_fp = os.path.join(os.path.dirname(fp), bold_name + ".ttf")
                        if os.path.exists(bold_fp):
                            pdf.add_font(font_name, "B", bold_fp, uni=True)
                        else:
                            pdf.add_font(font_name, "B", fp, uni=True)
                    break
            else:
                font_name = "Helvetica"

            pdf.set_font(font_name, "B", 14)
            pdf.cell(0, 10, "GMapsX - Sonuclar", ln=True)

            pdf.set_font(font_name, "", 8)
            meta = f"Arama: {self._query_var.get()}  |  Konum: {self._loc_var.get()}  |  Tarih: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
            pdf.cell(0, 6, meta, ln=True)
            pdf.cell(0, 6, f"Toplam {len(self._data)} kayit", ln=True)
            pdf.ln(4)

            cols = self._export_columns()
            usable = 277
            col_w = [max(14, int(usable * max(8, len(c)*2 + 8) / sum(max(8, len(x)*2 + 8) for x in cols))) for c in cols]
            scale = usable / max(1, sum(col_w))
            col_w = [max(10, int(w * scale)) for w in col_w]
            col_w[-1] += usable - sum(col_w)
            pdf.set_font(font_name, "B", 7)
            for i, col_name in enumerate(cols):
                pdf.cell(col_w[i], 7, str(col_name)[:18], border=1)
            pdf.ln()

            pdf.set_font(font_name, "", 7)
            for rec in self._sorted_data():
                for i, col_name in enumerate(cols):
                    val = str(rec.get(col_name, ""))[:40]
                    pdf.cell(col_w[i], 6, val, border=1)
                pdf.ln()
                if pdf.get_y() > 270:
                    pdf.add_page()
                    pdf.set_font(font_name, "B", 7)
                    for i, col_name in enumerate(cols):
                        pdf.cell(col_w[i], 7, str(col_name)[:18], border=1)
                    pdf.ln()
                    pdf.set_font(font_name, "", 7)

            pdf.output(path)
            messagebox.showinfo(
                "Başarılı",
                f"Veriler kaydedildi:\n{path}\n\nToplam {len(self._data)} kayıt."
            )
            try:
                subprocess.Popen(
                    ["explorer", "/select,", str(path).replace("/", "\\")]
                )
            except Exception:
                pass
        except Exception as exc:
            messagebox.showerror(
                "PDF Hatası",
                f"Dosya oluşturulurken hata:\n{exc}"
            )


if __name__ == "__main__":
    app = App()
    app.mainloop()
