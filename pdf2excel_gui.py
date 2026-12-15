"""
pdf2excel_gui.py
Dört PDF→Excel yöntemini tek masaüstü arayüzünde birleştirir.

Yöntemler:
  - Otomatik : önce lattice, tablo yoksa stream
  - Lattice  : çizgili tablolar (Kategori Fiyat Listesi vb.)
  - Stream   : çizgisiz tablolar (teklif dosyaları vb.)
  - Resim    : sayfaları PNG yapıp Excel'e gömer (birebir görünüm)

Gereksinimler:
  pip install "camelot-py[cv]" pymupdf openpyxl pandas
  (camelot için sistemde Ghostscript kurulu olmalı)
"""

import os
import queue
import threading
import traceback
from pathlib import Path

import pandas as pd
import camelot
import pymupdf  # PyMuPDF
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

import tkinter as tk
from tkinter import ttk, filedialog, messagebox


# ---------------- Dönüştürme çekirdeği ----------------

def clean_text(text):
    if pd.isna(text) or text is None:
        return ""
    return str(text).replace("\n", " ").strip()


def style_worksheet(ws, header_rows=1):
    thin = Side(style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    subtotal_fill = PatternFill("solid", fgColor="E2EFDA")

    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
            if cell.row <= header_rows:
                cell.font = Font(bold=True)
                cell.fill = header_fill

    for row in ws.iter_rows():
        first = row[0]
        v = str(first.value) if first.value is not None else ""
        if "TOTAL" in v.upper() or "SUBTOTAL" in v.upper():
            for cell in row:
                cell.fill = subtotal_fill
                cell.font = Font(bold=True)


def autosize_columns(ws, width=20):
    for column in ws.columns:
        ws.column_dimensions[column[0].column_letter].width = width


def run_lattice(pdf_path, output_xlsx, log):
    log(f"[lattice] Okunuyor: {pdf_path}")
    tables = camelot.read_pdf(pdf_path, pages="all", flavor="auto", line_scale=40)
    if len(tables) == 0:
        log("[lattice] Tablo bulunamadı.")
        return 0

    wb = Workbook()
    wb.remove(wb.active)
    for i, table in enumerate(tables):
        df = table.df.applymap(clean_text)
        ws = wb.create_sheet(title=f"Sayfa_{table.page}_Tablo_{i+1}")
        for r_idx, row in enumerate(df.values, 1):
            for c_idx, value in enumerate(row, 1):
                ws.cell(r_idx, c_idx, value)
        style_worksheet(ws, header_rows=1)
        autosize_columns(ws, 20)

    wb.save(output_xlsx)
    log(f"[lattice] {len(tables)} tablo → {output_xlsx}")
    return len(tables)


def run_stream(pdf_path, output_xlsx, log):
    log(f"[stream] Okunuyor: {pdf_path}")
    tables = camelot.read_pdf(pdf_path, pages="all", flavor="stream")
    if len(tables) == 0:
        log("[stream] Tablo bulunamadı.")
        return 0

    with pd.ExcelWriter(output_xlsx, engine="openpyxl") as writer:
        for i, table in enumerate(tables):
            df = table.df.replace(r"\n", " ", regex=True)
            sheet_name = f"Sayfa_{table.page}_Tablo_{i+1}"
            df.to_excel(writer, sheet_name=sheet_name, index=False, header=False)
            ws = writer.book[sheet_name]
            style_worksheet(ws, header_rows=1)
            autosize_columns(ws, 20)

    log(f"[stream] {len(tables)} tablo → {output_xlsx}")
    return len(tables)


def run_images(pdf_path, output_xlsx, log, dpi=200):
    log(f"[resim] Sayfalar PNG'ye çevriliyor: {pdf_path}")
    doc = pymupdf.open(pdf_path)
    wb = Workbook()
    wb.remove(wb.active)

    tmp_dir = Path(output_xlsx).with_suffix("").as_posix() + "_imgtmp"
    os.makedirs(tmp_dir, exist_ok=True)

    zoom = dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)

    for i in range(len(doc)):
        pix = doc[i].get_pixmap(matrix=mat, alpha=False)
        img_path = os.path.join(tmp_dir, f"page_{i+1:02d}.png")
        pix.save(img_path)

        ws = wb.create_sheet(title=f"Page_{i+1}")
        ws.add_image(XLImage(img_path), "A1")
        ws.column_dimensions["A"].width = 140
        ws.row_dimensions[1].height = 800

    wb.save(output_xlsx)
    log(f"[resim] {len(doc)} sayfa → {output_xlsx}")
    log(f"[resim] Geçici görseller: {tmp_dir}")
    return len(doc)


def run_auto(pdf_path, output_xlsx, log):
    n = run_lattice(pdf_path, output_xlsx, log)
    if n == 0:
        log("[otomatik] lattice sonuç vermedi, stream deneniyor...")
        n = run_stream(pdf_path, output_xlsx, log)
    return n


METHODS = {
    "Otomatik (lattice → stream)": run_auto,
    "Lattice (çizgili tablolar)": run_lattice,
    "Stream (çizgisiz tablolar)": run_stream,
    "Resim (birebir görünüm)": run_images,
}

METHOD_HINTS = {
    "Otomatik (lattice → stream)": "Çoğu PDF için güvenli başlangıç.",
    "Lattice (çizgili tablolar)": "Kategori Fiyat Listesi gibi çizgili tablolar.",
    "Stream (çizgisiz tablolar)": "Teklif dosyaları gibi çizgisiz tablolar.",
    "Resim (birebir görünüm)": "Düzenlenemez ama format %100 korunur.",
}


# ---------------- Arayüz ----------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF → Excel Dönüştürücü")
        self.geometry("720x520")
        self.queue = queue.Queue()
        self._build()
        self.after(100, self._poll_queue)

    def _build(self):
        pad = {"padx": 10, "pady": 6}

        frm = ttk.Frame(self)
        frm.pack(fill="x", **pad)

        ttk.Label(frm, text="PDF dosyası:").grid(row=0, column=0, sticky="w")
        self.pdf_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.pdf_var, width=60).grid(row=0, column=1, padx=6)
        ttk.Button(frm, text="Seç...", command=self._pick_pdf).grid(row=0, column=2)

        ttk.Label(frm, text="Çıktı Excel:").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.out_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.out_var, width=60).grid(row=1, column=1, padx=6, pady=(6, 0))
        ttk.Button(frm, text="Kaydet...", command=self._pick_out).grid(row=1, column=2, pady=(6, 0))

        ttk.Label(frm, text="Yöntem:").grid(row=2, column=0, sticky="w", pady=(6, 0))
        self.method_var = tk.StringVar(value=list(METHODS)[0])
        cb = ttk.Combobox(
            frm, textvariable=self.method_var, values=list(METHODS),
            state="readonly", width=40
        )
        cb.grid(row=2, column=1, padx=6, pady=(6, 0), sticky="w")
        cb.bind("<<ComboboxSelected>>", self._update_hint)

        self.hint_var = tk.StringVar(value=METHOD_HINTS[self.method_var.get()])
        ttk.Label(frm, textvariable=self.hint_var, foreground="#555").grid(
            row=3, column=1, padx=6, sticky="w"
        )

        self.btn = ttk.Button(self, text="Dönüştür", command=self._start)
        self.btn.pack(pady=10)

        ttk.Label(self, text="Log:").pack(anchor="w", padx=10)
        self.log_box = tk.Text(self, height=16, state="disabled", wrap="word")
        self.log_box.pack(fill="both", expand=True, padx=10, pady=(0, 10))

    def _pick_pdf(self):
        p = filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
        if p:
            self.pdf_var.set(p)
            if not self.out_var.get():
                self.out_var.set(str(Path(p).with_suffix(".xlsx")))

    def _pick_out(self):
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if p:
            self.out_var.set(p)

    def _update_hint(self, _=None):
        self.hint_var.set(METHOD_HINTS[self.method_var.get()])

    def _log(self, msg):
        self.queue.put(msg)

    def _poll_queue(self):
        while not self.queue.empty():
            msg = self.queue.get()
            self.log_box.configure(state="normal")
            self.log_box.insert("end", msg + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(100, self._poll_queue)

    def _start(self):
        pdf = self.pdf_var.get().strip()
        out = self.out_var.get().strip()
        method = self.method_var.get()

        if not pdf or not os.path.exists(pdf):
            messagebox.showerror("Hata", "Geçerli bir PDF seçin.")
            return
        if not out:
            messagebox.showerror("Hata", "Çıktı Excel yolunu belirtin.")
            return

        self.btn.configure(state="disabled")
        self._log(f"--- Başladı: {method} ---")

        def worker():
            try:
                fn = METHODS[method]
                n = fn(pdf, out, self._log)
                self._log(f"--- Bitti: {n} öğe işlendi ---")
            except Exception as e:
                self._log(f"[HATA] {e}")
                self._log(traceback.format_exc())
            finally:
                self.after(0, lambda: self.btn.configure(state="normal"))

        threading.Thread(target=worker, daemon=True).start()


if __name__ == "__main__":
    App().mainloop()