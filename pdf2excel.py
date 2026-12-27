# -*- coding: utf-8 -*-
"""PDF → Excel: выбор папки и PDF-файла, выбор папки для сохранения .xlsx."""

import os
import queue
import subprocess
import sys
import threading
import traceback
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import pymupdf as fitz
except ImportError:
    import fitz

from openpyxl import Workbook
from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter


DEFAULT_DIR = Path.home() / "Desktop"


def _clean_text(text):
    text = "".join(ch for ch in str(text) if ch == "\t" or ord(ch) >= 32)
    return text[:32767]


def _extract_lines(page):
    words = page.get_text("words")
    if not words:
        return []

    sorted_words = sorted(words, key=lambda w: ((w[1] + w[3]) * 0.5, w[0]))
    lines = []
    for w in sorted_words:
        yc = (w[1] + w[3]) * 0.5
        h = max(1.0, w[3] - w[1])
        placed = False
        for line in reversed(lines[-6:]):
            tol = max(2.0, 0.35 * min(h, line["h"]))
            if abs(yc - line["yc"]) <= tol:
                line["words"].append(w)
                line["h"] = max(line["h"], h)
                placed = True
                break
        if not placed:
            lines.append({"yc": yc, "h": h, "words": [w]})

    lines.sort(key=lambda ln: (ln["yc"], min(w[0] for w in ln["words"])))
    return lines


def _split_line(line, split_columns):
    words = sorted(line["words"], key=lambda w: w[0])
    if not split_columns:
        text = " ".join(w[4] for w in words)
        return [(text, words[0][0], max(w[2] for w in words))]

    threshold = max(7.0, line["h"] * 1.15)
    groups = []
    current = [words[0]]
    for w in words[1:]:
        gap = w[0] - max(x[2] for x in current)
        if gap > threshold:
            groups.append(current)
            current = [w]
        else:
            current.append(w)
    groups.append(current)

    cells = []
    for group in groups:
        text = " ".join(w[4] for w in group)
        cells.append((text, min(w[0] for w in group), max(w[2] for w in group)))
    return cells


def _column_centers(lines_cells):
    starts = []
    for cells in lines_cells:
        if len(cells) > 1:
            starts.extend(c[1] for c in cells)
    if not starts:
        return []

    starts.sort()
    clusters = [[starts[0]]]
    for x in starts[1:]:
        if x - clusters[-1][-1] <= 18.0:
            clusters[-1].append(x)
        else:
            clusters.append([x])
    return [sum(c) / len(c) for c in clusters]


def _page_rows(page, split_columns=True):
    lines = _extract_lines(page)
    if not lines:
        return []
    line_cells = [_split_line(line, split_columns) for line in lines]
    centers = _column_centers(line_cells) if split_columns else []

    rows = []
    for cells in line_cells:
        if not split_columns or not centers or len(cells) == 1:
            rows.append([_clean_text(cells[0][0])] if cells else [])
            continue

        used = set()
        row = {}
        for text, x0, _ in cells:
            idx = min(range(len(centers)), key=lambda i: abs(x0 - centers[i]))
            if idx in used and len(used) < len(centers):
                idx = min((i for i in range(len(centers)) if i not in used),
                          key=lambda i: abs(x0 - centers[i]))
            used.add(idx)
            row[idx] = _clean_text(text)

        if not row:
            continue
        width = max(row) + 1
        rows.append([row.get(i, "") for i in range(width)])
    return rows


def _style_sheet(ws):
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    widths = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            if cell.value is None:
                continue
            text = str(cell.value)
            length = max((len(part) for part in text.split("\n")), default=0)
            widths[cell.column] = max(widths.get(cell.column, 0), length)
    for col, length in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = min(60, max(10, length + 2))


def convert_pdf(pdf_path, xlsx_path, split_columns=True, per_page=False, progress=None):
    pdf_path = Path(pdf_path)
    xlsx_path = Path(xlsx_path)
    doc = fitz.open(str(pdf_path))
    if doc.needs_pass:
        doc.close()
        raise ValueError("PDF защищён паролем — снимите защиту и повторите.")

    wb = Workbook()
    if per_page:
        wb.remove(wb.active)
    else:
        ws = wb.active
        ws.title = "PDF"

    total = doc.page_count
    for index, page in enumerate(doc):
        rows = _page_rows(page, split_columns=split_columns)
        if per_page:
            ws = wb.create_sheet(title=f"Стр. {index + 1}")
        for row in rows:
            ws.append(row)
        if not per_page and rows and index < total - 1:
            ws.append([])
        if progress:
            progress(index + 1, total)

    doc.close()
    if not wb.worksheets:
        wb.create_sheet(title="PDF")
    for sheet in wb.worksheets:
        _style_sheet(sheet)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(xlsx_path))
    return xlsx_path


class PdfToExcelApp:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF → Excel")
        self.root.geometry("760x650")
        self.root.minsize(680, 580)
        self.root.option_add("*Font", ("TkDefaultFont", 11))

        self.pdf_dir = tk.StringVar(value=str(DEFAULT_DIR))
        self.out_dir = tk.StringVar(value=str(DEFAULT_DIR))
        self.split_columns = tk.BooleanVar(value=True)
        self.per_page = tk.BooleanVar(value=False)
        self.status = tk.StringVar(value="Выберите PDF-файл и папку для сохранения Excel.")
        self.pdfs = []
        self.busy = False
        self.queue = queue.Queue()

        self._build_ui()
        self.refresh_pdfs()

    def _build_ui(self):
        outer = ttk.Frame(self.root, padding=12)
        outer.pack(fill="both", expand=True)

        ttk.Label(outer, text="Преобразование текстового PDF в Excel",
                  font=("TkDefaultFont", 15, "bold")).pack(anchor="w")
        ttk.Label(outer, text="Текст PDF переносится в строки Excel; при включённой опции "
                              "строки разбиваются на столбцы по горизонтальным промежуткам.",
                  foreground="#555555", wraplength=720).pack(anchor="w", pady=(2, 10))

        pdf_frame = ttk.LabelFrame(outer, text="1. Папка с PDF и выбор файла", padding=8)
        pdf_frame.pack(fill="both", expand=True)
        row1 = ttk.Frame(pdf_frame)
        row1.pack(fill="x")
        ttk.Label(row1, text="Папка:").pack(side="left")
        ttk.Entry(row1, textvariable=self.pdf_dir).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row1, text="Обзор…", command=self.choose_pdf_dir).pack(side="left")
        ttk.Button(row1, text="Обновить", command=self.refresh_pdfs).pack(side="left", padx=(6, 0))

        list_row = ttk.Frame(pdf_frame)
        list_row.pack(fill="both", expand=True, pady=(8, 0))
        self.listbox = tk.Listbox(list_row, height=8, exportselection=False, activestyle="dotbox")
        scroll = ttk.Scrollbar(list_row, orient="vertical", command=self.listbox.yview)
        self.listbox.configure(yscrollcommand=scroll.set)
        self.listbox.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self.listbox.bind("<<ListboxSelect>>", self.on_select)
        self.listbox.bind("<Double-Button-1>", lambda e: self.start_convert())

        out_frame = ttk.LabelFrame(outer, text="2. Папка для Excel-файла", padding=8)
        out_frame.pack(fill="x", pady=(10, 0))
        row2 = ttk.Frame(out_frame)
        row2.pack(fill="x")
        ttk.Label(row2, text="Папка:").pack(side="left")
        ttk.Entry(row2, textvariable=self.out_dir).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row2, text="Обзор…", command=self.choose_out_dir).pack(side="left")
        self.file_label = ttk.Label(out_frame, text="Файл: —", foreground="#2E6F6B")
        self.file_label.pack(anchor="w", pady=(6, 0))

        opt_frame = ttk.LabelFrame(outer, text="3. Параметры", padding=8)
        opt_frame.pack(fill="x", pady=(10, 0))
        ttk.Checkbutton(opt_frame, text="Разбивать строки на столбцы (таблицы)",
                        variable=self.split_columns).pack(anchor="w")
        ttk.Checkbutton(opt_frame, text="Каждая страница PDF — отдельный лист Excel",
                        variable=self.per_page).pack(anchor="w", pady=(3, 0))

        action = ttk.Frame(outer)
        action.pack(fill="x", pady=(12, 0))
        self.convert_btn = ttk.Button(action, text="Преобразовать в Excel", command=self.start_convert)
        self.convert_btn.pack(side="left")
        self.progress = ttk.Progressbar(action, mode="determinate", maximum=100)
        self.progress.pack(side="left", fill="x", expand=True, padx=10)

        ttk.Label(outer, textvariable=self.status, foreground="#333333",
                  wraplength=720).pack(anchor="w", pady=(8, 2))
        self.log = tk.Text(outer, height=4, wrap="word", state="disabled")
        self.log.pack(fill="x")

    def _set_log(self, text):
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.insert("1.0", text)
        self.log.configure(state="disabled")

    def _selected_pdf(self):
        sel = self.listbox.curselection()
        if not sel:
            return None
        return self.pdfs[sel[0]]

    def _update_file_label(self):
        pdf = self._selected_pdf()
        if pdf is None:
            self.file_label.configure(text="Файл: —")
            return
        out = Path(self.out_dir.get().strip().strip('"')) / (pdf.stem + ".xlsx")
        self.file_label.configure(text=f"Файл: {out.name}  →  {out}")

    def refresh_pdfs(self):
        directory = Path(self.pdf_dir.get().strip().strip('"')).expanduser()
        if not directory.is_dir():
            self.pdfs = []
            self.listbox.delete(0, "end")
            self._update_file_label()
            self.status.set("Папка с PDF не найдена.")
            return
        self.pdfs = sorted(
            (p for p in directory.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"),
            key=lambda p: p.name.lower(),
        )
        self.listbox.delete(0, "end")
        for p in self.pdfs:
            self.listbox.insert("end", p.name)
        if self.pdfs:
            self.listbox.selection_set(0)
            self.status.set(f"Найдено PDF-файлов: {len(self.pdfs)}. Выберите нужный и нажмите «Преобразовать в Excel».")
        else:
            self.status.set("В выбранной папке нет PDF-файлов.")
        self._update_file_label()

    def choose_pdf_dir(self):
        start = self.pdf_dir.get().strip().strip('"') or str(DEFAULT_DIR)
        chosen = filedialog.askdirectory(initialdir=start, title="Выберите папку с PDF-файлами")
        if chosen:
            self.pdf_dir.set(chosen)
            self.refresh_pdfs()

    def choose_out_dir(self):
        start = self.out_dir.get().strip().strip('"') or str(DEFAULT_DIR)
        chosen = filedialog.askdirectory(initialdir=start, title="Выберите папку для Excel-файлов")
        if chosen:
            self.out_dir.set(chosen)
            self._update_file_label()

    def on_select(self, _event=None):
        self._update_file_label()

    def start_convert(self):
        if self.busy:
            return
        pdf = self._selected_pdf()
        if pdf is None:
            messagebox.showwarning("PDF не выбран", "Выберите PDF-файл в списке.")
            return
        out_text = self.out_dir.get().strip().strip('"')
        out_dir = Path(out_text).expanduser()
        if not out_text or not out_dir.is_dir():
            messagebox.showwarning("Папка не найдена", "Выберите существующую папку для сохранения Excel.")
            return
        xlsx = out_dir / (pdf.stem + ".xlsx")
        if xlsx.exists():
            if not messagebox.askyesno("Файл уже существует",
                                       f"Файл уже есть:\n{xlsx}\n\nПерезаписать его?"):
                return

        self.busy = True
        self.convert_btn.configure(state="disabled")
        self.progress["value"] = 0
        self.status.set(f"Обрабатывается: {pdf.name} …")
        self._set_log(f"Входной файл: {pdf}\nВыходной файл: {xlsx}")

        threading.Thread(target=self._worker,
                         args=(pdf, xlsx, self.split_columns.get(), self.per_page.get()),
                         daemon=True).start()
        self.root.after(100, self._poll)

    def _worker(self, pdf, xlsx, split_columns, per_page):
        def progress(done, total):
            self.queue.put(("progress", done, total))
        try:
            convert_pdf(pdf, xlsx, split_columns=split_columns, per_page=per_page, progress=progress)
        except Exception as exc:
            self.queue.put(("error", str(exc), traceback.format_exc()))
        else:
            self.queue.put(("ok", str(xlsx)))

    def _poll(self):
        finished = False
        while True:
            try:
                item = self.queue.get_nowait()
            except queue.Empty:
                break
            kind = item[0]
            if kind == "progress":
                _, done, total = item
                self.progress["value"] = (done / max(1, total)) * 100
                self.status.set(f"Обработка страниц: {done} из {total} …")
            elif kind == "ok":
                finished = True
                self.busy = False
                self.convert_btn.configure(state="normal")
                self.progress["value"] = 100
                xlsx = item[1]
                self.status.set(f"Готово: {xlsx}")
                self._set_log(f"Excel-файл сохранён:\n{xlsx}")
                if messagebox.askyesno("Готово", f"Excel-файл сохранён:\n{xlsx}\n\nОткрыть папку с файлом?"):
                    self._open_folder(Path(xlsx).parent)
            elif kind == "error":
                finished = True
                self.busy = False
                self.convert_btn.configure(state="normal")
                self.status.set("Ошибка преобразования.")
                self._set_log(item[2])
                messagebox.showerror("Ошибка", item[1])
        if self.busy:
            self.root.after(100, self._poll)

    @staticmethod
    def _open_folder(path):
        try:
            if sys.platform.startswith("win"):
                os.startfile(str(path))
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(path)])
            else:
                subprocess.Popen(["xdg-open", str(path)])
        except Exception:
            pass


def main():
    root = tk.Tk()
    PdfToExcelApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
