from __future__ import annotations

import csv
import os
import queue
import re
import threading
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import pdfplumber
except Exception:  # pragma: no cover - reported in the UI
    pdfplumber = None

try:
    from docx import Document
except Exception:  # pragma: no cover - reported in the UI
    Document = None

try:
    import openpyxl
except Exception:  # pragma: no cover - reported in the UI
    openpyxl = None


SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".xlsx", ".xlsm"}
CLAUSE_START_RE = re.compile(
    r"^\s*(第[一二三四五六七八九十百千万零〇两\d]+[章节条款项]|"
    r"[（(]?[一二三四五六七八九十\d]+[）).、]|"
    r"\d+(?:\.\d+){0,4}[、.)．]?)\s*"
)


@dataclass(frozen=True)
class SearchResult:
    file_name: str
    file_type: str
    location: str
    text: str
    file_path: str


def normalize_text(text: object) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def split_clauses(lines: Iterable[str]) -> list[str]:
    chunks: list[str] = []
    current: list[str] = []

    for raw_line in lines:
        line = normalize_text(raw_line)
        if not line:
            if current:
                chunks.append(" ".join(current).strip())
                current = []
            continue

        starts_clause = bool(CLAUSE_START_RE.match(line))
        if starts_clause and current:
            chunks.append(" ".join(current).strip())
            current = [line]
        else:
            current.append(line)

    if current:
        chunks.append(" ".join(current).strip())

    return [chunk for chunk in chunks if chunk]


def contains_keyword(text: str, keyword: str, case_sensitive: bool) -> bool:
    if case_sensitive:
        return keyword in text
    return keyword.casefold() in text.casefold()


def split_exclude_terms(text: str) -> list[str]:
    return [term for term in re.split(r"[\s,，;；、]+", text.strip()) if term]


def is_excluded(text: str, exclude_terms: list[str], case_sensitive: bool) -> bool:
    return any(contains_keyword(text, term, case_sensitive) for term in exclude_terms)


def matches_search(text: str, keyword: str, exclude_terms: list[str], case_sensitive: bool) -> bool:
    return contains_keyword(text, keyword, case_sensitive) and not is_excluded(text, exclude_terms, case_sensitive)


def iter_pdf_results(
    path: Path,
    keyword: str,
    exclude_terms: list[str],
    case_sensitive: bool,
) -> Iterable[SearchResult]:
    if pdfplumber is None:
        raise RuntimeError("缺少 pdfplumber，无法读取 PDF。请运行 pip install -r requirements.txt")

    with pdfplumber.open(path) as pdf:
        for page_index, page in enumerate(pdf.pages, start=1):
            text = page.extract_text() or ""
            clauses = split_clauses(text.splitlines())
            for idx, clause in enumerate(clauses, start=1):
                if matches_search(clause, keyword, exclude_terms, case_sensitive):
                    yield SearchResult(
                        file_name=path.name,
                        file_type="PDF",
                        location=f"第 {page_index} 页 / 片段 {idx}",
                        text=clause,
                        file_path=str(path),
                    )


def iter_docx_results(
    path: Path,
    keyword: str,
    exclude_terms: list[str],
    case_sensitive: bool,
) -> Iterable[SearchResult]:
    if Document is None:
        raise RuntimeError("缺少 python-docx，无法读取 Word。请运行 pip install -r requirements.txt")

    document = Document(path)
    paragraphs = [paragraph.text for paragraph in document.paragraphs]

    for table in document.tables:
        for row in table.rows:
            cells = [normalize_text(cell.text) for cell in row.cells if normalize_text(cell.text)]
            if cells:
                paragraphs.append(" | ".join(cells))

    clauses = split_clauses(paragraphs)
    for idx, clause in enumerate(clauses, start=1):
        if matches_search(clause, keyword, exclude_terms, case_sensitive):
            yield SearchResult(
                file_name=path.name,
                file_type="Word",
                location=f"段落/条款 {idx}",
                text=clause,
                file_path=str(path),
            )


def iter_xlsx_results(
    path: Path,
    keyword: str,
    exclude_terms: list[str],
    case_sensitive: bool,
) -> Iterable[SearchResult]:
    if openpyxl is None:
        raise RuntimeError("缺少 openpyxl，无法读取 Excel。请运行 pip install -r requirements.txt")

    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows():
                values = [normalize_text(cell.value) for cell in row if normalize_text(cell.value)]
                if not values:
                    continue
                row_text = " | ".join(values)
                if matches_search(row_text, keyword, exclude_terms, case_sensitive):
                    row_number = row[0].row if row else 0
                    yield SearchResult(
                        file_name=path.name,
                        file_type="Excel",
                        location=f"{sheet.title} / 第 {row_number} 行",
                        text=row_text,
                        file_path=str(path),
                    )
    finally:
        workbook.close()


def iter_files(folder: Path, recursive: bool) -> Iterable[Path]:
    walker = folder.rglob("*") if recursive else folder.glob("*")
    for path in walker:
        if path.is_file() and path.suffix.lower() in SUPPORTED_EXTENSIONS:
            yield path


def search_documents(
    folder: Path,
    keyword: str,
    exclude_terms: list[str],
    recursive: bool,
    case_sensitive: bool,
    stop_event: threading.Event,
) -> Iterable[tuple[str, object]]:
    files = list(iter_files(folder, recursive))
    yield "total", len(files)

    for index, path in enumerate(files, start=1):
        if stop_event.is_set():
            yield "stopped", None
            return

        yield "file", (index, path)
        try:
            suffix = path.suffix.lower()
            if suffix == ".pdf":
                results = iter_pdf_results(path, keyword, exclude_terms, case_sensitive)
            elif suffix == ".docx":
                results = iter_docx_results(path, keyword, exclude_terms, case_sensitive)
            elif suffix in {".xlsx", ".xlsm"}:
                results = iter_xlsx_results(path, keyword, exclude_terms, case_sensitive)
            else:
                continue

            for result in results:
                if stop_event.is_set():
                    yield "stopped", None
                    return
                yield "result", result
        except Exception as exc:
            yield "error", (path, exc)

    yield "done", None


class ClauseSearchApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()

        self.title("条款原文检索工具")
        self.geometry("1180x760")
        self.minsize(980, 620)

        self.results: list[SearchResult] = []
        self.worker: threading.Thread | None = None
        self.events: queue.Queue[tuple[str, object]] = queue.Queue()
        self.stop_event = threading.Event()

        self.folder_var = tk.StringVar(value=r"E:\Projects\check")
        self.keyword_var = tk.StringVar()
        self.exclude_var = tk.StringVar()
        self.recursive_var = tk.BooleanVar(value=True)
        self.case_sensitive_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="请选择文件夹并输入词条。")
        self.count_var = tk.StringVar(value="0 条结果")
        self.active_keyword = ""
        self.active_case_sensitive = False
        self.detail_file_var = tk.StringVar()
        self.detail_type_var = tk.StringVar()
        self.detail_location_var = tk.StringVar()
        self.detail_path_var = tk.StringVar()

        self._configure_style()
        self._build_ui()

    def _configure_style(self) -> None:
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TButton", padding=(10, 6), font=("Microsoft YaHei UI", 10))
        style.configure("TLabel", font=("Microsoft YaHei UI", 10))
        style.configure("TCheckbutton", font=("Microsoft YaHei UI", 10))
        style.configure("Treeview", rowheight=30, font=("Microsoft YaHei UI", 10))
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 10, "bold"))

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        top = ttk.Frame(self, padding=14)
        top.grid(row=0, column=0, sticky="ew")
        top.columnconfigure(1, weight=1)

        ttk.Label(top, text="文件夹").grid(row=0, column=0, sticky="w", padx=(0, 8))
        folder_entry = ttk.Entry(top, textvariable=self.folder_var)
        folder_entry.grid(row=0, column=1, sticky="ew")
        ttk.Button(top, text="选择", command=self.choose_folder).grid(row=0, column=2, padx=(8, 0))

        ttk.Label(top, text="词条").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=(10, 0))
        keyword_entry = ttk.Entry(top, textvariable=self.keyword_var)
        keyword_entry.grid(row=1, column=1, sticky="ew", pady=(10, 0))
        keyword_entry.bind("<Return>", lambda _event: self.start_search())

        ttk.Label(top, text="排除词").grid(row=2, column=0, sticky="w", padx=(0, 8), pady=(10, 0))
        exclude_entry = ttk.Entry(top, textvariable=self.exclude_var)
        exclude_entry.grid(row=2, column=1, sticky="ew", pady=(10, 0))
        exclude_entry.bind("<Return>", lambda _event: self.start_search())

        options = ttk.Frame(top)
        options.grid(row=1, column=2, rowspan=2, sticky="e", padx=(8, 0), pady=(10, 0))
        ttk.Checkbutton(options, text="包含子文件夹", variable=self.recursive_var).grid(row=0, column=0, padx=(0, 8))
        ttk.Checkbutton(options, text="区分大小写", variable=self.case_sensitive_var).grid(row=0, column=1)

        actions = ttk.Frame(self, padding=(14, 0, 14, 10))
        actions.grid(row=1, column=0, sticky="ew")
        actions.columnconfigure(6, weight=1)

        self.search_button = ttk.Button(actions, text="开始搜索", command=self.start_search)
        self.search_button.grid(row=0, column=0, padx=(0, 8))
        self.stop_button = ttk.Button(actions, text="停止", command=self.stop_search, state="disabled")
        self.stop_button.grid(row=0, column=1, padx=(0, 8))
        ttk.Button(actions, text="复制选中", command=self.copy_selected).grid(row=0, column=2, padx=(0, 8))
        ttk.Button(actions, text="复制全部", command=self.copy_all).grid(row=0, column=3, padx=(0, 8))
        ttk.Button(actions, text="导出 CSV", command=self.export_csv).grid(row=0, column=4, padx=(0, 8))
        ttk.Button(actions, text="导出 Excel", command=self.export_xlsx).grid(row=0, column=5, padx=(0, 8))
        ttk.Label(actions, textvariable=self.count_var).grid(row=0, column=7, sticky="e")

        body = ttk.PanedWindow(self, orient=tk.VERTICAL)
        body.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 10))

        table_frame = ttk.Frame(body)
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        columns = ("file_name", "file_type", "location", "text", "file_path")
        self.tree = ttk.Treeview(table_frame, columns=columns, show="headings", selectmode="extended")
        self.tree.heading("file_name", text="文件")
        self.tree.heading("file_type", text="类型")
        self.tree.heading("location", text="位置")
        self.tree.heading("text", text="命中原文")
        self.tree.heading("file_path", text="完整路径")
        self.tree.column("file_name", width=260, anchor="w")
        self.tree.column("file_type", width=70, anchor="center")
        self.tree.column("location", width=160, anchor="w")
        self.tree.column("text", width=520, anchor="w")
        self.tree.column("file_path", width=320, anchor="w")
        self.tree.grid(row=0, column=0, sticky="nsew")
        self.tree.bind("<<TreeviewSelect>>", self.show_selected_text)
        self.tree.bind("<Double-1>", self.open_selected_file)

        y_scroll = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.tree.yview)
        x_scroll = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, command=self.tree.xview)
        self.tree.configure(yscrollcommand=y_scroll.set, xscrollcommand=x_scroll.set)
        y_scroll.grid(row=0, column=1, sticky="ns")
        x_scroll.grid(row=1, column=0, sticky="ew")

        detail_frame = ttk.Frame(body)
        detail_frame.rowconfigure(2, weight=1)
        detail_frame.columnconfigure(0, weight=1)
        ttk.Label(detail_frame, text="原文详情").grid(row=0, column=0, sticky="w", pady=(8, 4))

        fields = ttk.Frame(detail_frame)
        fields.grid(row=1, column=0, sticky="ew", pady=(0, 6))
        fields.columnconfigure(1, weight=1)
        fields.columnconfigure(3, weight=1)

        self._add_detail_field(fields, 0, 0, "文件", self.detail_file_var)
        self._add_detail_field(fields, 0, 2, "类型", self.detail_type_var)
        self._add_detail_field(fields, 1, 0, "位置", self.detail_location_var)
        self._add_detail_field(fields, 1, 2, "路径", self.detail_path_var)

        text_frame = ttk.LabelFrame(detail_frame, text="原文")
        text_frame.grid(row=2, column=0, sticky="nsew")
        text_frame.rowconfigure(0, weight=1)
        text_frame.columnconfigure(0, weight=1)

        self.detail = tk.Text(text_frame, height=8, wrap="word", font=("Microsoft YaHei UI", 10), undo=False)
        self.detail.grid(row=0, column=0, sticky="nsew")
        self.detail.tag_configure("keyword", background="#fff176", foreground="#111111")
        detail_scroll = ttk.Scrollbar(text_frame, orient=tk.VERTICAL, command=self.detail.yview)
        self.detail.configure(yscrollcommand=detail_scroll.set)
        detail_scroll.grid(row=0, column=1, sticky="ns")

        body.add(table_frame, weight=4)
        body.add(detail_frame, weight=1)

        bottom = ttk.Frame(self, padding=(14, 0, 14, 12))
        bottom.grid(row=3, column=0, sticky="ew")
        bottom.columnconfigure(0, weight=1)
        ttk.Label(bottom, textvariable=self.status_var).grid(row=0, column=0, sticky="w")
        self.progress = ttk.Progressbar(bottom, mode="determinate", maximum=1)
        self.progress.grid(row=0, column=1, sticky="e", ipadx=100)

    def _add_detail_field(
        self,
        parent: ttk.Frame,
        row: int,
        column: int,
        label: str,
        variable: tk.StringVar,
    ) -> None:
        box = ttk.LabelFrame(parent, text=label)
        box.grid(row=row, column=column, columnspan=2, sticky="ew", padx=(0, 8), pady=(0, 6))
        box.columnconfigure(0, weight=1)
        entry = ttk.Entry(box, textvariable=variable, state="readonly")
        entry.grid(row=0, column=0, sticky="ew", padx=6, pady=5)

    def choose_folder(self) -> None:
        selected = filedialog.askdirectory(initialdir=self.folder_var.get() or os.getcwd())
        if selected:
            self.folder_var.set(selected)

    def start_search(self) -> None:
        folder = Path(self.folder_var.get().strip())
        keyword = self.keyword_var.get().strip()
        exclude_terms = split_exclude_terms(self.exclude_var.get())

        if not folder.exists() or not folder.is_dir():
            messagebox.showwarning("提示", "请选择有效的文件夹。")
            return
        if not keyword:
            messagebox.showwarning("提示", "请输入要搜索的词条。")
            return

        self.active_keyword = keyword
        self.active_case_sensitive = self.case_sensitive_var.get()
        self.results.clear()
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.clear_detail()
        self.detail.delete("1.0", tk.END)
        self.count_var.set("0 条结果")
        self.status_var.set("正在准备搜索...")
        self.progress.configure(value=0, maximum=1)

        self.stop_event.clear()
        self.search_button.configure(state="disabled")
        self.stop_button.configure(state="normal")

        self.worker = threading.Thread(
            target=self._search_worker,
            args=(folder, keyword, exclude_terms, self.recursive_var.get(), self.case_sensitive_var.get()),
            daemon=True,
        )
        self.worker.start()
        self.after(80, self._poll_events)

    def _search_worker(
        self,
        folder: Path,
        keyword: str,
        exclude_terms: list[str],
        recursive: bool,
        case_sensitive: bool,
    ) -> None:
        try:
            for event in search_documents(folder, keyword, exclude_terms, recursive, case_sensitive, self.stop_event):
                self.events.put(event)
        except Exception:
            self.events.put(("fatal", traceback.format_exc()))

    def _poll_events(self) -> None:
        should_continue = self.worker is not None and self.worker.is_alive()

        while True:
            try:
                event, payload = self.events.get_nowait()
            except queue.Empty:
                break

            if event == "total":
                total = int(payload)
                self.progress.configure(maximum=max(total, 1), value=0)
                self.status_var.set(f"发现 {total} 个支持的文件。")
            elif event == "file":
                index, path = payload
                self.progress.configure(value=index)
                self.status_var.set(f"正在搜索：{Path(path).name}")
            elif event == "result":
                self._add_result(payload)
            elif event == "error":
                path, exc = payload
                self.status_var.set(f"读取失败：{Path(path).name}（{exc}）")
            elif event == "stopped":
                self.status_var.set(f"已停止，当前找到 {len(self.results)} 条结果。")
                should_continue = False
            elif event == "done":
                self.status_var.set(f"搜索完成，共找到 {len(self.results)} 条结果。")
                should_continue = False
            elif event == "fatal":
                messagebox.showerror("搜索失败", str(payload))
                self.status_var.set("搜索失败。")
                should_continue = False

        if should_continue:
            self.after(80, self._poll_events)
        else:
            self.search_button.configure(state="normal")
            self.stop_button.configure(state="disabled")
            self.worker = None

    def _add_result(self, result: SearchResult) -> None:
        self.results.append(result)
        preview = result.text if len(result.text) <= 240 else result.text[:240] + "..."
        self.tree.insert(
            "",
            tk.END,
            iid=str(len(self.results) - 1),
            values=(result.file_name, result.file_type, result.location, preview, result.file_path),
        )
        self.count_var.set(f"{len(self.results)} 条结果")

    def stop_search(self) -> None:
        self.stop_event.set()
        self.status_var.set("正在停止...")

    def selected_results(self) -> list[SearchResult]:
        selected = []
        for item_id in self.tree.selection():
            try:
                selected.append(self.results[int(item_id)])
            except (ValueError, IndexError):
                continue
        return selected

    def format_results(self, results: list[SearchResult]) -> str:
        lines = []
        for index, result in enumerate(results, start=1):
            lines.append(
                f"{index}. 文件：{result.file_name}\n"
                f"   类型：{result.file_type}\n"
                f"   位置：{result.location}\n"
                f"   路径：{result.file_path}\n"
                f"   原文：{result.text}"
            )
        return "\n\n".join(lines)

    def copy_selected(self) -> None:
        results = self.selected_results()
        if not results:
            messagebox.showinfo("提示", "请先选择要复制的结果。")
            return
        self.clipboard_clear()
        self.clipboard_append(self.format_results(results))
        self.status_var.set(f"已复制 {len(results)} 条结果。")

    def copy_all(self) -> None:
        if not self.results:
            messagebox.showinfo("提示", "当前没有可复制的结果。")
            return
        self.clipboard_clear()
        self.clipboard_append(self.format_results(self.results))
        self.status_var.set(f"已复制全部 {len(self.results)} 条结果。")

    def export_csv(self) -> None:
        if not self.results:
            messagebox.showinfo("提示", "当前没有可导出的结果。")
            return
        path = filedialog.asksaveasfilename(
            title="导出 CSV",
            defaultextension=".csv",
            filetypes=[("CSV 文件", "*.csv")],
        )
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(["文件", "类型", "位置", "命中原文", "完整路径"])
            for result in self.results:
                writer.writerow([result.file_name, result.file_type, result.location, result.text, result.file_path])
        self.status_var.set(f"已导出 CSV：{path}")

    def export_xlsx(self) -> None:
        if not self.results:
            messagebox.showinfo("提示", "当前没有可导出的结果。")
            return
        if openpyxl is None:
            messagebox.showerror("缺少依赖", "缺少 openpyxl，无法导出 Excel。")
            return
        path = filedialog.asksaveasfilename(
            title="导出 Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel 工作簿", "*.xlsx")],
        )
        if not path:
            return

        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.title = "搜索结果"
        sheet.append(["文件", "类型", "位置", "命中原文", "完整路径"])
        for result in self.results:
            sheet.append([result.file_name, result.file_type, result.location, result.text, result.file_path])

        widths = [32, 10, 22, 80, 55]
        for idx, width in enumerate(widths, start=1):
            sheet.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = width
        for row in sheet.iter_rows():
            for cell in row:
                cell.alignment = openpyxl.styles.Alignment(vertical="top", wrap_text=True)
        sheet.freeze_panes = "A2"
        workbook.save(path)
        self.status_var.set(f"已导出 Excel：{path}")

    def show_selected_text(self, _event: object | None = None) -> None:
        results = self.selected_results()
        self.clear_detail()
        self.detail.delete("1.0", tk.END)
        self.detail.tag_remove("keyword", "1.0", tk.END)
        if not results:
            return

        if len(results) == 1:
            result = results[0]
            self.detail_file_var.set(result.file_name)
            self.detail_type_var.set(result.file_type)
            self.detail_location_var.set(result.location)
            self.detail_path_var.set(result.file_path)
            self.detail.insert(tk.END, result.text)
        else:
            self.detail_file_var.set(f"已选择 {len(results)} 条结果")
            self.detail_type_var.set("多选")
            self.detail_location_var.set("见原文汇总")
            self.detail_path_var.set("见原文汇总")
            self.detail.insert(tk.END, self.format_results(results[:20]))

        self.highlight_detail_keyword()

    def clear_detail(self) -> None:
        self.detail_file_var.set("")
        self.detail_type_var.set("")
        self.detail_location_var.set("")
        self.detail_path_var.set("")

    def highlight_detail_keyword(self) -> None:
        keyword = self.active_keyword
        if not keyword:
            return

        self.detail.tag_remove("keyword", "1.0", tk.END)
        nocase = 0 if self.active_case_sensitive else 1
        start = "1.0"
        while True:
            match_start = self.detail.search(keyword, start, tk.END, nocase=nocase)
            if not match_start:
                break
            match_end = f"{match_start}+{len(keyword)}c"
            self.detail.tag_add("keyword", match_start, match_end)
            start = match_end

    def open_selected_file(self, _event: object | None = None) -> None:
        results = self.selected_results()
        if results:
            os.startfile(results[0].file_path)


if __name__ == "__main__":
    app = ClauseSearchApp()
    app.mainloop()
