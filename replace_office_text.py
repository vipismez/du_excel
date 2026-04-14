"""Windows GUI tool for batch text replacement in docx/xlsx files.

This tool scans a selected folder recursively and replaces target text in
Word and Excel files without requiring Microsoft Office.
"""

import queue
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog
from tkinter import messagebox
from tkinter import scrolledtext
from tkinter import ttk

from docx import Document
from openpyxl.cell.cell import Cell
from openpyxl import load_workbook


def replace_in_docx(file_path: Path, old: str, new: str) -> bool:
    """Replace text in paragraphs and table cells of a docx file."""

    doc = Document(str(file_path))
    changed = False

    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            if old in run.text:
                run.text = run.text.replace(old, new)
                changed = True

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        if old in run.text:
                            run.text = run.text.replace(old, new)
                            changed = True

    if changed:
        doc.save(str(file_path))

    return changed


def replace_in_xlsx(file_path: Path, old: str, new: str) -> bool:
    """Replace text in all string cells across every worksheet in an xlsx file."""

    wb = load_workbook(str(file_path))
    changed = False

    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if isinstance(cell, Cell) and isinstance(cell.value, str) and old in cell.value:
                        cell.value = cell.value.replace(old, new)
                        changed = True

        if changed:
            wb.save(str(file_path))
    finally:
        wb.close()

    return changed


class OfficeReplaceUI:
    """Tkinter-based desktop UI for selecting folders and running replacements."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Word/Excel 批量替换工具")
        self.root.geometry("860x560")
        self.root.minsize(760, 500)

        self.folder_var = tk.StringVar(value=str(Path.cwd()))
        self.old_text_var = tk.StringVar()
        self.new_text_var = tk.StringVar()
        self.target_mode_var = tk.StringVar(value="两者都处理")

        self.stop_event = threading.Event()
        self.worker_thread: threading.Thread | None = None
        # Worker threads push log lines here; the UI thread consumes them safely.
        self.log_queue: queue.Queue[str] = queue.Queue()

        self._build_ui()
        self._poll_log_queue()

    def _build_ui(self) -> None:
        """Create the input form, action buttons, and log output area."""

        container = tk.Frame(self.root, padx=12, pady=12)
        container.pack(fill=tk.BOTH, expand=True)

        row1 = tk.Frame(container)
        row1.pack(fill=tk.X, pady=(0, 8))
        tk.Label(row1, text="选择文件夹", width=12, anchor="w").pack(side=tk.LEFT)
        tk.Entry(row1, textvariable=self.folder_var).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 8))
        tk.Button(row1, text="浏览...", width=10, command=self.choose_folder).pack(side=tk.LEFT)

        row2 = tk.Frame(container)
        row2.pack(fill=tk.X, pady=(0, 8))
        tk.Label(row2, text="旧字符串", width=12, anchor="w").pack(side=tk.LEFT)
        tk.Entry(row2, textvariable=self.old_text_var).pack(side=tk.LEFT, fill=tk.X, expand=True)

        row3 = tk.Frame(container)
        row3.pack(fill=tk.X, pady=(0, 12))
        tk.Label(row3, text="新字符串", width=12, anchor="w").pack(side=tk.LEFT)
        tk.Entry(row3, textvariable=self.new_text_var).pack(side=tk.LEFT, fill=tk.X, expand=True)

        row4 = tk.Frame(container)
        row4.pack(fill=tk.X, pady=(0, 8))
        tk.Label(row4, text="处理范围", width=12, anchor="w").pack(side=tk.LEFT)
        self.target_mode_combo = ttk.Combobox(
            row4,
            textvariable=self.target_mode_var,
            values=["仅 Word", "仅 Excel", "两者都处理"],
            state="readonly",
            width=18,
        )
        self.target_mode_combo.pack(side=tk.LEFT, anchor="w")

        row5 = tk.Frame(container)
        row5.pack(fill=tk.X, pady=(0, 12))
        self.start_button = tk.Button(row5, text="开始处理", width=12, command=self.start_processing)
        self.start_button.pack(side=tk.LEFT)
        self.cancel_button = tk.Button(row5, text="取消", width=10, command=self.cancel_processing, state=tk.DISABLED)
        self.cancel_button.pack(side=tk.LEFT, padx=(8, 0))

        tk.Label(container, text="处理过程日志").pack(anchor="w")
        self.log_text = scrolledtext.ScrolledText(container, wrap=tk.WORD, state=tk.DISABLED)
        self.log_text.pack(fill=tk.BOTH, expand=True)

    def choose_folder(self) -> None:
        """Open a folder picker and update the selected root path."""

        folder = filedialog.askdirectory(initialdir=self.folder_var.get() or str(Path.cwd()))
        if folder:
            self.folder_var.set(folder)

    def append_log(self, text: str) -> None:
        """Append one log line to the read-only log view."""

        self.log_text.configure(state=tk.NORMAL)
        self.log_text.insert(tk.END, text + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _poll_log_queue(self) -> None:
        """Move queued log lines from worker threads into the Tkinter text box."""

        try:
            while True:
                line = self.log_queue.get_nowait()
                self.append_log(line)
        except queue.Empty:
            pass
        self.root.after(120, self._poll_log_queue)

    def log(self, text: str) -> None:
        """Queue a log line from any thread."""

        self.log_queue.put(text)

    def set_running_state(self, running: bool) -> None:
        """Toggle button states while a background job is running."""

        if running:
            self.start_button.configure(state=tk.DISABLED)
            self.cancel_button.configure(state=tk.NORMAL)
        else:
            self.start_button.configure(state=tk.NORMAL)
            self.cancel_button.configure(state=tk.DISABLED)

    def validate_inputs(self) -> tuple[Path, str, str, str] | None:
        """Validate user inputs before the background job starts."""

        folder = self.folder_var.get().strip()
        old_text = self.old_text_var.get()
        new_text = self.new_text_var.get()
        target_mode = self.target_mode_var.get().strip()

        if not folder:
            messagebox.showerror("输入错误", "请选择文件夹")
            return None
        root_path = Path(folder)
        if not root_path.exists() or not root_path.is_dir():
            messagebox.showerror("输入错误", "文件夹不存在")
            return None
        if not old_text:
            messagebox.showerror("输入错误", "旧字符串不能为空")
            return None

        if target_mode not in {"仅 Word", "仅 Excel", "两者都处理"}:
            messagebox.showerror("输入错误", "处理范围无效")
            return None

        return root_path, old_text, new_text, target_mode

    def start_processing(self) -> None:
        """Start the replacement job in a background thread to keep the UI responsive."""

        inputs = self.validate_inputs()
        if inputs is None:
            return

        root_path, old_text, new_text, target_mode = inputs
        self.stop_event.clear()
        self.set_running_state(True)
        self.append_log("=" * 60)
        self.append_log(f"开始处理: 目录={root_path} | 范围={target_mode}")

        self.worker_thread = threading.Thread(
            target=self.process_files,
            args=(root_path, old_text, new_text, target_mode),
            daemon=True,
        )
        self.worker_thread.start()

    def cancel_processing(self) -> None:
        """Request cancellation; the worker stops before the next file starts."""

        self.stop_event.set()
        self.log("收到取消请求，正在尽快停止...")

    def process_files(self, root_path: Path, old_text: str, new_text: str, target_mode: str) -> None:
        """Scan files recursively and apply replacements according to the chosen scope."""

        updated = 0
        failed = 0

        if target_mode == "仅 Word":
            allowed_ext = {".docx"}
        elif target_mode == "仅 Excel":
            allowed_ext = {".xlsx"}
        else:
            allowed_ext = {".docx", ".xlsx"}

        files = [
            p
            for p in root_path.rglob("*")
            if p.is_file() and p.suffix.lower() in allowed_ext
        ]

        if not files:
            self.log("未找到可处理文件（支持格式：.docx、.xlsx）")
            self.root.after(0, lambda: self.set_running_state(False))
            return

        self.log(f"共发现 {len(files)} 个文件")

        for index, file_path in enumerate(files, start=1):
            if self.stop_event.is_set():
                self.log("处理已取消")
                break

            try:
                self.log(f"[{index}/{len(files)}] Processing: {file_path}")
                ext = file_path.suffix.lower()
                if ext == ".docx":
                    changed = replace_in_docx(file_path, old_text, new_text)
                else:
                    changed = replace_in_xlsx(file_path, old_text, new_text)

                if changed:
                    updated += 1
                    self.log(f"  已更新: {file_path}")
                else:
                    self.log(f"  无变化: {file_path}")
            except Exception as exc:
                failed += 1
                self.log(f"  WARNING: 处理失败: {file_path} | {exc}")

        self.log(f"完成。Updated: {updated}, Failed: {failed}")
        self.root.after(0, lambda: self.set_running_state(False))


def main() -> int:
    """Launch the desktop application."""

    root = tk.Tk()
    OfficeReplaceUI(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
