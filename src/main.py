import os
import threading
import tkinter as tk
from collections import Counter
from pathlib import Path
from queue import Empty, Queue
from tkinter import filedialog, messagebox, ttk

import pythoncom
from tkinterdnd2 import COPY, DND_FILES, REFUSE_DROP, TkinterDnD
from win32com.shell import shell

from converter import BatchFinished, Status, convert_batch, find_input_files


BG_COLOR = "#f8f9fa"
BTN_CONVERT_COLOR = "#2563eb"
BTN_STOP_COLOR = "#e11d48"
FONT_FAMILY = "Malgun Gothic"
START_LABEL = "📄 PDF로 일괄 변환 시작"
MAX_ERROR_DETAILS = 5
STATUS_LABELS = {
    Status.RUNNING: "변환 중",
    Status.SUCCESS: "성공",
    Status.FAILED: "실패",
    Status.STOPPED: "중지됨",
    Status.SKIPPED: "미처리",
}


def default_output_dir():
    try:
        return Path(shell.SHGetKnownFolderPath(shell.FOLDERID_Desktop, 0, 0))
    except pythoncom.com_error:
        return None


def format_errors(errors):
    lines = errors[:MAX_ERROR_DETAILS]
    if len(errors) > MAX_ERROR_DETAILS:
        lines.append(f"외 {len(errors) - MAX_ERROR_DETAILS}건")
    return "\n".join(lines)


class ConverterApp:
    def __init__(self, root):
        self.root = root
        self.files = {}
        self.output_dir = default_output_dir()
        self.stop = None
        self.closing = False
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _build_ui(self):
        self.root.title("HWP to PDF 일괄 변환기")
        self.root.geometry("750x650")
        self.root.minsize(500, 300)
        self.root.config(bg=BG_COLOR)

        style = ttk.Style(self.root)
        style.theme_use("clam")
        style.configure("Treeview", font=(FONT_FAMILY, 9), rowheight=25)
        style.configure("Treeview.Heading", font=(FONT_FAMILY, 10, "bold"))

        frame = tk.Frame(self.root, padx=20, pady=20, bg=BG_COLOR)
        frame.pack(fill=tk.BOTH, expand=True)
        tk.Label(
            frame,
            text="HWP / HWPX 파일 일괄 PDF 변환기",
            font=(FONT_FAMILY, 16, "bold"),
            bg=BG_COLOR,
            fg="#333333",
        ).pack(pady=(0, 5))
        tk.Label(
            frame,
            text="한컴오피스 한글이 필요합니다. 한글에서 확인 창이 뜨면 확인해 주세요.",
            font=(FONT_FAMILY, 9),
            bg=BG_COLOR,
            fg="#b91c1c",
        ).pack(pady=(0, 15))

        buttons = tk.Frame(frame, bg=BG_COLOR)
        buttons.pack(fill=tk.X, pady=(0, 10))
        self.setup_buttons = []
        for label, command, side in (
            ("📁 파일 추가", self._select_files, tk.LEFT),
            ("📂 저장 경로 지정", self._select_output_dir, tk.LEFT),
            ("🗑️ 목록 비우기", self._clear_list, tk.RIGHT),
        ):
            button = tk.Button(
                buttons, text=label, command=command, width=15,
                font=(FONT_FAMILY, 10), bg="white", relief="solid", bd=1,
            )
            button.pack(side=side, padx=(0, 10) if side == tk.LEFT else 0)
            self.setup_buttons.append(button)

        self.output_label = tk.Label(
            frame, font=(FONT_FAMILY, 9), bg=BG_COLOR, fg="#0369a1", justify=tk.LEFT, anchor="w",
        )
        self._update_output_label()
        self.output_label.pack(anchor="w", fill=tk.X, pady=(0, 5))
        frame.bind(
            "<Configure>", lambda event: self.output_label.config(wraplength=max(1, event.width - 40)),
        )

        tree_frame = tk.Frame(frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)
        scrollbar = ttk.Scrollbar(tree_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.tree = ttk.Treeview(
            tree_frame, columns=("status", "filename", "path"), show="headings",
            yscrollcommand=scrollbar.set, selectmode="extended",
        )
        for column, title, width, anchor in (
            ("status", "상태", 80, "center"),
            ("filename", "파일명", 250, "w"),
            ("path", "파일 경로", 350, "w"),
        ):
            self.tree.heading(column, text=title)
            self.tree.column(column, width=width, anchor=anchor)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.tree.yview)
        self.tree.drop_target_register(DND_FILES)
        self.tree.dnd_bind("<<Drop>>", self._on_drop_files)

        self.progress = ttk.Progressbar(frame, orient="horizontal", mode="determinate")
        self.progress.pack(pady=(15, 10), fill=tk.X)
        self.convert_button = tk.Button(
            frame, text=START_LABEL, command=self._on_convert, height=2,
            bg=BTN_CONVERT_COLOR, fg="white", font=(FONT_FAMILY, 12, "bold"),
            relief="flat", cursor="hand2",
        )
        self.convert_button.pack(fill=tk.X)

    def _update_output_label(self):
        folder = self.output_dir or "선택 필요"
        self.output_label.config(text=f"저장 폴더: {folder}\n목록에 파일이나 폴더를 끌어 놓으세요.")

    def _add_inputs(self, paths):
        errors = []
        for path in paths:
            for entry in find_input_files(path, errors.append):
                key = os.path.normcase(entry.source)
                if key in self.files:
                    continue
                item = self.tree.insert("", "end", values=("대기", entry.source.name, str(entry.source)))
                self.files[key] = (entry, item)
        if errors:
            messagebox.showwarning(
                "파일 추가", format_errors([str(error) for error in errors]), parent=self.root,
            )

    def _on_drop_files(self, event):
        if self.stop is not None:
            return REFUSE_DROP
        self._add_inputs(self.root.tk.splitlist(event.data))
        return COPY

    def _select_files(self):
        files = filedialog.askopenfilenames(
            title="HWP/HWPX 파일 선택", filetypes=[("HWP/HWPX 파일", ("*.hwp", "*.hwpx"))],
            parent=self.root,
        )
        self._add_inputs(files)

    def _select_output_dir(self):
        folder = filedialog.askdirectory(title="PDF 저장 폴더 선택", parent=self.root)
        if folder:
            self.output_dir = Path(folder)
            self._update_output_label()

    def _clear_list(self):
        self.tree.delete(*self.tree.get_children())
        self.files.clear()
        self.progress.config(value=0)

    def _on_convert(self):
        if self.stop is not None:
            self._request_stop()
            return
        if not self.files:
            messagebox.showwarning("변환할 파일 없음", "HWP/HWPX 파일을 추가해 주세요.", parent=self.root)
            return
        if self.output_dir is None:
            messagebox.showwarning("저장 폴더 필요", "PDF 저장 폴더를 지정해 주세요.", parent=self.root)
            return

        self.batch_files, self.batch_items = zip(*self.files.values())
        self.events = Queue()
        self.counts = Counter()
        self.failures = []
        self.stop = threading.Event()
        for item in self.batch_items:
            self.tree.set(item, "status", "대기")
        self.progress.config(maximum=len(self.batch_files), value=0)
        for button in self.setup_buttons:
            button.config(state=tk.DISABLED)
        self.convert_button.config(text="🛑 변환 중단하기", bg=BTN_STOP_COLOR)

        worker = threading.Thread(
            target=convert_batch,
            args=(self.batch_files, self.output_dir, self.stop, self.events.put),
        )
        try:
            worker.start()
        except RuntimeError as error:
            for item in self.batch_items:
                self.tree.set(item, "status", STATUS_LABELS[Status.SKIPPED])
            self.counts[Status.SKIPPED] = len(self.batch_items)
            self._finish_batch(BatchFinished(f"변환 작업을 시작하지 못했습니다.\n{error}"))
            return
        self.root.after(50, self._poll_conversion)

    def _request_stop(self):
        self.stop.set()
        label = (
            "한글 작업이 끝나면 창을 닫습니다"
            if self.closing else "중지 처리 중…"
        )
        self.convert_button.config(text=label, state=tk.DISABLED)

    def _on_close(self):
        if self.stop is None:
            self.root.destroy()
        else:
            self.closing = True
            self._request_stop()

    def _poll_conversion(self):
        for _ in range(100):
            try:
                update = self.events.get_nowait()
            except Empty:
                break
            if isinstance(update, BatchFinished):
                self._finish_batch(update)
                return
            item = self.batch_items[update.index]
            self.tree.set(item, "status", STATUS_LABELS[update.status])
            if update.status == Status.RUNNING:
                self.tree.see(item)
                continue
            self.counts[update.status] += 1
            if update.status == Status.FAILED:
                self.failures.append(f"{self.batch_files[update.index].source}\n{update.detail}")
            self.progress.config(value=self.counts[Status.SUCCESS] + self.counts[Status.FAILED])
        self.root.after(50, self._poll_conversion)

    def _finish_batch(self, result):
        self.stop = None
        if self.closing:
            self.root.destroy()
            return

        self.convert_button.config(text=START_LABEL, bg=BTN_CONVERT_COLOR, state=tk.NORMAL)
        for button in self.setup_buttons:
            button.config(state=tk.NORMAL)

        lines = [
            f"{STATUS_LABELS[status]} {self.counts[status]}건"
            for status in (Status.SUCCESS, Status.FAILED, Status.STOPPED, Status.SKIPPED)
        ]
        details = [" / ".join(lines)]
        if self.counts[Status.SUCCESS]:
            details.append(f"저장 폴더: {self.output_dir}")
        if self.failures:
            details.append(format_errors(self.failures))
        if result.error:
            details.append(result.error)
        summary = "\n\n".join(details)

        if result.error or (self.failures and not self.counts[Status.SUCCESS]):
            messagebox.showerror("변환 오류", summary, parent=self.root)
        elif self.failures:
            messagebox.showwarning("일부 변환 실패", summary, parent=self.root)
        elif self.counts[Status.STOPPED]:
            messagebox.showinfo("변환 중지", summary, parent=self.root)
        else:
            messagebox.showinfo("변환 완료", summary, parent=self.root)


def main():
    root = TkinterDnD.Tk()
    ConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
