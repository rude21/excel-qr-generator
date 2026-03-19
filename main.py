"""QR 코드 생성기 - 메인 GUI 애플리케이션."""

import ctypes
import os
import sys
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from pathlib import Path

from PIL import Image, ImageTk

from excel_reader import read_urls_from_excel, UrlEntry
from qr_generator import generate_qr_batch, GenerationResult
from url_utils import is_valid_url

# Windows DPI 스케일링 설정 (흐릿한 UI 방지)
try:
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass


class QRGeneratorApp:
    """QR 코드 생성기 GUI 애플리케이션."""

    WINDOW_TITLE = "QR 코드 생성기 v1.0"
    WINDOW_WIDTH = 750
    WINDOW_HEIGHT = 650
    QR_SIZE = 500

    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title(self.WINDOW_TITLE)
        self.root.geometry(f"{self.WINDOW_WIDTH}x{self.WINDOW_HEIGHT}")
        self.root.resizable(False, False)

        # 상태 변수
        self.entries: list[UrlEntry] = []
        self.excel_path = tk.StringVar()
        self.output_path = tk.StringVar()
        self.status_text = tk.StringVar(value="엑셀 파일을 선택해주세요.")
        self.is_generating = False

        self._setup_ui()
        self._center_window()

    def _center_window(self) -> None:
        """윈도우를 화면 중앙에 배치한다."""
        self.root.update_idletasks()
        x = (self.root.winfo_screenwidth() - self.WINDOW_WIDTH) // 2
        y = (self.root.winfo_screenheight() - self.WINDOW_HEIGHT) // 2
        self.root.geometry(f"{self.WINDOW_WIDTH}x{self.WINDOW_HEIGHT}+{x}+{y}")

    def _setup_ui(self) -> None:
        """UI 컴포넌트를 구성한다."""
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # 제목
        title_label = ttk.Label(
            main_frame,
            text=self.WINDOW_TITLE,
            font=('맑은 고딕', 16, 'bold'),
        )
        title_label.pack(pady=(0, 15))

        # 파일 선택 영역
        file_frame = ttk.LabelFrame(main_frame, text="파일 설정", padding=10)
        file_frame.pack(fill=tk.X, pady=(0, 10))

        # 엑셀 파일 선택
        excel_row = ttk.Frame(file_frame)
        excel_row.pack(fill=tk.X, pady=(0, 5))
        ttk.Label(excel_row, text="엑셀 파일:", width=10).pack(side=tk.LEFT)
        ttk.Entry(
            excel_row,
            textvariable=self.excel_path,
            state='readonly',
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(
            excel_row,
            text="찾기",
            command=self._browse_excel,
            width=8,
        ).pack(side=tk.RIGHT)

        # 출력 폴더 선택
        output_row = ttk.Frame(file_frame)
        output_row.pack(fill=tk.X)
        ttk.Label(output_row, text="저장 폴더:", width=10).pack(side=tk.LEFT)
        ttk.Entry(
            output_row,
            textvariable=self.output_path,
            state='readonly',
        ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(
            output_row,
            text="찾기",
            command=self._browse_output,
            width=8,
        ).pack(side=tk.RIGHT)

        # URL 목록 미리보기
        preview_frame = ttk.LabelFrame(main_frame, text="URL 목록 미리보기", padding=10)
        preview_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # Treeview + 스크롤바
        tree_frame = ttk.Frame(preview_frame)
        tree_frame.pack(fill=tk.BOTH, expand=True)

        self.tree = ttk.Treeview(
            tree_frame,
            columns=('number', 'url', 'status'),
            show='headings',
            height=10,
        )
        self.tree.heading('number', text='번호')
        self.tree.heading('url', text='URL')
        self.tree.heading('status', text='상태')
        self.tree.column('number', width=60, anchor=tk.CENTER)
        self.tree.column('url', width=500)
        self.tree.column('status', width=80, anchor=tk.CENTER)

        scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        # 진행률 바
        progress_frame = ttk.Frame(main_frame)
        progress_frame.pack(fill=tk.X, pady=(0, 5))

        self.progress_bar = ttk.Progressbar(
            progress_frame,
            orient=tk.HORIZONTAL,
            mode='determinate',
        )
        self.progress_bar.pack(fill=tk.X)

        # 상태 텍스트
        status_label = ttk.Label(
            main_frame,
            textvariable=self.status_text,
            font=('맑은 고딕', 10),
        )
        status_label.pack(pady=(0, 10))

        # 생성 버튼
        self.generate_btn = ttk.Button(
            main_frame,
            text="QR 코드 생성하기",
            command=self._start_generation,
            style='Accent.TButton',
        )
        self.generate_btn.pack(pady=(0, 5))

        # 스타일 설정
        style = ttk.Style()
        style.configure('Accent.TButton', font=('맑은 고딕', 12, 'bold'))

    def _browse_excel(self) -> None:
        """엑셀 파일을 선택하는 다이얼로그를 연다."""
        if self.is_generating:
            return

        file_path = filedialog.askopenfilename(
            title="엑셀 파일 선택",
            filetypes=[
                ("Excel 파일", "*.xlsx"),
                ("모든 파일", "*.*"),
            ],
        )
        if not file_path:
            return

        self.excel_path.set(file_path)
        self._load_excel(file_path)

    def _browse_output(self) -> None:
        """출력 폴더를 선택하는 다이얼로그를 연다."""
        dir_path = filedialog.askdirectory(title="QR 코드 저장 폴더 선택")
        if dir_path:
            self.output_path.set(dir_path)

    def _load_excel(self, file_path: str) -> None:
        """엑셀 파일을 로드하고 미리보기 테이블에 표시한다."""
        # 기존 항목 초기화
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.entries = []

        try:
            entries, warnings = read_urls_from_excel(file_path)
            self.entries = entries

            for entry in entries:
                valid = is_valid_url(entry.url)
                status = "유효" if valid else "무효"
                self.tree.insert('', tk.END, values=(entry.label, entry.url, status))

            msg = f"{len(entries)}개의 URL을 로드했습니다."
            if warnings:
                msg += f" (경고 {len(warnings)}건)"
                warning_text = "\n".join(warnings)
                messagebox.showwarning("경고", warning_text)

            self.status_text.set(msg)

            # 출력 폴더 자동 설정 (엑셀 파일과 같은 위치)
            if not self.output_path.get():
                default_output = str(Path(file_path).parent / "QR_Output")
                self.output_path.set(default_output)

        except (FileNotFoundError, ValueError) as e:
            messagebox.showerror("오류", str(e))
            self.status_text.set("파일 로드 실패")

    def _start_generation(self) -> None:
        """QR 코드 생성을 시작한다."""
        if self.is_generating:
            return

        if not self.entries:
            messagebox.showwarning("알림", "먼저 엑셀 파일을 선택해주세요.")
            return

        if not self.output_path.get():
            messagebox.showwarning("알림", "저장 폴더를 선택해주세요.")
            return

        self.is_generating = True
        self.generate_btn.configure(state='disabled')
        self.progress_bar['value'] = 0
        self.status_text.set("QR 코드 생성 중...")

        # 스레드 안전: entries 스냅샷과 output_dir을 미리 복사
        entries_snapshot = list(self.entries)
        output_dir = self.output_path.get()

        # 별도 스레드에서 생성 실행 (UI 멈춤 방지)
        thread = threading.Thread(
            target=self._generate_worker,
            args=(entries_snapshot, output_dir),
            daemon=True,
        )
        thread.start()

    def _generate_worker(self, entries: list[UrlEntry], output_dir: str) -> None:
        """백그라운드 스레드에서 QR 코드를 생성한다."""
        try:
            results = generate_qr_batch(
                entries=entries,
                output_dir=output_dir,
                size=self.QR_SIZE,
                progress_callback=self._update_progress,
            )
            self.root.after(0, self._on_generation_complete, results)
        except Exception as e:
            self.root.after(0, self._on_generation_error, str(e))

    def _update_progress(self, current: int, total: int) -> None:
        """진행률을 업데이트한다 (스레드 안전)."""
        percentage = (current / total) * 100
        self.root.after(0, self._set_progress, percentage, current, total)

    def _set_progress(self, percentage: float, current: int, total: int) -> None:
        """UI 스레드에서 프로그레스 바를 업데이트한다."""
        self.progress_bar['value'] = percentage
        self.status_text.set(f"생성 중... {current}/{total}")

    def _on_generation_complete(self, results: list[GenerationResult]) -> None:
        """생성 완료 후 결과를 표시한다."""
        self.is_generating = False
        self.generate_btn.configure(state='normal')
        self.progress_bar['value'] = 100

        success_count = sum(1 for r in results if r.success)
        fail_count = sum(1 for r in results if not r.success)

        # 테이블 상태 업데이트
        for idx, item in enumerate(self.tree.get_children()):
            if idx < len(results):
                result = results[idx]
                status = "완료" if result.success else "실패"
                values = self.tree.item(item)['values']
                self.tree.item(item, values=(values[0], values[1], status))

        self.status_text.set(
            f"완료! 성공: {success_count}건, 실패: {fail_count}건"
        )

        # 결과 요약 메시지
        msg = f"QR 코드 생성이 완료되었습니다.\n\n"
        msg += f"성공: {success_count}건\n"
        msg += f"실패: {fail_count}건\n"
        msg += f"\n저장 위치: {self.output_path.get()}"

        if fail_count > 0:
            msg += "\n\n실패한 항목:\n"
            for r in results:
                if not r.success:
                    msg += f"  - {r.label}: {r.error_message}\n"

        messagebox.showinfo("생성 완료", msg)

        # 출력 폴더 열기 확인
        if success_count > 0:
            if messagebox.askyesno("폴더 열기", "저장 폴더를 열까요?"):
                try:
                    os.startfile(self.output_path.get())
                except OSError as e:
                    messagebox.showerror("오류", f"폴더를 열 수 없습니다:\n{e}")

    def _on_generation_error(self, error_msg: str) -> None:
        """생성 중 오류 발생 시 처리한다."""
        self.is_generating = False
        self.generate_btn.configure(state='normal')
        self.progress_bar['value'] = 0
        self.status_text.set("오류 발생")
        messagebox.showerror("오류", f"QR 코드 생성 중 오류가 발생했습니다:\n{error_msg}")

    def run(self) -> None:
        """애플리케이션을 실행한다."""
        self.root.mainloop()


def main() -> None:
    """프로그램 진입점."""
    app = QRGeneratorApp()
    app.run()


if __name__ == '__main__':
    main()
