"""사주 데이터 추출 → 엑셀 채우기 GUI 앱."""

import json
import os
import tempfile
import threading
import tkinter as tk
from importlib import resources
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext

from .fill_saju import date_to_excel_serial, fetch_html, fill_excel, parse_saju_data

# 설정 파일 경로
CONFIG_FILE = Path.home() / ".saju_app_config.json"


class SajuApp:
    @staticmethod
    def _load_config():
        """설정 파일에서 저장 경로 불러오기."""
        if CONFIG_FILE.exists():
            try:
                with open(CONFIG_FILE) as f:
                    config = json.load(f)
                    return config.get("output_dir", "")
            except (json.JSONDecodeError, IOError):
                return ""
        return ""

    @staticmethod
    def _save_config(output_dir: str):
        """저장 경로를 설정 파일에 저장."""
        config = {"output_dir": output_dir}
        with open(CONFIG_FILE, "w") as f:
            json.dump(config, f)

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("택일 엑셀 자동화")
        self.root.geometry("700x650")
        self.root.resizable(True, True)

        # 패키지 내부의 템플릿 파일 자동 로드
        template_bytes = resources.files('selectSaju').joinpath('templates/template.xlsx').read_bytes()
        temp_dir = tempfile.gettempdir()
        self.template_path = os.path.join(temp_dir, 'template.xlsx')
        with open(self.template_path, 'wb') as f:
            f.write(template_bytes)

        # 저장 경로 불러오기
        self.output_dir = self._load_config()

        self._build_ui()

    def _build_ui(self):
        # 저장 경로 표시
        frame_output = tk.Frame(self.root)
        frame_output.pack(fill=tk.X, padx=10, pady=(10, 5))

        tk.Label(frame_output, text="저장 폴더:").pack(side=tk.LEFT)
        self.label_output_dir = tk.Label(
            frame_output,
            text=self.output_dir or "(미설정)",
            fg="black",
            wraplength=400,
            justify=tk.LEFT,
        )
        self.label_output_dir.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 5))
        tk.Button(
            frame_output, text="변경", command=self._select_output_dir, width=10
        ).pack(side=tk.LEFT)
        tk.Button(
            frame_output, text="폴더 열기", command=self._open_output_dir, width=10
        ).pack(side=tk.LEFT, padx=(5, 0))

        # 파일명 입력
        frame_filename = tk.Frame(self.root)
        frame_filename.pack(fill=tk.X, padx=10, pady=(5, 5))

        tk.Label(frame_filename, text="저장 파일명 (선택):").pack(side=tk.LEFT)
        self.entry_filename = tk.Entry(frame_filename, width=30)
        self.entry_filename.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(5, 5))
        tk.Label(frame_filename, text="예) 20260307  →  20260307.xlsx").pack(side=tk.LEFT)

        # URL 입력
        frame_url_label = tk.Frame(self.root)
        frame_url_label.pack(fill=tk.X, padx=10, pady=(10, 2))
        tk.Label(frame_url_label, text="URL 입력:").pack(side=tk.LEFT)

        self.text_urls = scrolledtext.ScrolledText(self.root, height=8)
        self.text_urls.pack(fill=tk.BOTH, padx=10, pady=(0, 5), expand=True)

        # 실행 버튼
        frame_btn = tk.Frame(self.root)
        frame_btn.pack(fill=tk.X, padx=10, pady=5)

        self.btn_run = tk.Button(
            frame_btn,
            text="실행",
            command=self._on_run,
            width=20,
            height=2,
            bg="#4CAF50",
            fg="black",
            font=("Arial", 12, "bold"),
        )
        self.btn_run.pack()

        # 로그
        tk.Label(self.root, text="처리 로그:").pack(anchor=tk.W, padx=10, pady=(5, 2))
        self.text_log = scrolledtext.ScrolledText(self.root, height=8, state=tk.DISABLED)
        self.text_log.pack(fill=tk.BOTH, padx=10, pady=(0, 10), expand=True)

    def _open_output_dir(self):
        """저장 폴더를 파일 탐색기로 열기."""
        if self.output_dir and os.path.isdir(self.output_dir):
            os.startfile(self.output_dir)
        else:
            messagebox.showwarning("경고", "저장 폴더가 설정되지 않았거나 존재하지 않습니다.")

    def _select_output_dir(self):
        """저장 폴더 선택."""
        path = filedialog.askdirectory(title="저장할 폴더 선택")
        if path:
            self.output_dir = path
            self._save_config(path)
            self.label_output_dir.config(text=path)
            messagebox.showinfo("성공", "저장 폴더가 설정되었습니다.")

    def _log(self, msg: str):
        self.text_log.config(state=tk.NORMAL)
        self.text_log.insert(tk.END, msg + "\n")
        self.text_log.see(tk.END)
        self.text_log.config(state=tk.DISABLED)

    def _on_run(self):
        if not self.output_dir:
            messagebox.showwarning("경고", "저장 폴더를 먼저 선택해주세요.")
            return

        raw_text = self.text_urls.get("1.0", tk.END).strip()
        urls = [line.strip() for line in raw_text.splitlines() if line.strip()]
        if not urls:
            messagebox.showwarning("경고", "URL을 하나 이상 입력해주세요.")
            return

        # 로그 초기화
        self.text_log.config(state=tk.NORMAL)
        self.text_log.delete("1.0", tk.END)
        self.text_log.config(state=tk.DISABLED)

        self.btn_run.config(state=tk.DISABLED, text="처리 중...")
        thread = threading.Thread(
            target=self._process_urls, args=(urls,), daemon=True
        )
        thread.start()

    def _process_urls(self, urls: list[str]):
        success = 0
        fail = 0

        for i, url in enumerate(urls, 1):
            self.root.after(0, self._log, f"\n[{i}/{len(urls)}] 처리 중: {url}")

            try:
                html = fetch_html(url)
                self.root.after(0, self._log, "  - 페이지 가져오기 완료")

                data = parse_saju_data(html)
                name1 = data.get("name1", "미상")
                name2 = data.get("name2", "미상")
                self.root.after(
                    0, self._log, f"  - 파싱 완료: {name1}, {name2}"
                )

                custom_name = self.entry_filename.get().strip()
                if custom_name:
                    output_name = f"{custom_name}.xlsx"
                else:
                    output_name = f"{name1}_{name2}.xlsx"
                output_path = os.path.join(self.output_dir, output_name)

                # 동일 파일명 존재 시 번호 추가
                if os.path.exists(output_path):
                    base = f"{name1}_{name2}"
                    n = 2
                    while os.path.exists(
                        os.path.join(self.output_dir, f"{base}_{n}.xlsx")
                    ):
                        n += 1
                    output_name = f"{base}_{n}.xlsx"
                    output_path = os.path.join(self.output_dir, output_name)

                fill_excel(self.template_path, output_path, data)

                self.root.after(
                    0, self._log, f"  -> 저장 완료: {output_name}"
                )
                success += 1

            except Exception as e:
                self.root.after(0, self._log, f"  [오류] {e}")
                fail += 1

        summary = f"\n{'='*40}\n완료! 성공: {success}건, 실패: {fail}건"
        self.root.after(0, self._log, summary)
        self.root.after(0, self._finish)

    def _finish(self):
        self.btn_run.config(state=tk.NORMAL, text="실행")


def main():
    root = tk.Tk()
    SajuApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
