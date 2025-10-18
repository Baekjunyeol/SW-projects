# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
from long_backend import extract_and_group_by_heading  # 백엔드 그대로 호출

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF 표 추출기 (대제목×세부제목) - LONG 전용")
        self.geometry("760x220")
        self.resizable(False, False)

        self.pdf_path = tk.StringVar()
        self.out_path = tk.StringVar()

        tk.Label(self, text="PDF 파일").grid(row=0, column=0, padx=8, pady=10, sticky="e")
        tk.Entry(self, textvariable=self.pdf_path, width=74).grid(row=0, column=1, padx=4, pady=10, sticky="w")
        tk.Button(self, text="찾기...", command=self.pick_pdf).grid(row=0, column=2, padx=8, pady=10)

        tk.Label(self, text="출력 엑셀").grid(row=1, column=0, padx=8, pady=10, sticky="e")
        tk.Entry(self, textvariable=self.out_path, width=74).grid(row=1, column=1, padx=4, pady=10, sticky="w")
        tk.Button(self, text="저장위치...", command=self.pick_out).grid(row=1, column=2, padx=8, pady=10)

        self.btn_run = tk.Button(self, text="실행", width=16, command=self.run_extract)
        self.btn_run.grid(row=2, column=1, padx=4, pady=15, sticky="w")
        self.lbl_status = tk.Label(self, text="대기 중", fg="gray")
        self.lbl_status.grid(row=2, column=1, padx=4, pady=15, sticky="e")

    def pick_pdf(self):
        f = filedialog.askopenfilename(title="PDF 선택", filetypes=[("PDF", "*.pdf"), ("모든 파일", "*.*")])
        if not f: return
        # long 전용: 파일명에 long이 없으면 동일폴더의 *_long.pdf 자동 제안
        p = Path(f)
        long_cand = p.with_name(p.stem.replace("_long", "") + "_long.pdf")
        self.pdf_path.set(str(long_cand if long_cand.exists() else p))
        self.out_path.set(Path(f).with_suffix("").as_posix() + "_out.xlsx")

    def pick_out(self):
        f = filedialog.asksaveasfilename(title="엑셀 저장 위치", defaultextension=".xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if not f: return
        self.out_path.set(f)

    def run_extract(self):
        pdf = self.pdf_path.get().strip()
        out = self.out_path.get().strip()
        if not pdf:
            messagebox.showwarning("알림", "PDF 파일을 선택하세요."); return
        if not out:
            out = Path(pdf).with_suffix("").as_posix() + "_out.xlsx"; self.out_path.set(out)

        self.btn_run.config(state="disabled"); self.lbl_status.config(text="실행 중...", fg="blue"); self.update_idletasks()
        try:
            dest = extract_and_group_by_heading(pdf, out)
            self.lbl_status.config(text=f"완료: {dest}", fg="green")
            messagebox.showinfo("완료", f"엑셀 저장됨:\n{dest}")
        except Exception as e:
            self.lbl_status.config(text="오류 발생", fg="red")
            messagebox.showerror("오류", str(e))
        finally:
            self.btn_run.config(state="normal")

if __name__ == "__main__":
    App().mainloop()
