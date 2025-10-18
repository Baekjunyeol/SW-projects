import os
import re
import shutil
import subprocess
from dataclasses import dataclass
from typing import List, Tuple
from tkinter import Tk, filedialog, messagebox



def convert_pdf_to_text(pdf_path: str, output_txt_path: str) -> None:
    os.makedirs(os.path.dirname(os.path.abspath(output_txt_path)), exist_ok=True)

    # 🔒 고정 경로: 여기에 본인의 실제 pdftotext.exe 경로를 정확히 넣으세요
    pdftotext_path = r"C:\Users\시앤피\poppler-24.08.0\Library\bin\pdftotext.exe"

    cmd = [pdftotext_path, "-layout", "-nopgbrk", pdf_path, output_txt_path]

    try:
        subprocess.run(cmd, check=True, capture_output=True)
    except FileNotFoundError:
        messagebox.showerror("오류", "pdftotext 실행파일을 찾을 수 없습니다.\n경로가 올바른지 확인해 주세요.")
        raise
    except subprocess.CalledProcessError as e:
        messagebox.showerror("오류", f"텍스트 변환 실패:\n{e.stderr.decode('utf-8')}")
        raise
@dataclass
class Heading:
    line_index: int
    text: str
    base_num: int
    sub_num: int


def detect_major_headings(lines: List[str]) -> List[Heading]:
    headings = []
    pattern = re.compile(r"^\s*(\d+)(?:-(\d+))?\.\s*(.+)$")
    for idx, line in enumerate(lines):
        match = pattern.match(line)
        if match:
            base = int(match.group(1))
            sub = int(match.group(2)) if match.group(2) else 0
            if base > 2 or sub > 0:
                headings.append(Heading(idx, match.group(0).strip(), base, sub))
    return headings


def split_sections_by_headings(lines: List[str], headings: List[Heading]) -> List[Tuple[Heading, List[str]]]:
    sections = []
    for i, heading in enumerate(headings):
        start = heading.line_index + 1
        end = headings[i + 1].line_index if i + 1 < len(headings) else len(lines)
        sections.append((heading, lines[start:end]))
    return sections


def detect_table_headers(section_lines: List[str]) -> List[str]:
    headers = []
    year_regex = re.compile(r"20\d{2}년?")
    for line in section_lines:
        if "구분" in line and year_regex.search(line):
            headers.append(line.strip())
    return headers


def main():
    root = Tk()
    root.withdraw()
    pdf_path = filedialog.askopenfilename(title="PDF 파일을 선택하세요", filetypes=[("PDF files", "*.pdf")])
    if not pdf_path:
        return

    base_name = os.path.splitext(os.path.basename(pdf_path))[0]
    workdir = os.path.join(os.getcwd(), "out")
    os.makedirs(workdir, exist_ok=True)
    text_path = os.path.join(workdir, base_name + ".txt")

    try:
        convert_pdf_to_text(pdf_path, text_path)
    except Exception:
        return

    with open(text_path, "r", encoding="utf-8", errors="ignore") as f:
        lines = f.readlines()

    headings = detect_major_headings(lines)
    if not headings:
        messagebox.showinfo("결과", "문서에서 대제목을 찾을 수 없습니다.")
        return

    output = []
    output.append("▶ 감지된 대제목:")
    for h in headings:
        output.append(f"  - 행 {h.line_index}: {h.text}")

    sections = split_sections_by_headings(lines, headings)
    output.append("\n▶ 각 섹션의 표 헤더 후보:")
    for h, section_lines in sections:
        headers = detect_table_headers(section_lines)
        output.append(f"\n[{h.text}] (행 {h.line_index + 1}~)")
        if headers:
            for header in headers:
                output.append(f"  • {header}")
        else:
            output.append("  (헤더 후보 없음)")

    # 결과 창 출력
    result_window = Tk()
    result_window.title("PDF 표 구조 분석 결과")

    import tkinter.scrolledtext as st
    txt = st.ScrolledText(result_window, width=120, height=40)
    txt.pack()
    txt.insert("end", "\n".join(output))
    txt.config(state="disabled")
    result_window.mainloop()


if __name__ == "__main__":
    main()

