# pdf_table_extract_v7_gui.py
# 표 추출/정리: 로컬(pdfplumber, v7 파이프라인)
# 대제목 구분: 대제목_구분기.detect_major_headings(lines) "있는 함수만" 사용
from pathlib import Path
import threading, traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import re
import pandas as pd
import pdfplumber

# ✅ 대제목_구분기에서 "있는 함수"만 임포트: detect_major_headings(lines)
from 대제목_구분기 import detect_major_headings

# ===================== v7: utils =====================
TARGET_NONYEAR_TOKENS = ["정원", "현원", "남성", "여성", "합계"]

def normalize_text(x: object) -> str:
    s = "" if pd.isna(x) else str(x)
    return s.replace("\n", "").strip().strip('"').strip("'")

def make_unique(cols):
    seen, out = {}, []
    for c in cols:
        base = str(c) if c not in (None, "", " ") else "col"
        if base not in seen:
            seen[base] = 0; out.append(base)
        else:
            seen[base] += 1; out.append(f"{base}_{seen[base]}")
    return out

def drop_empty_columns(df: pd.DataFrame) -> pd.DataFrame:
    def col_all_blank(s: pd.Series) -> bool:
        return s.isna().all() or (s.astype(str).str.strip() == "").all()
    keep = [not col_all_blank(df[c]) for c in df.columns]
    return df.loc[:, keep]

def drop_spacers_strict(df: pd.DataFrame, blank_thresh=0.90, digit_max=0.10) -> pd.DataFrame:
    keep_cols = []
    for c in df.columns:
        s = df[c].astype(str)
        blanks = (s.str.strip() == "").mean()
        digits = s.str.count(r"\d").sum() / max(len(s), 1)
        is_ph = bool(re.match(r"^col\d+(_\d+)?$", str(c)))
        if (blanks >= blank_thresh and digits <= digit_max) or (is_ph and blanks >= 0.80):
            continue
        keep_cols.append(c)
    return df.loc[:, keep_cols]

def compact_adjacent_placeholders(df: pd.DataFrame) -> pd.DataFrame:
    cols, drop = list(df.columns), set()
    for i in range(len(cols) - 1):
        c1, c2 = cols[i], cols[i+1]
        if re.match(r"^col\d+(_\d+)?$", str(c1)) and re.match(r"^col\d+(_\d+)?$", str(c2)):
            s1 = df[c1].astype(str).str.strip(); s2 = df[c2].astype(str).str.strip()
            if (s1 == "").mean() >= 0.85 and (s2 == "").mean() >= 0.85:
                drop.add(c2)
    if drop:
        df = df.drop(columns=list(drop), errors="ignore")
    return df

def drop_placeholder_lowinfo(df: pd.DataFrame, blank_thr=0.60) -> pd.DataFrame:
    keep = []
    for c in df.columns:
        if isinstance(c, str) and c.startswith("col"):
            s = df[c].astype(str).str.strip()
            if (s == "").mean() >= blank_thr and s[s != ""].nunique() <= 1:
                continue
        keep.append(c)
    return df.loc[:, keep]

def drop_placeholder_between_semantics(df: pd.DataFrame) -> pd.DataFrame:
    cols, drop_cols = list(df.columns), []
    def is_year(c): return isinstance(c, str) and re.match(r"^20\d{2}년(\(\d/4분기\))?$", c)
    def is_tok(c):  return isinstance(c, str) and c in TARGET_NONYEAR_TOKENS
    for i, c in enumerate(cols):
        if not (isinstance(c, str) and c.startswith("col")): continue
        left = cols[i-1] if i-1 >= 0 else None
        right = cols[i+1] if i+1 < len(cols) else None
        if (left and (is_year(left) or is_tok(left))) and (right and (is_year(right) or is_tok(right))):
            drop_cols.append(c)
    return df.drop(columns=drop_cols, errors="ignore")

def merge_split_quarter_headers(df: pd.DataFrame) -> pd.DataFrame:
    cols = list(df.columns); i = 0
    while i < len(cols) - 1:
        left, right = cols[i], cols[i+1]
        if re.match(r"^20\d{2}년$", str(left)) and re.match(r"^\(\d/4분기\)$", str(right)):
            new_name = f"{left}{right}"
            if (df[left].astype(str).str.strip() == "").mean() >= 0.80:
                df[left] = df[right]
            df = df.drop(columns=[right]).rename(columns={left: new_name})
            cols = list(df.columns)
        else:
            i += 1
    return df

def looks_like_header(row_vals) -> bool:
    joined = " ".join([normalize_text(v) for v in row_vals])
    if "구분" not in joined: return False
    if len(re.findall(r"20\d{2}\s*년(?!\s*\d{1,2}\s*월)", joined)) >= 2: return True
    return sum(1 for t in TARGET_NONYEAR_TOKENS if t in joined) >= 2

def is_data_table(raw_df: pd.DataFrame) -> bool:
    for i in range(min(8, len(raw_df))):
        if looks_like_header(raw_df.iloc[i].tolist()):
            return True
    return False

def filter_rows(df: pd.DataFrame) -> pd.DataFrame:
    year_cols = [c for c in df.columns if re.match(r"20\d{2}\s*년", str(c))]
    meta_patterns = [r"기관\s*공시", r"기준일", r"제출일", r"담당자명", r"부서명", r"전화번호"]
    phone_re = re.compile(r"\b\d{2,3}-\d{3,4}-\d{4}\b")
    def keep(row):
        cols = [c for c in df.columns if c not in ("섹션", "단위")]
        text = " ".join(str(row[c]) for c in cols)
        if any(re.search(p, text) for p in meta_patterns) or phone_re.search(text): return False
        if year_cols and not any(re.search(r"\d", str(row[c])) for c in year_cols): return False
        return True
    out = df[df.apply(keep, axis=1)].reset_index(drop=True)

    if "구분" in out.columns:
        def not_echo(row):
            if str(row["구분"]).strip() == "구분": return False
            if year_cols:
                if sum(1 for c in year_cols if str(row[c]).strip().endswith("년")) >= max(1, len(year_cols)//2):
                    return False
            else:
                if sum(1 for t in TARGET_NONYEAR_TOKENS if t in " ".join(str(v) for v in row.values)) >= 2:
                    return False
            return True
        out = out[out.apply(not_echo, axis=1)].reset_index(drop=True)
    return out

def tidy_table(df_raw: pd.DataFrame) -> pd.DataFrame:
    df = df_raw.applymap(normalize_text)
    df = df[~(df.apply(lambda r: "".join(r.values.tolist()).strip() == "", axis=1))].reset_index(drop=True)

    # (단위: ~) 행 제거 + 값 보존
    drop_idx, unit_value = [], None
    for ridx, row in df.iterrows():
        nonempty = [c for c in row.values.tolist() if c != ""]
        if not nonempty: continue
        m = re.search(r"\(단위[:：]?\s*([^)]+)\)", " ".join(nonempty))
        if m: unit_value = m.group(1).strip(); drop_idx.append(ridx)
    if drop_idx: df = df.drop(index=drop_idx).reset_index(drop=True)

    # 헤더 감지
    header_idx = None
    for i in range(min(8, len(df))):
        if looks_like_header(df.iloc[i].tolist()):
            header_idx = i; break
    if header_idx is not None:
        header = [h if h else f"col{j+1}" for j, h in enumerate(df.iloc[header_idx].tolist())]
        header = make_unique([h.replace(" ", "") for h in header])
        df = df.iloc[header_idx + 1:].reset_index(drop=True)
        df.columns = header
    else:
        df.columns = [f"col{j+1}" for j in range(df.shape[1])]

    # 열 정리
    df = merge_split_quarter_headers(df)
    df = drop_empty_columns(df)
    df = drop_spacers_strict(df, 0.90, 0.10)
    df = compact_adjacent_placeholders(df)
    df = drop_placeholder_lowinfo(df)
    df = drop_placeholder_between_semantics(df)

    # 단위 컬럼
    if unit_value: df["단위"] = unit_value

    # "2025년(1/4분기)" 표준화
    rename_map = {}
    for c in df.columns:
        new_c = re.sub(r"(20\d{2})\s*년\s*\(?\s*(1/4|2/4|3/4|4/4)\s*분기\)?", r"\1년(\2분기)", c)
        rename_map[c] = new_c.replace(" ", "")
    df = df.rename(columns=rename_map)

    # 행 필터
    return filter_rows(df)

def safe_sheet_name(name: str) -> str:
    return name[:31].rstrip().strip("'")

# ===================== Heading from "대제목_구분기" =====================
def build_page_heading_map_with_module(pdf_path: str) -> dict[int, str]:
    """
    대제목_구분기의 detect_major_headings(lines)를 쓰되,
    과필터로 '진짜 대제목'이 잘리는 걸 방지하기 위해 점진적 완화 + 백업 규칙 적용.
    """
    import statistics
    page2heading, last_seen = {}, None
    EXCLUDE_RE = re.compile(r"(비고|단위|구분|천원|[%])")

    def find_heading_for_page(page) -> str | None:
        chars = page.chars or []
        # 0) chars 없으면 텍스트 기반으로 그대로 시도
        if not chars:
            text = page.extract_text(x_tolerance=1) or ""
            lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
            hs = detect_major_headings(lines)
            if hs:
                last_obj = hs[-1]
                return getattr(last_obj, "text", None) if hasattr(last_obj, "text") else str(last_obj)
            return None

        # 공통 통계
        page_h = float(page.height)
        sizes = [float(c.get("size", 0)) for c in chars if c.get("size") is not None]
        med = statistics.median(sizes) if sizes else 0.0
        p75 = statistics.quantiles(sizes, n=4)[2] if sizes and len(sizes) >= 4 else med

        # 라인 클러스터링
        rows = {}
        for c in chars:
            top = c.get("top")
            if top is None:
                continue
            ykey = round(float(top), 1)
            rows.setdefault(ykey, []).append(c)

        # 라인→(y, avg_size, text)
        lines_info = []
        for y, row_chars in rows.items():
            row_sorted = sorted(row_chars, key=lambda cc: float(cc.get("x0", cc.get("x", 0.0))))
            text = "".join(cc.get("text", "") for cc in row_sorted).strip()
            if not text:
                continue
            avg_size_vals = [float(cc.get("size", 0)) for cc in row_chars if cc.get("size") is not None]
            avg_size = (sum(avg_size_vals) / len(avg_size_vals)) if avg_size_vals else 0.0
            lines_info.append((y, avg_size, text))

        # 상단 기준/폰트 기준을 단계적으로 완화
        passes = [
            # (상단 컷, 폰트 마진, 설명)
            (0.25, max(med + 1.0, p75 - 0.3), "pass1"),  # 엄격
            (0.45, max(med + 0.5, p75 - 0.6), "pass2"),  # 보통
            (0.60, med,                    "pass3"),      # 완화
        ]

        for top_frac, min_size, _tag in passes:
            cand_lines = [
                t for (y, avg_sz, t) in lines_info
                if (y <= page_h * top_frac) and (avg_sz >= min_size) and (not EXCLUDE_RE.search(t))
            ]
            if not cand_lines:
                continue
            # 이 후보들만 대제목 규칙에 넣어본다
            hs = detect_major_headings(cand_lines)
            if hs:
                last_obj = hs[-1]
                return getattr(last_obj, "text", None) if hasattr(last_obj, "text") else str(last_obj)

        # 최종 백업: 페이지 내 모든 라인에서 '대제목 규칙' 매칭되는 것만 골라
        # 화면 '상단에 더 가까운(y가 작은) 것'을 선택
        candidates = []
        for y, avg_sz, t in lines_info:
            if EXCLUDE_RE.search(t):
                continue
            # 한 줄만 넣어도 구분기가 True면 후보
            hs = detect_major_headings([t])
            if hs:
                candidates.append((y, t, avg_sz))
        if candidates:
            candidates.sort(key=lambda x: x[0])  # y 오름차순(상단 우선)
            return candidates[0][1]  # 텍스트

        return None

    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages, start=1):
            h = find_heading_for_page(page)
            if h:
                last_seen = h
            page2heading[i] = last_seen or f"p{i:02d}"

    return page2heading


# ===================== Extract + Group-by-Heading =====================
def extract_and_group_by_heading(pdf_path: str, out_xlsx: str) -> str:
    pdf_path = str(Path(pdf_path))
    out_xlsx = str(Path(out_xlsx))

    # 1) 대제목 맵: 대제목_구분기의 함수만 사용
    page2heading = build_page_heading_map_with_module(pdf_path)

    # 2) 표 추출/정리(v7 로컬)
    buckets: dict[str, list[pd.DataFrame]] = {}
    with pdfplumber.open(pdf_path) as pdf:
        for pi, page in enumerate(pdf.pages, start=1):
            # 기본: 선 기반, 실패 시 텍스트 기반
            settings = {
                "vertical_strategy": "lines", "horizontal_strategy": "lines",
                "intersection_x_tolerance": 5, "intersection_y_tolerance": 5,
                "snap_tolerance": 3, "join_tolerance": 3, "edge_min_length": 15,
                "text_tolerance": 2,
            }
            tables = page.extract_tables(table_settings=settings) or []
            if not tables:
                settings_alt = {"vertical_strategy": "text", "horizontal_strategy": "text"}
                tables = page.extract_tables(table_settings=settings_alt) or []

            heading = page2heading.get(pi, f"p{pi:02d}") or f"p{pi:02d}"

            for ti, table in enumerate(tables, start=1):
                max_len = max(len(r) for r in table) if table else 0
                norm = [(r + [''] * (max_len - len(r))) for r in table]
                raw_df = pd.DataFrame(norm)
                if not is_data_table(raw_df): continue
                df = tidy_table(raw_df)
                if df.empty: continue
                buckets.setdefault(heading, []).append(df)

    # 3) 시트 저장 (한 시트 = 한 대제목, 표만)
    if not buckets:
        pd.DataFrame().to_excel(out_xlsx, index=False); return out_xlsx

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        used = set()
        for hd, dfs in buckets.items():
            sname = safe_sheet_name(hd)
            name, k = sname, 2
            while name in used:
                name = safe_sheet_name(sname[:(31-len(f'_{k}'))] + f"_{k}"); k += 1
            used.add(name)
            pd.concat(dfs, ignore_index=True, sort=False).to_excel(writer, sheet_name=name, index=False)
    return out_xlsx

# ===================== GUI =====================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PDF 표 추출(v7, 로컬) + 대제목 시트 구성(구분기 함수 사용)")
        self.geometry("760x480")

        frm = ttk.Frame(self, padding=10); frm.pack(fill="x")
        ttk.Label(frm, text="PDF 파일").grid(row=0, column=0, sticky="w")
        self.pdf_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.pdf_var, width=72).grid(row=0, column=1, sticky="we", padx=6)
        ttk.Button(frm, text="찾기", command=self.pick_pdf).grid(row=0, column=2)

        ttk.Label(frm, text="출력 엑셀").grid(row=1, column=0, sticky="w", pady=(6,0))
        self.out_var = tk.StringVar()
        ttk.Entry(frm, textvariable=self.out_var, width=72).grid(row=1, column=1, sticky="we", padx=6, pady=(6,0))
        ttk.Button(frm, text="저장위치", command=self.pick_out).grid(row=1, column=2, pady=(6,0))
        frm.columnconfigure(1, weight=1)

        run_frm = ttk.Frame(self, padding=(10,0)); run_frm.pack(fill="x")
        self.run_btn = ttk.Button(run_frm, text="실행", command=self.run_clicked); self.run_btn.pack(side="left")
        self.pb = ttk.Progressbar(run_frm, mode="indeterminate"); self.pb.pack(side="left", fill="x", expand=True, padx=10)

        log_frm = ttk.Frame(self, padding=10); log_frm.pack(fill="both", expand=True)
        self.log = tk.Text(log_frm, wrap="word"); self.log.pack(fill="both", expand=True)
        self.log_insert("PDF 선택 → 실행 (시트명=대제목, 표만 포함)\n")

    def log_insert(self, msg: str):
        self.log.insert("end", msg + "\n"); self.log.see("end"); self.update_idletasks()

    def pick_pdf(self):
        path = filedialog.askopenfilename(title="PDF 선택", filetypes=[("PDF Files","*.pdf")])
        if path:
            self.pdf_var.set(path)
            if not self.out_var.get():
                self.out_var.set(Path(path).with_suffix("").as_posix() + "_v7_headed.xlsx")

    def pick_out(self):
        path = filedialog.asksaveasfilename(title="엑셀 저장", defaultextension=".xlsx",
                                            filetypes=[("Excel Files","*.xlsx")])
        if path: self.out_var.set(path)

    def run_clicked(self):
        pdf = self.pdf_var.get().strip()
        out = self.out_var.get().strip() or (Path(pdf).with_suffix("").as_posix() + "_v7_headed.xlsx")
        self.out_var.set(out)
        if not pdf:
            messagebox.showwarning("확인", "PDF 파일을 선택하세요."); return

        self.run_btn.config(state="disabled"); self.pb.start(10)
        self.log_insert(f"📥 시작: {pdf}")

        def worker():
            try:
                saved = extract_and_group_by_heading(pdf, out)
                self.log_insert("✅ 완료: " + saved)
                messagebox.showinfo("완료", f"저장: {saved}")
            except PermissionError:
                tb = traceback.format_exc()
                self.log_insert("❌ 오류: PermissionError (엑셀 파일 닫혀있는지 확인)")
                self.log_insert(tb)
                messagebox.showerror("오류", "엑셀 파일이 열려 있으면 저장이 안 됩니다. 닫고 다시 실행하세요.\n\n" + tb)
            except Exception as e:
                tb = traceback.format_exc()
                self.log_insert("❌ 오류: " + repr(e)); self.log_insert(tb)
                messagebox.showerror("오류", f"{repr(e)}\n\n{tb}")
            finally:
                self.pb.stop(); self.run_btn.config(state="normal")

        threading.Thread(target=worker, daemon=True).start()

if __name__ == "__main__":
    App().mainloop()
