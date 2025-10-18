# -*- coding: utf-8 -*-
"""
long_backend_preserve_vfinal.py
- LONG PDF 전용(없으면 원본 사용), OCR 미사용
- 표 형식 '그대로' 보존: pdfplumber 2D 행렬을 엑셀에 header=False로 직기록 (가공 0)
- 표 탐지: find_tables(여러 세팅) → 실패 시 extract_tables(여러 세팅)
- 시트명: '대제목__T{번호}'  (세부제목 사용 안 함; 회사명/연·분기 문자열 등 차단)
- 대제목은 페이지 텍스트에서 detect_major_headings로만 잡고, '읽기 순서(페이지→y→x)'에 따른 직전 대제목을 사용
"""

from pathlib import Path
from typing import List, Dict, Tuple, Optional, Set
import re
import pandas as pd
import pdfplumber

# ── 대제목 감지기 (있는 함수만 사용) ─────────────────────────────────────────
try:
    from 대제목_구분기 import detect_major_headings as _detect_external
    def detect_major_headings(lines: List[str]) -> List[str]:
        try:
            res = _detect_external(lines)
            return res if isinstance(res, list) else (res or [])
        except Exception:
            return []
except Exception:
    _PAT_TITLE = re.compile(r"^\s*\d{1,3}(?:[\-–]\d{1,3})?\.\s*\S")
    def detect_major_headings(lines: List[str]) -> List[str]:
        return [ln for ln in lines if _PAT_TITLE.match(str(ln or "").strip())]

# ── 기본 유틸 ────────────────────────────────────────────────────────────────
INVALID_XLSX_SHEET_CHARS = set(':\\/?*[]')

def _probe_pdf(path: str) -> None:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"PDF 없음: {p}")
    with open(p, "rb") as f:
        if not f.read(8).startswith(b"%PDF"):
            raise ValueError(f"정상 PDF가 아님: {p}")

def _sanitize_sheet_component(s: str) -> str:
    s = '' if s is None else str(s)
    s = s.strip().strip("'").strip()
    s = ''.join((' ' if ch in INVALID_XLSX_SHEET_CHARS else ch) for ch in s)
    s = re.sub(r"\s+", ' ', s).strip()
    return s or "sheet"

def _safe_sheet_name(name: str, used: Optional[Set[str]] = None) -> str:
    base = _sanitize_sheet_component(name)
    if len(base) > 31:
        parts, out = base.split(' '), ''
        for w in parts:
            nxt = (out + ' ' + w).strip()
            if len(nxt) > 31: break
            out = nxt
        base = out if out else base[:31]
    if used is None: return base
    nm, k = base, 2
    while nm in used:
        suf = f"_{k}"; keep = 31 - len(suf)
        if keep < 1: keep = 30; suf = "_~"
        nm = base[:keep] + suf; k += 1
    used.add(nm); return nm

# ── 읽기순서(페이지→y→x) 인덱스 ────────────────────────────────────────────
def _linear_pos(page_index: int, y: float, x: float) -> float:
    return page_index * 1_000_000_000.0 + y * 1_000_000.0 + x

def _page_lines(page) -> List[Tuple[str, float, float]]:
    """페이지의 텍스트를 위→아래, 왼→오 순서로 (text, top, left) 리스트화"""
    words = page.extract_words() or []
    words.sort(key=lambda w: (float(w.get("top", 0.0)), float(w.get("x0", 0.0))))
    lines = []; cur=[]; cur_top=None; cur_left=None; last_top=None
    for w in words:
        top=float(w.get("top",0.0)); x0=float(w.get("x0",0.0)); txt=(w.get("text") or "").strip()
        if not txt: continue
        if last_top is None or abs(top-last_top) <= 2.0:
            cur.append(txt); cur_top = top if cur_top is None else min(cur_top, top)
            cur_left = x0 if cur_left is None else min(cur_left, x0)
        else:
            if cur: lines.append((" ".join(cur).strip(), cur_top or last_top, cur_left or 0.0))
            cur=[txt]; cur_top=top; cur_left=x0
        last_top=top
    if cur: lines.append((" ".join(cur).strip(), cur_top or last_top, cur_left or 0.0))
    return lines

def _collect_global_major_positions(pdf) -> List[Tuple[int, float, str, float]]:
    pos=[]
    for pi, page in enumerate(pdf.pages, start=1):
        for text, top, left in _page_lines(page):
            if text and detect_major_headings([text]):
                pos.append((pi, top, text, _linear_pos(pi, top, left)))
    pos.sort(key=lambda t: t[3]); return pos

def _pick_major_global(positions, page_index, y0, x0, last_major=None):
    if not positions: return last_major
    here = _linear_pos(page_index, y0 or 0.0, x0 or 0.0)
    chosen = last_major
    for (_, _, title, lin) in positions:
        if lin <= here: chosen = title
        else: break
    return chosen

# ── (세부제목은 사용 안 함 — 회사/기관/연·분기 등 오검출 방지) ───────────────
# 필요 시 여기에서 화이트리스트 방식으로만 켜도록 설계.

# ── 표 탐지 세팅(강→중→약) ────────────────────────────────────────────────
TABLE_SETTINGS = [
    dict(vertical_strategy="lines", horizontal_strategy="lines",
         intersection_x_tolerance=5, intersection_y_tolerance=5,
         snap_tolerance=3, join_tolerance=3, edge_min_length=10, text_tolerance=2),
    dict(vertical_strategy="lines", horizontal_strategy="text",
         intersection_x_tolerance=7, intersection_y_tolerance=7,
         snap_tolerance=5, join_tolerance=5, edge_min_length=8, text_tolerance=2),
    dict(vertical_strategy="text", horizontal_strategy="text")
]

def _find_table_objects(page):
    """pdfplumber Table 객체를 우선 시도. 없으면 행렬만이라도 확보."""
    # 1) Table 객체
    for st in TABLE_SETTINGS:
        try:
            objs = page.find_tables(table_settings=st) or []
            if objs: return objs, None
        except Exception:
            pass
    # 2) 행렬
    for st in TABLE_SETTINGS:
        try:
            mats = page.extract_tables(table_settings=st) or []
            if mats: return [], mats
        except Exception:
            pass
    return [], []

# ── 메인: 표 '그대로' 엑셀 저장 ─────────────────────────────────────────────
def extract_and_group_by_heading(pdf_path: str, out_xlsx: str) -> str:
    pdf_path = str(Path(pdf_path)); out_xlsx = str(Path(out_xlsx))

    # 조건: 항상 원본 경로 확인
    _probe_pdf(pdf_path)

    # long 우선 사용(없으면 원본)
    p = Path(pdf_path)
    src = p if "long" in p.stem.lower() else p.with_name(p.stem + "_long.pdf")
    if not src.exists(): src = p
    _probe_pdf(str(src))

    buckets: Dict[Tuple[str, int], pd.DataFrame] = {}
    with pdfplumber.open(str(src)) as pdf:
        positions = _collect_global_major_positions(pdf)
        last_major: Optional[str] = None
        table_counters: Dict[str, int] = {}

        for pi, page in enumerate(pdf.pages, start=1):
            objs, mats = _find_table_objects(page)

            if objs:
                for tob in objs:
                    try:
                        mat = tob.extract()  # 2D list
                    except Exception:
                        mat = None
                    if not mat or not any(r for r in mat if r and "".join(str(x or "") for x in r).strip()):
                        continue
                    # 행 길이만 정규화(가공 0)
                    max_len = max(len(r) for r in mat if r is not None)
                    matrix = [(list(r) + [''] * (max_len - len(r))) if r is not None else [''] * max_len
                              for r in mat]
                    df_raw = pd.DataFrame(matrix)

                    try: x0, y0 = float(tob.bbox[0]), float(tob.bbox[1])
                    except Exception: x0, y0 = 0.0, float(page.height)/2.0 if page else 0.0
                    major = _pick_major_global(positions, pi, y0, x0, last_major) or last_major or f"p{pi:02d}"
                    last_major = major

                    table_counters.setdefault(major, 0); table_counters[major] += 1
                    tno = table_counters[major]
                    buckets[(major, tno)] = df_raw

            elif mats:
                for mat in mats:
                    max_len = max(len(r) for r in mat if r is not None)
                    matrix = [(list(r) + [''] * (max_len - len(r))) if r is not None else [''] * max_len
                              for r in mat]
                    df_raw = pd.DataFrame(matrix)

                    x0, y0 = 0.0, float(page.height)/2.0 if page else 0.0  # 근사
                    major = _pick_major_global(positions, pi, y0, x0, last_major) or last_major or f"p{pi:02d}"
                    last_major = major

                    table_counters.setdefault(major, 0); table_counters[major] += 1
                    tno = table_counters[major]
                    buckets[(major, tno)] = df_raw

            else:
                # 표를 전혀 못 찾은 페이지
                continue

    # 엑셀 저장: PDF 1행 = 엑셀 1행 (header=False)
    out = Path(out_xlsx); out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        used: Set[str] = set()
        if buckets:
            # 대제목 번호순 정렬(가능하면 숫자. 또는 숫자-숫자. 기준)
            def _order_key(k):
                major, tno = k
                m = re.match(r"^\s*(\d{1,3}(?:[\-–]\d{1,3})?)\.", str(major))
                num = 999999
                if m:
                    try:
                        part = m.group(1)
                        if '-' in part or '–' in part:
                            a, b = re.split(r"[\-–]", part); num = int(a)*1000 + int(b)
                        else:
                            num = int(part)*1000
                    except Exception:
                        num = 999999
                return (num, tno)

            for (major, tno) in sorted(buckets.keys(), key=_order_key):
                df = buckets[(major, tno)]
                sheet = _safe_sheet_name(f"{major}__T{tno}", used)
                df.to_excel(writer, sheet_name=sheet, index=False, header=False)
        else:
            pd.DataFrame([[]]).to_excel(writer, sheet_name="EMPTY", index=False, header=False)
    return str(out)
