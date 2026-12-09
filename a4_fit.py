# -*- coding: utf-8 -*-
"""
수행평가 강의실별 일람표(나이스 엑셀) → A4 한 장 (+ 필요할 때만 서명용 가림판 PDF)

사용법
  python a4_fit.py 파일.xlsx [파일2.xlsx ...]      # 같은 폴더에 결과 저장
  python a4_fit.py                                  # 파일 선택 창이 뜸
옵션
  --rows 28        줄 높이를 맞출 학생 수(기본 28). 학생이 이보다 많으면 실제 수로 맞춤
  --outdir 폴더    결과 저장 폴더(기본: 원본과 같은 폴더)
  --note-mm 50     비고 칸 폭(mm, 기본 50). 크게 주면 남는 폭까지 최대로 늘어남
  (기본)           가림판을 만들지 않음. 줄 높이는 한 장 돌려 쓰기 가림판에 맞춰 고정
  --mask flip      가림판도 만듦: A4 한 장을 앞번호는 그대로, 뒷번호는 180° 돌려 사용
  --mask long      가림판도 만듦: A4 두 장 이어 붙이기(줄 높이 제한 없음)

결과
  <원본이름>_A4.xlsx     : 빈 열·빈 행 제거, 점수 칸 최소화, 비고 칸 50mm(조절 가능), A4 1쪽(배율 100%)
  <원본이름>_A4.pdf      : Excel로 뽑은 인쇄용 PDF(이 PDF의 줄 간격을 실측해 가림판을 만듦)
  <원본이름>_가림판.pdf  : --mask 를 줬을 때만. 점선 창을 오려 쓰는 가림판(창 높이 = 실측 줄 높이)
                           한 번 만들어 오려 두면 다음 일람표에도 계속 쓸 수 있음
  ※ 둘 다 '실제 크기(100%)'로 인쇄. 일람표는 xlsx보다 PDF로 인쇄하는 것이 정확함

필요 패키지: openpyxl, pymupdf, pywin32(Excel 실측 보정), pillow(글자 폭 측정, 없으면 어림값)
"""
import argparse
import math
import os
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------- 설정값
PAPER_W_MM, PAPER_H_MM = 210.0, 297.0
MARGIN_MM = dict(left=10.0, right=10.0, top=10.0, bottom=10.0)
WIDTH_SAFETY = 0.96          # 엑셀 열 너비 오차 대비, 가로 폭을 4% 남김
HEIGHT_SAFETY_PT = 12        # 세로 여유(pt)
MAX_ROW_PT = 30.0            # 학생 줄 최대 높이(10.6mm)
NOTE_MM = 50.0               # 비고 칸 폭(mm). 남는 폭은 표 양옆 여백이 됨

FONT_NAME = "굴림"
TITLE_PT, INFO_PT, HEAD_PT, DATA_PT, NUM_PT, SUM_PT = 18, 10, 8, 10, 9, 9

PT_PER_MM = 72 / 25.4
THIN = Side(style="thin")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


# ---------------------------------------------------------------- 글자 폭 측정
_font_cache = {}


def text_mm(text, pt, bold=False):
    """글자열 폭(mm). 굴림 폰트로 실측, 실패 시 어림값."""
    text = str(text)
    try:
        from PIL import ImageFont
        key = bold
        if key not in _font_cache:
            path = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts", "gulim.ttc")
            _font_cache[key] = ImageFont.truetype(path, 1000)
        w = _font_cache[key].getlength(text)  # 1000pt 기준
        return w / 1000 * pt / PT_PER_MM * (1.06 if bold else 1.0)
    except Exception:
        units = sum(1.0 if ord(ch) > 0x2E80 else 0.5 for ch in text)
        return units * pt / PT_PER_MM


def mm_to_colwidth(mm):
    """mm → 엑셀 열 너비(기본 글꼴 Calibri 11, 최대 숫자폭 7px 기준)."""
    px = mm / 25.4 * 96
    return round(px / 7, 2)


def snap_pt(pt, up=True):
    """행 높이를 0.75pt(=1px) 단위로 맞춤. 화면·인쇄 높이가 어긋나지 않게."""
    f = math.ceil if up else math.floor
    return f(pt / 0.75 - 1e-9) * 0.75


def fmt_value(v, number_format):
    if isinstance(v, (int, float)) and "0.00" in (number_format or ""):
        return f"{v:,.2f}"
    return "" if v is None else str(v)


# ---------------------------------------------------------------- 원본 읽기
def merged_end_col(ws, row, col):
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col == col:
            return rng.max_col
    return col


def read_source(path):
    wb = openpyxl.load_workbook(path)
    ws = wb.active

    header_row = None
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip() == "비고":
                header_row = c.row
                break
        if header_row:
            break
    if not header_row:
        raise ValueError("'비고' 머리글을 찾지 못했습니다. 나이스 일람표 형식이 맞는지 확인하세요.")

    # 머리글 블록(시작열, 끝열, 제목)
    starts = [c.column for c in ws[header_row] if c.value not in (None, "")]
    blocks = []
    for i, col in enumerate(starts):
        end = merged_end_col(ws, header_row, col)
        if end == col and i + 1 < len(starts):
            end = starts[i + 1] - 1
        blocks.append(dict(col=col, end=end, label=str(ws.cell(header_row, col).value).strip()))

    def find(word):
        for b in blocks:
            if word in b["label"].replace(" ", ""):
                return b
        return None

    num_b, name_b, total_b, note_b = find("번호"), find("성명"), find("합계"), find("비고")
    if not (num_b and name_b and note_b):
        raise ValueError("번호/성명/비고 열을 찾지 못했습니다.")
    items = [b for b in blocks if b not in (num_b, name_b, total_b, note_b)]
    value_cols = items + ([total_b] if total_b else [])

    # 머리글 위 정보(날짜, 제목, 학년도, 교과목/교사)
    top_lines = []
    for r in range(1, header_row):
        parts = []
        for c in ws[r]:
            if c.value not in (None, ""):
                parts.append(dict(text=str(c.value).strip(),
                                  align=c.alignment.horizontal or "left",
                                  size=c.font.sz or 10, bold=bool(c.font.b)))
        if parts:
            top_lines.append(parts)

    # 학생 줄 / 합계 줄
    students, summaries = [], []
    r = header_row + 1
    while r <= ws.max_row:
        key = ws.cell(r, num_b["col"]).value
        if key in (None, ""):
            break
        cell = lambda b: ws.cell(r, b["col"])
        rec = dict(
            num=key,
            name=cell(name_b).value,
            values=[(cell(b).value, cell(b).number_format) for b in value_cols],
            note=cell(note_b).value,
            note_fmt=cell(note_b).number_format,
        )
        is_student = isinstance(key, (int, float)) or re.fullmatch(r"[\d\s/\-]+", str(key))
        (students if is_student else summaries).append(rec)
        r += 1

    # 바닥글(쪽 번호, 학교명)
    footer_text, page_parts = "", []
    for rr in range(r, ws.max_row + 1):
        for c in ws[rr]:
            v = c.value
            if v in (None, ""):
                continue
            if isinstance(v, (int, float)) or str(v).strip() == "/":
                page_parts.append(str(v).strip() if not isinstance(v, float) else str(int(v)))
            else:
                footer_text = str(v).strip()
    page_text = " ".join(page_parts)

    return dict(
        top_lines=top_lines,
        num_label=num_b["label"], name_label=name_b["label"],
        value_labels=[b["label"] for b in value_cols],
        note_label=note_b["label"],
        students=students, summaries=summaries,
        footer_text=footer_text, page_text=page_text,
    )


# ---------------------------------------------------------------- 배치 계산
def wrap_lines(label, width_mm, pt):
    """머리글이 주어진 폭에서 몇 줄이 되는지(명시적 줄바꿈 + 자동 줄바꿈)."""
    n = 0
    for line in str(label).split("\n"):
        w = text_mm(line, pt)
        n += max(1, math.ceil(w / max(width_mm, 1)))
    return n


def plan_layout(src, rows_for, wscale=1.0, hscale=1.0, row_cap_mm=None, shrink=1.0, note_mm=NOTE_MM):
    """
    인쇄될 실제 크기(mm, pt)를 기준으로 배치를 정하고, 엑셀에 넣을 값으로 바꾼다.
    wscale = 인쇄폭/계산폭, hscale = 인쇄높이/설정높이  (Excel로 한 번 뽑아 실측한 비율)
    """
    printable_w = PAPER_W_MM - MARGIN_MM["left"] - MARGIN_MM["right"]
    pad = 2.6  # 칸 안쪽 여백(mm)

    def need(texts, pt, lo, hi=None):
        w = max([text_mm(t, pt) for t in texts if t not in ("", None)] or [0]) + pad
        w = max(w, lo)
        return min(w, hi) if hi else w

    num_w = need([src["num_label"]], HEAD_PT, 8.5)
    num_w = max(num_w, need([s["num"] for s in src["students"]], NUM_PT, 8.5))
    name_w = need([src["name_label"]] + [s["name"] for s in src["students"]], DATA_PT, 18.0, 30.0)
    sum_label_w = need([s["num"] for s in src["summaries"]], SUM_PT, 0)
    if num_w + name_w < sum_label_w:
        name_w = sum_label_w - num_w

    value_ws = []
    for i, label in enumerate(src["value_labels"]):
        longest_line = max(text_mm(l, HEAD_PT) for l in label.split("\n")) + pad
        data = [fmt_value(v, f) for s in src["students"] + src["summaries"] for v, f in [s["values"][i]]]
        data_w = need(data, DATA_PT, 0)
        value_ws.append(min(max(longest_line, data_w, 12.0), 21.0))

    fixed_w = num_w + name_w + sum(value_ws)
    note_w = min(printable_w * WIDTH_SAFETY * shrink - fixed_w, note_mm)
    if note_w < 30:
        raise ValueError(f"비고 칸이 너무 좁아집니다({note_w:.1f}mm). 평가 항목이 너무 많습니다.")

    widths = [num_w, name_w] + value_ws + [note_w]          # 인쇄 목표(mm)
    colwidths = [mm_to_colwidth(w / wscale) for w in widths]  # 엑셀 값
    labels = [src["num_label"], src["name_label"]] + src["value_labels"] + [src["note_label"]]
    head_lines = max(wrap_lines(l, w - pad, HEAD_PT) for l, w in zip(labels, widths))

    def set_h(printed_pt, up=True):
        return snap_pt(printed_pt / hscale, up)

    # 세로(설정값). 인쇄값 = 설정값 * hscale
    top_heights = []
    for parts in src["top_lines"]:
        size = TITLE_PT if max(p["size"] for p in parts) >= 14 else INFO_PT
        top_heights.append(set_h(size * 1.45 + 2))
    gap = set_h(4.5)
    head_h = set_h(head_lines * HEAD_PT * 1.28 + 5)
    sum_h = set_h(SUM_PT * 1.6 + 2)
    foot_h = set_h(INFO_PT * 1.6)

    usable_pt = (PAPER_H_MM - MARGIN_MM["top"] - MARGIN_MM["bottom"]) * PT_PER_MM
    fixed_printed = (sum(top_heights) + gap + head_h + sum_h * len(src["summaries"]) + foot_h) * hscale
    n = max(rows_for, len(src["students"]))
    row_target = (usable_pt - fixed_printed - HEIGHT_SAFETY_PT) / n
    row_target = min(row_target, MAX_ROW_PT)
    if row_cap_mm:
        row_target = min(row_target, row_cap_mm * PT_PER_MM)
    row_h = set_h(row_target, up=False)
    if row_h * hscale < 15:
        raise ValueError("학생 수가 너무 많아 한 장에 들어가지 않습니다.")

    return dict(widths=widths, colwidths=colwidths, labels=labels, top_heights=top_heights, gap=gap,
                head_h=head_h, sum_h=sum_h, foot_h=foot_h, row_h=row_h,
                row_printed_mm=row_h * hscale / PT_PER_MM)


# ---------------------------------------------------------------- 엑셀 쓰기
def write_xlsx(src, lay, out_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "일람표"
    ncol = len(lay["widths"])
    note_col = ncol
    total_w = sum(lay["widths"])

    for i, w in enumerate(lay["colwidths"], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def font(pt, bold=False):
        return Font(name=FONT_NAME, size=pt, bold=bold)

    def put(r, c1, c2, value, pt, align, bold=False, border=False, fmt=None, wrap=False):
        if c2 > c1:
            ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
        cell = ws.cell(r, c1, value)
        cell.font = font(pt, bold)
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
        if fmt:
            cell.number_format = fmt
        if border:
            for c in range(c1, c2 + 1):
                ws.cell(r, c).border = BOX
        return cell

    r = 1
    # 머리글 위 정보
    half = max(2, round(ncol / 2))
    for parts, h in zip(src["top_lines"], lay["top_heights"]):
        ws.row_dimensions[r].height = h
        big = max(p["size"] for p in parts) >= 14
        pt = TITLE_PT if big else INFO_PT
        if len(parts) == 1:
            p = parts[0]
            put(r, 1, ncol, p["text"], pt, p["align"] if p["align"] in ("left", "right", "center") else "left", bold=big)
        else:
            left = [p for p in parts if p["align"] != "right"]
            right = [p for p in parts if p["align"] == "right"]
            if left:
                put(r, 1, half, "   ".join(p["text"] for p in left), pt, "left", bold=big)
            if right:
                put(r, half + 1, ncol, "   ".join(p["text"] for p in right), pt, "right", bold=big)
        r += 1

    ws.row_dimensions[r].height = lay["gap"]
    r += 1

    # 표 머리글
    header_row = r
    ws.row_dimensions[r].height = lay["head_h"]
    for c, label in enumerate(lay["labels"], start=1):
        put(r, c, c, label, HEAD_PT, "center", border=True, wrap=True)
    r += 1

    # 학생 줄
    first_student = r
    for s in src["students"]:
        ws.row_dimensions[r].height = lay["row_h"]
        put(r, 1, 1, s["num"], NUM_PT, "center", border=True)
        put(r, 2, 2, s["name"], DATA_PT, "center", border=True)
        for j, (v, f) in enumerate(s["values"]):
            put(r, 3 + j, 3 + j, v, DATA_PT, "right", border=True, fmt=f)
        put(r, note_col, note_col, s["note"], DATA_PT, "left", border=True)
        r += 1
    last_student = r - 1

    # 응시생수 / 총점 / 평균
    for s in src["summaries"]:
        ws.row_dimensions[r].height = lay["sum_h"]
        put(r, 1, 2, s["num"], SUM_PT, "center", border=True)
        for j, (v, f) in enumerate(s["values"]):
            put(r, 3 + j, 3 + j, v, SUM_PT, "right", border=True, fmt=f)
        put(r, note_col, note_col, s["note"], SUM_PT, "right", border=True, fmt=s["note_fmt"])
        r += 1

    # 바닥글
    ws.row_dimensions[r].height = lay["foot_h"]
    if src["page_text"]:
        put(r, 1, note_col - 1, src["page_text"], INFO_PT, "center")
    if src["footer_text"]:
        put(r, note_col, note_col, src["footer_text"], INFO_PT, "right")
    last_row = r

    # 인쇄 설정: A4 세로, 배율 100%(줄 높이가 가림판 창과 같아야 하므로 축소 금지)
    ps = ws.page_setup
    ps.paperSize = ws.PAPERSIZE_A4
    ps.orientation = "portrait"
    ps.scale = 100
    ws.sheet_properties.pageSetUpPr.fitToPage = False
    ws.print_options.horizontalCentered = True
    m = ws.page_margins
    m.left, m.right, m.top, m.bottom = (MARGIN_MM[k] / 25.4 for k in ("left", "right", "top", "bottom"))
    m.header = m.footer = 0
    ws.print_area = f"A1:{get_column_letter(ncol)}{last_row}"
    ws.sheet_view.view = "pageBreakPreview"
    ws.sheet_view.zoomScale = 100
    ws.sheet_view.zoomScaleNormal = 100

    wb.save(out_path)
    return dict(header_row=header_row, first_student=first_student, last_student=last_student,
                last_row=last_row, total_w_mm=total_w)


# ---------------------------------------------------------------- Excel로 PDF 뽑아 실측
def export_pdf(xlsx_path, pdf_path):
    """설치된 Excel로 PDF를 만든다. Excel이 없으면 None."""
    try:
        import win32com.client
    except ImportError:
        return None
    xl = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(os.path.abspath(xlsx_path), ReadOnly=True)
        wb.ExportAsFixedFormat(0, os.path.abspath(pdf_path))
        wb.Close(False)
        return pdf_path
    except Exception as e:
        print(f"       (Excel PDF 변환 실패: {e})")
        return None
    finally:
        if xl is not None:
            xl.Quit()


def measure_pdf(pdf_path, n_students):
    """PDF 1쪽의 표 선 위치를 읽어 열 경계(mm)와 학생 줄 간격(mm)을 잰다."""
    import fitz
    doc = fitz.open(pdf_path)
    page = doc[0]
    xs, ys = [], []
    for d in page.get_drawings():
        for it in d["items"]:
            if it[0] == "l":
                a, b = it[1], it[2]
                if abs(a.y - b.y) < 0.2 and abs(a.x - b.x) > 5:
                    ys.append(a.y)
                elif abs(a.x - b.x) < 0.2 and abs(a.y - b.y) > 5:
                    xs.append(a.x)
            elif it[0] == "re":
                r = it[1]
                if r.height < 1.5 and r.width > 5:
                    ys.append(r.y0)
                elif r.width < 1.5 and r.height > 5:
                    xs.append(r.x0)
    pages = len(doc)
    doc.close()

    def uniq(v):
        out = []
        for x in sorted(v):
            if not out or x - out[-1] > 0.8:   # 0.8pt 안쪽은 같은 선
                out.append(x)
        return [x / PT_PER_MM for x in out]

    xs, ys = uniq(xs), uniq(ys)
    pitch = None
    if len(ys) >= n_students + 2:
        pitch = (ys[1 + n_students] - ys[1]) / n_students   # ys[0]=머리글 위, ys[1]=1번 줄 위
    return dict(pages=pages, xs=xs, ys=ys, pitch_mm=pitch)


# ---------------------------------------------------------------- 가림판 PDF
FLIP_MARGIN_MM = 2.5   # 가림판이 학생 줄 범위를 넘어 더 덮는 여유
WINDOW_SIDE_MM = 2.0   # 창이 표 좌우 끝보다 더 넓은 폭(인쇄 위치 오차 대비)


def flip_cap_mm(n_rows, margin=FLIP_MARGIN_MM):
    """A4 한 장 + 180° 뒤집기 방식이 가능한 최대 줄 높이."""
    return (2 * PAPER_H_MM - 4 * margin) / (3 * n_rows - 2)


def write_mask(row_mm, n_rows, out_path, kind="flip", table_x=None):
    """
    table_x: 인쇄된 표의 왼쪽·오른쪽 끝(mm, 종이 왼쪽 기준). 창 폭을 표에 맞춘다.
    180° 돌려 써도 맞도록 창은 종이 가운데 기준 좌우 대칭으로 잡는다.
    """
    import fitz  # pymupdf

    mm = PT_PER_MM
    PW, PH = PAPER_W_MM * mm, PAPER_H_MM * mm
    h = row_mm * mm
    x0, x1 = table_x or (MARGIN_MM["left"], PAPER_W_MM - MARGIN_MM["right"])
    half = max(PAPER_W_MM / 2 - x0, x1 - PAPER_W_MM / 2) + WINDOW_SIDE_MM
    half = min(half, PAPER_W_MM / 2 - 6)
    win_x0, win_x1 = (PAPER_W_MM / 2 - half) * mm, (PAPER_W_MM / 2 + half) * mm

    fonts_dir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    kbold = os.path.join(fonts_dir, "malgunbd.ttf")
    if not os.path.exists(kbold):
        kbold = os.path.join(fonts_dir, "gulim.ttc")
    gray, red = (0.5, 0.5, 0.5), (0.85, 0.1, 0.1)

    doc = fitz.open()

    def label(page, y, s, size=22, flip=False):
        page.insert_font(fontname="kb", fontfile=kbold)
        w = fitz.Font(fontfile=kbold).text_length(s, fontsize=size)
        x = (PW - w) / 2
        if flip:   # 종이를 180° 돌렸을 때 바로 읽히도록
            page.insert_text((PW - x, PH - y), s, fontname="kb", fontsize=size, color=red, rotate=180)
        else:
            page.insert_text((x, y), s, fontname="kb", fontsize=size, color=red)

    def window(page, y0):
        y1 = y0 + h
        for a, b in [((win_x0, y0), (win_x1, y0)), ((win_x0, y1), (win_x1, y1)),
                     ((win_x0, y0), (win_x0, y1)), ((win_x1, y0), (win_x1, y1))]:
            page.draw_line(a, b, color=red, width=1.0, dashes="[5 3] 0")

    if kind == "flip":
        m = FLIP_MARGIN_MM * mm
        L, N = PH, n_rows
        W = L - N * h - m                       # 창 윗변(정방향 기준)
        a_last = math.floor((W - m) / h + 1e-9)            # 정방향으로 가릴 수 있는 마지막 학생(0부터)
        b_first = math.ceil((2 * N * h + 2 * m - h - L) / h - 1e-9)  # 돌려서 가릴 수 있는 첫 학생(0부터)
        if b_first > a_last + 1 or W < 40 * mm:
            raise ValueError("줄 높이가 커서 A4 한 장 돌려 쓰기 방식이 안 됩니다. --mask long 을 쓰세요.")
        split = min(a_last + 1, max(b_first, (a_last + 1 + b_first + 1) // 2))  # 돌려 쓰기 시작 학생(0부터)

        p = doc.new_page(width=PW, height=PH)
        window(p, W)
        label(p, 30 * mm, f"▲  1~{split}번")
        label(p, 30 * mm, f"▲  {split + 1}~{N}번", flip=True)
        info = dict(kind="flip", split=split, window_top_mm=W / mm)

    else:  # long: A4 두 장 이어 붙이기
        span = (n_rows - 1) * h
        W = max(span + 15 * mm, 150 * mm)
        overlap = 15 * mm
        p1 = doc.new_page(width=PW, height=PH)
        window(p1, W)
        p2 = doc.new_page(width=PW, height=PH)
        p2.draw_line((0, overlap), (PW, overlap), color=gray, width=0.8, dashes="[3 2] 0")
        info = dict(kind="long", window_top_mm=W / mm)

    doc.subset_fonts()          # 실제로 쓴 글자만 남겨 파일 크기를 줄임
    doc.save(out_path, garbage=4, deflate=True)
    doc.close()
    info["window_x_mm"] = (win_x0 / mm, win_x1 / mm)
    return info


# ---------------------------------------------------------------- 실행
def process(path, rows_for, outdir, mask_kind, note_mm=NOTE_MM):
    src = read_source(path)
    stem = os.path.splitext(os.path.basename(path))[0]
    outdir = outdir or os.path.dirname(os.path.abspath(path))
    os.makedirs(outdir, exist_ok=True)
    xlsx_out = os.path.join(outdir, f"{stem}_A4.xlsx")
    pdf_out = os.path.join(outdir, f"{stem}_A4.pdf")
    n = max(rows_for, len(src["students"]))
    # 가림판을 안 만들 때도 줄 높이는 돌려 쓰기 가림판 기준으로 고정해, 전에 오려 둔 가림판을 그대로 쓸 수 있게 함
    cap = None if mask_kind == "long" else flip_cap_mm(n) - 0.02

    wscale = hscale = shrink = 1.0
    row_mm, measured, table_x = None, None, None
    for attempt in range(5):
        lay = plan_layout(src, rows_for, wscale, hscale, cap, shrink, note_mm)
        write_xlsx(src, lay, xlsx_out)
        row_mm = lay["row_printed_mm"]
        if not export_pdf(xlsx_out, pdf_out):
            print("       ※ Excel이 없어 실측 보정을 못 했습니다. 가림판 창 높이가 어긋날 수 있습니다.")
            break
        m = measure_pdf(pdf_out, len(src["students"]))
        if not m["pitch_mm"] or len(m["xs"]) < 2:
            print("       ※ PDF에서 표 선을 읽지 못해 보정을 건너뜁니다.")
            break
        set_row_mm = lay["row_h"] / PT_PER_MM
        new_h = m["pitch_mm"] / set_row_mm
        k = len(m["xs"]) - 1
        set_mm = [cw * 7 * 25.4 / 96 for cw in lay["colwidths"][:k]]
        new_w = (m["xs"][-1] - m["xs"][0]) / sum(set_mm)
        ncol = len(lay["colwidths"])
        ok_pages = m["pages"] == 1 and k == ncol
        ok_cap = cap is None or m["pitch_mm"] <= cap
        ok_scale = abs(new_h - hscale) < 0.01 and abs(new_w - wscale) < 0.01
        measured = m["pitch_mm"]
        table_x = (m["xs"][0], m["xs"][-1])
        if ok_pages and ok_cap and (ok_scale or attempt >= 1):
            row_mm = measured
            break
        if ok_scale and not ok_pages:
            shrink *= 0.97
        if ok_scale and not ok_cap:
            cap -= 0.05
        wscale, hscale = new_w, new_h
    else:
        print("       ※ 보정이 끝까지 맞지 않았습니다. PDF를 열어 확인하세요.")

    print(f"[완료] {xlsx_out}")
    if measured:
        print(f"[완료] {pdf_out}  (인쇄는 이 PDF로 하면 가림판과 정확히 맞습니다)")
    print(f"       학생 {len(src['students'])}명, 인쇄 줄 높이 {row_mm:.2f}mm, 비고 칸 약 {lay['widths'][-1]:.0f}mm")
    if mask_kind != "none":
        mask_out = os.path.join(outdir, f"{stem}_가림판.pdf")
        if table_x is None:
            pw = PAPER_W_MM
            table_x = ((pw - sum(lay["widths"])) / 2, (pw + sum(lay["widths"])) / 2)
        info = write_mask(row_mm, n, mask_out, mask_kind, table_x)
        how = (f"A4 한 장, 1~{info['split']}번 정방향 / {info['split'] + 1}~{n}번 180° 돌려서"
               if info["kind"] == "flip" else "A4 두 장 이어 붙이기")
        print(f"[완료] {mask_out}  ({how}, 100% 실제 크기로 인쇄)")
    return xlsx_out


def main():
    ap = argparse.ArgumentParser(description="나이스 수행평가 일람표 A4 맞춤 + 가림판")
    ap.add_argument("files", nargs="*")
    ap.add_argument("--rows", type=int, default=28)
    ap.add_argument("--outdir")
    ap.add_argument("--note-mm", type=float, default=NOTE_MM, help=f"비고 칸 폭 mm(기본 {NOTE_MM:g}, 최대는 남는 폭 전부)")
    ap.add_argument("--mask", choices=["flip", "long", "none"], default="none",
                    help="none: 가림판 안 만듦(기본), flip: A4 한 장 돌려 쓰기 가림판도 만듦, long: A4 두 장 이어 붙이기 가림판도 만듦")
    a = ap.parse_args()

    files = a.files
    if not files:
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk()
            root.withdraw()
            files = filedialog.askopenfilenames(title="일람표 엑셀 파일 선택",
                                                filetypes=[("Excel", "*.xlsx")])
        except Exception:
            files = []
    if not files:
        print("처리할 파일이 없습니다.")
        return 1
    for f in files:
        try:
            process(f, a.rows, a.outdir, a.mask, a.note_mm)
        except Exception as e:
            print(f"[실패] {f}: {e}")
    if not a.files:
        input("\n엔터를 누르면 닫힙니다...")
    return 0


if __name__ == "__main__":
    sys.exit(main())
