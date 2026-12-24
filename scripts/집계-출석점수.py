#!/usr/bin/env python3
"""출석 점수 집계 — 학사시스템 출결부 캡처에서 X · / 를 세어 점수를 매긴다.

총점 20점에서 표시 한 개당 0.5점을 깎는다. (2026-12-24 교수님 지시)

판독 방법
  정상 출석 칸에는 연노랑 출결 아이콘이 있고, X 나 / 가 찍힌 칸에는
  아이콘 대신 글자가 들어간다. 그래서 두 가지를 함께 본다.
    1) 그 칸에 아이콘 픽셀이 거의 없다
    2) 그 칸에 회색~검정 글자 픽셀이 있다
  둘 다 맞아야 마크로 센다. 아이콘이 옅게 찍힌 칸을 마크로 잘못 세는
  것을 막기 위해서다. 실제로 그런 칸이 분반마다 서너 개씩 나온다.

  글자의 진하기로 X 와 / 를 가른다. X 가 획이 많아 픽셀이 더 많다.
  두 표시 모두 같은 점수를 깎으므로 점수에는 영향이 없고, 내역을
  나누어 적는 데만 쓴다.

명단
  학생 이름과 학번은 이 파일에 적지 않는다. 학사시스템에서 내려받은
  출결부 xls 를 그대로 읽는다. 출결부의 학생 순서와 캡처 이미지의 행
  순서는 같아야 하므로(둘 다 학과/이름순), 수가 맞지 않으면 멈춘다.

실행
  python3 집계-출석점수.py <출력디렉터리> <출결부.xls> <캡처이미지> [...반복]

  예) python3 scripts/집계-출석점수.py dist/출석 \
        ~/1분반.xls ~/1분반.webp  ~/2분반.xls ~/2분반.webp
"""

import sys
import collections

import xlrd
from PIL import Image
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

TOTAL = 20.0        # 출석 총점
PER_MARK = 0.5      # 표시 하나당 감점

# 캡처 이미지에서 표가 시작하는 자리 — 머리글과 이름 칸을 뺀다.
X_FROM, Y_FROM = 265, 215

# 글자 픽셀이 이보다 많으면 X, 적으면 / 로 본다. 두 무리 사이가 넓어
# (X 는 20 개 이상, / 는 15 개 이하) 경계값이 어지간해서는 흔들리지 않는다.
X_GLYPH = 18


# ─────────────────────────── 출결부 읽기 ───────────────────────────

def read_roster(path):
    """출결부 xls 에서 과목 정보와 학생 명단을 읽는다."""
    sheet = xlrd.open_workbook(path).sheet_by_index(0)

    def row_text(r):
        out = []
        for c in range(sheet.ncols):
            v = sheet.cell_value(r, c)
            if isinstance(v, float) and v == int(v):
                v = int(v)
            v = str(v).strip()
            if v:
                out.append(v)
        return out

    info = {}
    for r in range(min(sheet.nrows, 6)):
        cells = row_text(r)
        for key, label in (("교과목명", "과목"), ("분반", "분반"),
                           ("수업시간", "수업시간")):
            if key in cells:
                i = cells.index(key)
                if i + 1 < len(cells):
                    info[label] = cells[i + 1]

    # 학생 줄은 '이름 (학번)' 꼴이다. 학과 줄과 머리글은 걸러진다.
    students = []
    for r in range(sheet.nrows):
        for cell in row_text(r):
            if cell.endswith(")") and "(" in cell:
                name, _, sid = cell.rpartition("(")
                sid = sid.rstrip(")").strip()
                name = name.strip()
                if sid.isdigit() and len(sid) >= 6 and name:
                    students.append((name, sid))
    if not students:
        raise SystemExit(f"출결부에서 학생 명단을 찾지 못했습니다: {path}")
    return info, students


# ─────────────────────────── 캡처 읽기 ───────────────────────────

def is_icon(c):
    """연노랑 출결 아이콘 픽셀인가."""
    r, g, b = c
    return r > 170 and g > 140 and b < 140 and r - b > 60


def is_glyph(c):
    """X 나 / 를 이루는 회색~검정 글자 픽셀인가."""
    r, g, b = c
    return max(r, g, b) < 165 and max(r, g, b) - min(r, g, b) < 35


def centers(values, gap=4):
    """가까이 붙은 좌표를 묶어 칸의 중심을 구한다."""
    keys = sorted(set(values))
    groups, cur = [], [keys[0]]
    for k in keys[1:]:
        if k - cur[-1] <= gap:
            cur.append(k)
        else:
            groups.append(cur)
            cur = [k]
    groups.append(cur)
    return [(g[0] + g[-1]) // 2 for g in groups]


def read_capture(path):
    """캡처 한 장에서 행마다 [(열번호, 'X'|'/'), ...] 를 읽는다."""
    im = Image.open(path).convert("RGB")
    width, height = im.size
    px = im.load()

    icon_pts = [(x, y)
                for y in range(Y_FROM, height)
                for x in range(X_FROM, width)
                if is_icon(px[x, y])]
    if not icon_pts:
        raise SystemExit(f"출결 아이콘을 찾지 못했습니다: {path}")

    cols = centers(x for x, _ in icon_pts)
    rows = centers(y for _, y in icon_pts)

    def cell(x, y):
        ri = min(range(len(rows)), key=lambda i: abs(rows[i] - y))
        ci = min(range(len(cols)), key=lambda i: abs(cols[i] - x))
        return ri, ci

    icon = collections.Counter(cell(x, y) for x, y in icon_pts)
    glyph = collections.Counter()
    for y in range(Y_FROM, height):
        for x in range(X_FROM, width):
            if is_glyph(px[x, y]):
                glyph[cell(x, y)] += 1

    marks = collections.defaultdict(list)
    for ri in range(len(rows)):
        for ci in range(len(cols)):
            if icon.get((ri, ci), 0) < 6 and glyph.get((ri, ci), 0) >= 5:
                marks[ri].append((ci, "X" if glyph[(ri, ci)] >= X_GLYPH else "/"))
    return len(rows), len(cols), marks


def summarize(marks):
    """'12주차 X · 15주차 /3' 꼴의 내역을 만든다. 한 주에 세 교시씩이다."""
    by_week = collections.defaultdict(list)
    for ci, kind in marks:
        by_week[ci // 3 + 1].append(kind)
    parts = []
    for week in sorted(by_week):
        kinds = by_week[week]
        bits = [f"{k}{n}" if (n := kinds.count(k)) > 1 else k
                for k in ("X", "/") if kinds.count(k)]
        parts.append(f"{week}주차 {' '.join(bits)}")
    return " · ".join(parts)


# ─────────────────────────── 표 만들기 ───────────────────────────

HEAD = ["번호", "이름", "학번", "결석(X)", "지각(/)", "표시 계", "감점", "출석점수", "내역"]
THIN = Side(style="thin", color="D0D0D0")
KO = "맑은 고딕"


def write_sheet(ws, title, info, students, marks):
    ws.title = title
    head = " · ".join(x for x in (info.get("과목"), title,
                                  info.get("수업시간"), "2026-2학기") if x)
    ws.append([head])
    ws["A1"].font = Font(name=KO, size=12, bold=True)
    ws.append([f"출석 총점 {TOTAL:g}점 · 결석(X)과 지각(/) 한 개당 {PER_MARK:g}점 감점"])
    ws["A2"].font = Font(name=KO, size=9, color="666666")
    ws.append([])

    ws.append(HEAD)
    for c in ws[4]:
        c.font = Font(name=KO, size=10, bold=True)
        c.fill = PatternFill("solid", fgColor="F0F0F0")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(top=THIN, bottom=THIN)

    for i, (name, sid) in enumerate(students):
        got = marks.get(i, [])
        absent = sum(1 for _, k in got if k == "X")
        late = sum(1 for _, k in got if k == "/")
        total = absent + late
        cut = total * PER_MARK
        ws.append([i + 1, name, sid, absent or "", late or "", total or "",
                   (-cut if cut else ""), TOTAL - cut, summarize(got)])
        r = ws.max_row
        for c in ws[r]:
            c.font = Font(name=KO, size=10)
            c.border = Border(bottom=THIN)
            c.alignment = Alignment(horizontal="center", vertical="center")
        for col in (2, 9):
            ws.cell(r, col).alignment = Alignment(horizontal="left",
                                                  vertical="center")
        if total:   # 감점이 있는 학생은 눈에 띄게 둔다
            ws.cell(r, 8).font = Font(name=KO, size=10, bold=True, color="B00000")

    for col, w in zip("ABCDEFGHI", (5, 10, 12, 8, 8, 8, 7, 10, 40)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"


def main():
    args = sys.argv[1:]
    if len(args) < 3 or len(args) % 2 == 0:
        raise SystemExit(__doc__)
    out_dir, pairs = args[0], list(zip(args[1::2], args[2::2]))

    wb = Workbook()
    wb.remove(wb.active)
    grand = 0
    for roster_path, image_path in pairs:
        info, students = read_roster(roster_path)
        n_rows, n_cols, marks = read_capture(image_path)
        if n_rows != len(students):
            raise SystemExit(
                f"{roster_path}: 캡처의 학생 행은 {n_rows}명인데 출결부는 "
                f"{len(students)}명입니다. 같은 분반인지, 캡처에 학생이 다 "
                "들어갔는지 확인해 주세요.")
        if n_cols % 3:
            raise SystemExit(f"{image_path}: 열이 {n_cols}개로 3의 배수가 아닙니다.")

        title = f"{info.get('분반', '?')}분반".replace("0", "", 1)
        write_sheet(wb.create_sheet(), title, info, students, marks)
        count = sum(len(v) for v in marks.values())
        grand += count
        print(f"{title}: 학생 {n_rows}명 · {n_cols // 3}주차 · 표시 {count}개")

    path = f"{out_dir}/서비스디자인_출석점수_2026-2.xlsx"
    wb.save(path)
    print(f"표시 합계 {grand}개 → {path}")


if __name__ == "__main__":
    main()
