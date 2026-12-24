# -*- coding: utf-8 -*-
"""서비스디자인 기말 패널 채점표(30점) xlsx 생성.

사용법:
    python3 집계-기말패널.py <출력디렉터리> <채점.tsv>

채점.tsv 열 순서 (탭 구분, 머리글 없음):
    학번  이름  분반  완성도  전문성  미감  성실도  메모

점수를 비워 두면 그 칸은 빈칸으로 둔다(미제출·확보실패 등).
배점: 완성도 10 · 전문성 8 · 미감 7 · 성실도 5 = 30
"""
import sys, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BAEJEOM = [("완성도", 10), ("전문성", 8), ("미감", 7), ("성실도", 5)]
YELLOW = PatternFill("solid", fgColor="FFFDF0")
HEAD = PatternFill("solid", fgColor="EFEFEF")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def read_rows(path):
    rows = []
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.rstrip("\n")
            if not line.strip():
                continue
            c = line.split("\t")
            c += [""] * (8 - len(c))
            rows.append(c[:8])
    return rows


def build(rows, out):
    wb = Workbook()
    ws = wb.active
    ws.title = "기말패널"

    head = ["번호", "이름", "학번", "분반"] + [f"{n}/{p}" for n, p in BAEJEOM] + ["기말/30", "메모"]
    ws.append(head)
    for i in range(1, len(head) + 1):
        c = ws.cell(row=1, column=i)
        c.font = Font(bold=True, size=10)
        c.fill = HEAD
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BOX

    for i, (hak, name, ban, a, b, c_, d, memo) in enumerate(rows, start=1):
        r = i + 1
        ws.cell(row=r, column=1, value=i)
        ws.cell(row=r, column=2, value=name)
        ws.cell(row=r, column=3, value=hak)
        ws.cell(row=r, column=4, value=ban)
        for j, v in enumerate((a, b, c_, d)):
            cell = ws.cell(row=r, column=5 + j)
            cell.value = float(v) if v.strip() else None
            cell.fill = YELLOW
        ws.cell(row=r, column=9, value=f"=IF(COUNT(E{r}:H{r})=0,\"\",SUM(E{r}:H{r}))")
        ws.cell(row=r, column=10, value=memo)
        for col in range(1, 11):
            cell = ws.cell(row=r, column=col)
            cell.border = BOX
            cell.font = Font(size=10)
            if col in (1, 3, 4, 5, 6, 7, 8, 9):
                cell.alignment = Alignment(horizontal="center")

    for col, w in zip("ABCDEFGHIJ", (5, 10, 11, 6, 9, 9, 8, 9, 9, 52)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("배점 기준")
    ws2.append(["항목", "배점", "보는 것"])
    for i in range(1, 4):
        c = ws2.cell(row=1, column=i)
        c.font = Font(bold=True, size=10)
        c.fill = HEAD
    for n, p, desc in [
        ("완성도", 10, "패널이 끝까지 마무리되었는가 — 화면 수, 플로우의 빈 곳, 미완성 요소"),
        ("전문성", 8, "UX 논리 — 문제 정의부터 화면까지의 연결, 구조와 용어의 정확함"),
        ("미감", 7, "타이포·여백·색·그리드의 완성도와 일관성"),
        ("성실도", 5, "분량과 밀도, 제출 상태(파일 형식·이름·기한)"),
    ]:
        ws2.append([n, p, desc])
    ws2.append(["합계", 30, ""])
    for col, w in zip("ABC", (10, 7, 78)):
        ws2.column_dimensions[col].width = w
    for r in range(2, 7):
        for col in range(1, 4):
            ws2.cell(row=r, column=col).font = Font(size=10)
            ws2.cell(row=r, column=col).alignment = Alignment(
                horizontal="left" if col == 3 else "center", vertical="top", wrap_text=(col == 3)
            )

    os.makedirs(out, exist_ok=True)
    path = os.path.join(out, "서비스디자인_기말패널_2026-2.xlsx")
    wb.save(path)
    return path


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    rows = read_rows(sys.argv[2])
    print("생성:", build(rows, sys.argv[1]), f"({len(rows)}명)")
