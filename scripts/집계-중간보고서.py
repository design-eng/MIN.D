# -*- coding: utf-8 -*-
"""서비스디자인 중간 보고서 채점표(30점) xlsx 생성.

사용법:
    python3 집계-중간보고서.py <출력디렉터리> <채점.tsv>

채점.tsv 열 순서 (탭 구분, 머리글 없음):
    학번  이름  분반  시스템  흐름  규격  상태  일정  메모

점수를 비워 두면 그 칸은 빈칸으로 둔다(미제출 등).
배점은 8주차 안내문 「평가에서 보는 다섯 가지」를 그대로 따른다.
    시스템 8 · 흐름 7 · 규격 6 · 상태 5 · 일정 4 = 30
"""
import sys, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BAEJEOM = [("시스템", 8), ("흐름", 7), ("규격", 6), ("상태", 5), ("일정", 4)]
YELLOW = PatternFill("solid", fgColor="FFFDF0")
HEAD = PatternFill("solid", fgColor="EFEFEF")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
N = len(BAEJEOM)


def read_rows(path):
    rows = []
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.rstrip("\n")
            if not line.strip():
                continue
            c = line.split("\t")
            c += [""] * (4 + N - len(c))
            rows.append(c[: 4 + N])
    return rows


def build(rows, out):
    wb = Workbook()
    ws = wb.active
    ws.title = "중간보고서"

    head = ["번호", "이름", "학번", "분반"] + [f"{n}/{p}" for n, p in BAEJEOM] + ["중간/30", "메모"]
    ws.append(head)
    for i in range(1, len(head) + 1):
        c = ws.cell(row=1, column=i)
        c.font = Font(bold=True, size=10)
        c.fill = HEAD
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BOX

    first, last = 5, 4 + N          # E .. I
    tot, memo = last + 1, last + 2  # J, K
    col = lambda i: chr(ord("A") + i - 1)

    for i, r in enumerate(rows, start=1):
        row = i + 1
        ws.cell(row=row, column=1, value=i)
        ws.cell(row=row, column=2, value=r[1])
        ws.cell(row=row, column=3, value=r[0])
        ws.cell(row=row, column=4, value=r[2])
        for j in range(N):
            v = r[3 + j].strip()
            cell = ws.cell(row=row, column=first + j)
            cell.value = float(v) if v else None
            cell.fill = YELLOW
        rng = f"{col(first)}{row}:{col(last)}{row}"
        ws.cell(row=row, column=tot, value=f'=IF(COUNT({rng})=0,"",SUM({rng}))')
        ws.cell(row=row, column=memo, value=r[3 + N])
        for c_ in range(1, memo + 1):
            cell = ws.cell(row=row, column=c_)
            cell.border = BOX
            cell.font = Font(size=10)
            if c_ != 2 and c_ != memo:
                cell.alignment = Alignment(horizontal="center")

    for c_, w in zip("ABCDEFGHIJK", (5, 10, 11, 6, 9, 8, 8, 8, 8, 9, 52)):
        ws.column_dimensions[c_].width = w
    ws.freeze_panes = "A2"

    ws2 = wb.create_sheet("배점 기준")
    ws2.append(["항목", "배점", "보는 것 (8주차 안내문)"])
    for i in range(1, 4):
        c = ws2.cell(row=1, column=i)
        c.font = Font(bold=True, size=10)
        c.fill = HEAD
    for n, p, d in [
        ("시스템", 8, "시스템으로 조립되었는가 — 직접 그린 요소가 남아 있지 않은가. 2학기 전체의 기준"),
        ("흐름", 7, "흐름이 이어지는가 — 화면 수가 아니라 처음부터 끝까지 따라갈 수 있는가"),
        ("규격", 6, "규격이 지켜지는가 — 같은 요소가 화면마다 같은 크기와 같은 자리에 있는가"),
        ("상태", 5, "상태와 예외가 있는가 — 빈 화면·불러오는 중·오류. 정상 화면만 있으면 절반"),
        ("일정", 4, "남은 작업이 현실적인가 — 남은 기간에 못 할 계획을 적어 내면 그 자체가 문제"),
    ]:
        ws2.append([n, p, d])
    ws2.append(["합계", 30, ""])
    ws2.append([])
    ws2.append(["감점", "", "PDF 와 Figma 링크 중 한쪽만 내면 미제출. 겹치는 화면에 복제본이 남아 있으면 감점."])
    ws2.append(["", "", "가장 중요한 장인 화면 목록표는 시스템·흐름 항목에 함께 반영한다."])
    for c_, w in zip("ABC", (10, 7, 86)):
        ws2.column_dimensions[c_].width = w
    for row in range(2, 11):
        for c_ in range(1, 4):
            cell = ws2.cell(row=row, column=c_)
            cell.font = Font(size=10)
            cell.alignment = Alignment(
                horizontal="left" if c_ == 3 else "center", vertical="top", wrap_text=(c_ == 3)
            )

    os.makedirs(out, exist_ok=True)
    path = os.path.join(out, "서비스디자인_중간보고서_2026-2.xlsx")
    wb.save(path)
    return path


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    rows = read_rows(sys.argv[2])
    print("생성:", build(rows, sys.argv[1]), f"({len(rows)}명)")
