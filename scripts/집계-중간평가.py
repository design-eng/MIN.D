# -*- coding: utf-8 -*-
"""서비스디자인 중간평가 채점표(30점) xlsx 생성.

사용법:
    python3 집계-중간평가.py <출력디렉터리> <채점.tsv>

채점.tsv 열 순서 (탭 구분, 머리글 없음):
    학번  이름  분반  화면  컨셉  색글자  규격  제출  메모

점수를 비워 두면 그 칸은 빈칸으로 둔다(미제출 등).
제출물은 10/14 에 낸 한 장짜리 Figma 보드다 — 무드보드 · 색/글자 · 화면 모음.
    화면 8 · 컨셉 6 · 색글자 6 · 규격 6 · 제출 4 = 30
"""
import sys, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BAEJEOM = [("화면", 8), ("컨셉", 6), ("색글자", 6), ("규격", 6), ("제출", 4)]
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
    ws.title = "중간평가"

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
    ws2.append(["항목", "배점", "보는 것"])
    for i in range(1, 4):
        c = ws2.cell(row=1, column=i)
        c.font = Font(bold=True, size=10)
        c.fill = HEAD
    for n, p, d in [
        ("화면", 8, "화면 분량과 마무리 — 그 시점까지 만든 화면 수, 미완성·빈 화면 여부"),
        ("컨셉", 6, "컨셉과 무드보드 — 서비스 방향이 무드보드와 키워드로 드러나는가"),
        ("색글자", 6, "색·글자 체계 — 색 단계와 서체가 값으로 정리되고 화면에 실제로 쓰였는가"),
        ("규격", 6, "규격 일관성 — 같은 요소가 화면마다 같은 크기와 같은 자리에 있는가"),
        ("제출", 4, "제출 상태 — Figma 링크와 PDF 둘 다, 파일 이름, 기한과 재제출"),
    ]:
        ws2.append([n, p, d])
    ws2.append(["합계", 30, ""])
    ws2.append([])
    ws2.append(["비고", "", "제출물은 2026-10-14 에 낸 한 장짜리 Figma 보드다 — 무드보드 · 색/글자 · 화면 모음."])
    ws2.append(["", "", "대용량 첨부가 만료된 학생은 Figma 파일을 열어 같은 기준으로 보았다."])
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
    path = os.path.join(out, "서비스디자인_중간평가_2026-2.xlsx")
    wb.save(path)
    return path


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    rows = read_rows(sys.argv[2])
    print("생성:", build(rows, sys.argv[1]), f"({len(rows)}명)")
