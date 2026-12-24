#!/usr/bin/env python3
"""성적 종합표 — 서비스디자인 2026-2학기. 100점 만점.

  기말  30점   패널을 보고 매긴다 — 완성도 10 · 전문성 8 · 미감 7 · 성실도 5
  중간  30점   중간 보고서
  출석  20점   집계-출석점수.py 가 낸 값을 가져온다
  과제  10점   주차별 제출물
  기타  10점   집계-서로평가.py 가 낸 10점 환산값을 넣는다

아직 자료가 없는 칸은 비워 두고 합계와 총점에 수식을 걸어 둔다. 값을
치면 그 자리에서 더해지므로 나중에 다시 돌리지 않아도 된다.
(2026-12-24 교수님 확정 배점)

실행
  python3 집계-성적종합.py <출력디렉터리> <출석.xlsx> <서로평가.xlsx>
"""

import sys
import os

from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

KO = "맑은 고딕"
THIN = Side(style="thin", color="D0D0D0")
FILLABLE = PatternFill("solid", fgColor="FFFDF0")   # 손으로 채우는 칸

# (머리글, 만점) — 기말 네 칸은 만점만 적어 두고 비워 둔다
FINAL = [("완성도", 10), ("전문성", 8), ("미감", 7), ("성실도", 5)]


def read_scores(path, value_col, key_col=3):
    """집계 결과 xlsx 에서 {학번: 값} 을 분반별로 읽는다."""
    wb = load_workbook(path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        if not ws.title.endswith("분반"):
            continue
        for row in ws.iter_rows(min_row=5, values_only=True):
            sid = row[key_col - 1]
            if sid:
                out[str(sid)] = row[value_col - 1]
    return out


def read_roster(path):
    """집계 결과 xlsx 에서 분반과 명단 순서를 그대로 가져온다."""
    wb = load_workbook(path, data_only=True)
    sections = []
    for ws in wb.worksheets:
        if not ws.title.endswith("분반"):
            continue
        people = [(r[1], str(r[2])) for r in ws.iter_rows(min_row=5, values_only=True)
                  if r[1] and r[2]]
        sections.append((ws.title, people))
    return sections


def write_sheet(ws, title, people, attendance, peer):
    ws.title = title
    ws.append([f"서비스디자인 {title} · 성적 종합 · 2026-2학기 · 100점 만점"])
    ws["A1"].font = Font(name=KO, size=12, bold=True)
    ws.append(["기말 30(완성도 10 · 전문성 8 · 미감 7 · 성실도 5) · 중간 30 · 출석 20 · "
               "과제 10 · 기타 10. 연한 칸만 채우면 합계가 따라 바뀐다."])
    ws["A2"].font = Font(name=KO, size=9, color="666666")
    ws.append([])

    #  A    B    C      D         E         F      G       H~K        L       M
    # 번호 이름 학번  출석/20  기타/10  중간/30 과제/10  기말 네 칸  기말/30 총점/100  메모
    head = ["번호", "이름", "학번", "출석 / 20", "기타 / 10", "중간 / 30", "과제 / 10"]
    head += [f"{name} / {full}" for name, full in FINAL]
    head += ["기말 / 30", "총점 / 100", "메모"]
    ws.append(head)
    for c in ws[4]:
        c.font = Font(name=KO, size=10, bold=True)
        c.fill = PatternFill("solid", fgColor="F0F0F0")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(top=THIN, bottom=THIN)

    col_mid, col_task = 6, 7                       # 중간 · 과제
    first_final = 8                                # 기말 세부가 시작하는 열
    last_final = first_final + len(FINAL) - 1
    col_final = last_final + 1                     # 기말 합계
    col_total = col_final + 1
    col_memo = col_total + 1
    # 직접 채우는 칸 — 중간 · 과제 · 기말 네 칸 · 메모
    fillable = [col_mid, col_task] + list(range(first_final, last_final + 1)) + [col_memo]

    for i, (name, sid) in enumerate(people):
        r = ws.max_row + 1
        a, b = get_column_letter(first_final), get_column_letter(last_final)
        fin = get_column_letter(col_final)
        ws.append([i + 1, name, sid, attendance.get(sid, ""), peer.get(sid, ""),
                   "", "", "", "", "", "",
                   f'=IF(COUNT({a}{r}:{b}{r})=0,"",SUM({a}{r}:{b}{r}))',
                   f'=IF(COUNT(D{r}:G{r})=0,"",SUM(D{r}:G{r})+N({fin}{r}))',
                   ""])
        for c in ws[r]:
            c.font = Font(name=KO, size=10)
            c.border = Border(bottom=THIN)
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 2).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r, col_memo).alignment = Alignment(horizontal="left", vertical="center")
        for col in fillable:
            ws.cell(r, col).fill = FILLABLE
        for col in (col_final, col_total):
            ws.cell(r, col).font = Font(name=KO, size=10, bold=True)
        if not peer.get(sid):
            ws.cell(r, 5).font = Font(name=KO, size=10, color="999999")

    widths = [5, 10, 12, 10, 10, 10, 10] + [9] * len(FINAL) + [10, 11, 30]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[4].height = 30
    ws.freeze_panes = "D5"


def main():
    if len(sys.argv) != 4:
        raise SystemExit(__doc__)
    out_dir, att_path, peer_path = sys.argv[1:4]

    # 출석 시트는 H열이 출석점수, 서로평가 시트는 F열이 10점 환산이다.
    attendance = read_scores(att_path, value_col=8)
    peer = read_scores(peer_path, value_col=6)

    wb = Workbook()
    wb.remove(wb.active)
    for title, people in read_roster(peer_path):
        write_sheet(wb.create_sheet(), title, people, attendance, peer)

    path = os.path.join(out_dir, "서비스디자인_성적종합_2026-2.xlsx")
    wb.save(path)
    done = sum(1 for v in peer.values() if v not in ("", None))
    print(f"출석 {len(attendance)}명 · 서로평가 {done}명 → {path}")


if __name__ == "__main__":
    main()
