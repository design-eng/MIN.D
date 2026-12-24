#!/usr/bin/env python3
"""서로평가(듣는 사람 기록지) 집계 — 서비스디자인 2026-2학기 1주차.

학생이 낸 기록지 xlsx 를 모아, 발표자마다 동료들이 매긴 100점 환산
점수의 평균을 낸다.

기록지의 짜임
  한 학생이 한 부를 내고, 그 안에 같은 분반의 다른 학생이 발표자로
  줄줄이 적혀 있다. 발표자마다 다섯 항목에 1~5점을 주면 합계(/25)와
  환산(합계×4 = /100)이 자동으로 계산된다. 그래서 집계는 발표자를
  세로축으로 돌려 세워, 그 사람을 평가한 모든 기록지의 환산 점수를
  평균 내는 일이 된다.

손이 가는 곳 — 학생이 발표자 이름을 손으로 적어서 표기가 제각각이다.
  · 이름 사이에 공백이 섞인다
  · 학번을 앞에 붙인다
  · 한 글자 오타가 난다
  · 분반 표시를 제각각 붙인다 (01OOO · 01반 OOO · 24OOO (1분반))
  분반 표시는 같은 이름이 두 분반에 있어서 생겼다. 한쪽 분반 학생이
  다른 분반 시간에 발표하면 그 분반 기록지에 같은 이름이 두 줄이 된다.
  표시가 없거나 거꾸로 붙어 사람을 가릴 수 없는 줄은 평균에서 빼고
  따로 알린다. 추측으로 채우지 않는다.

본인이 본인을 평가한 줄도 평균에서 뺀다.

실행
  python3 집계-서로평가.py <출력디렉터리> <기록지디렉터리> <출결부1.xls> <출결부2.xls>
"""

import sys
import glob
import os
import re
import hashlib
import collections

import xlrd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

KO = "맑은 고딕"
THIN = Side(style="thin", color="D0D0D0")


# ─────────────────────────── 명단 ───────────────────────────

def read_roster(path):
    """출결부 xls 에서 분반과 학생 명단을 읽는다."""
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

    section = "?"
    for r in range(min(sheet.nrows, 6)):
        cells = row_text(r)
        if "분반" in cells:
            i = cells.index("분반")
            if i + 1 < len(cells):
                section = str(cells[i + 1]).lstrip("0") or "0"

    students = []
    for r in range(sheet.nrows):
        for cell in row_text(r):
            if cell.endswith(")") and "(" in cell:
                name, _, sid = cell.rpartition("(")
                sid, name = sid.rstrip(")").strip(), name.strip()
                if sid.isdigit() and len(sid) >= 6 and name:
                    students.append((name, sid))
    if not students:
        raise SystemExit(f"출결부에서 명단을 찾지 못했습니다: {path}")
    return section, students


# ─────────────────────────── 이름 다루기 ───────────────────────────

def clean(raw):
    """적어 낸 이름에서 공백·학번을 걷어내고, 분반 표시를 떼어 돌려준다.

    돌려주는 값은 (이름, 분반표시) 이고, 분반표시는 '1' · '2' · None 이다.
    """
    s = re.sub(r"\s+", "", str(raw))

    mark = None
    if "1분반" in s or "1반" in s:
        mark = "1"
    elif "2분반" in s or "2반" in s:
        mark = "2"
    s = re.sub(r"\(?\d*분반\)?|\(?\d*반\)?", "", s)

    s = re.sub(r"^\d{6,}", "", s)        # 학번을 앞에 붙인 경우
    m = re.match(r"^(\d{1,2})(?=[가-힣])", s)
    if m and mark is None:               # 01OOO · 24OOO
        head = m.group(1)
        if head in ("1", "01"):
            mark = "1"
        elif head in ("2", "02"):
            mark = "2"
    s = re.sub(r"^\d+", "", s)
    s = re.sub(r"[^\w가-힣]", "", s)
    return s, mark


def build_index(rosters):
    """이름 → [(학번, 분반)] 찾아보기표. 동명이인은 여럿이 들어간다."""
    idx = collections.defaultdict(list)
    for section, students in rosters:
        for name, sid in students:
            idx[re.sub(r"\s+", "", name)].append((sid, section))
    return idx


def near_names(name, idx):
    """명단에서 길이가 같고 한 글자만 다른 이름을 찾는다.

    손으로 적다 난 오타를 잡기 위한 것이다. 후보가 둘 이상이면
    가리지 않는다 — 비슷한 이름이 여럿인 명단에서 잘못 맞추는 것이
    빠뜨리는 것보다 나쁘다.
    """
    out = []
    for known in idx:
        if len(known) != len(name):
            continue
        if sum(1 for a, b in zip(known, name) if a != b) == 1:
            out.append(known)
    return out


def resolve(raw, idx, sheet_section):
    """적어 낸 이름을 명단의 한 사람으로 맞춘다.

    가릴 수 없으면 (None, 까닭) 을 돌려준다.
    """
    name, mark = clean(raw)
    hits = idx.get(name, [])
    if not hits:
        near = near_names(name, idx)
        if len(near) == 1:
            found = idx[near[0]]
            if len(found) == 1:
                return found[0], f"「{raw}」를 명단의 「{near[0]}」로 보고 셌습니다"
        return None, f"명단에 없는 이름 「{raw}」"
    if len(hits) == 1:
        return hits[0], None

    # 동명이인 — 분반 표시가 있으면 그것으로 가린다.
    if mark:
        same = [h for h in hits if h[1] == mark]
        if len(same) == 1:
            return same[0], None
    # 표시가 없으면 기록지를 쓴 사람의 분반 사람으로 본다.
    same = [h for h in hits if h[1] == sheet_section]
    if len(same) == 1:
        return same[0], None
    return None, f"동명이인을 가릴 수 없음 「{raw}」"


# ─────────────────────────── 기록지 읽기 ───────────────────────────

def read_record(path):
    """기록지 한 부에서 (학번, 이름, [(발표자, 환산점수)]) 를 읽는다."""
    ws = load_workbook(path, data_only=True).worksheets[0]

    def row_cells(r):
        return [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]

    sid = name = ""
    header = None
    for r in range(1, min(ws.max_row, 20) + 1):
        texts = ["" if v is None else str(v).strip() for v in row_cells(r)]
        if "학번" in texts and not sid:
            for key, target in (("학번", "sid"), ("이름", "name")):
                if key in texts:
                    rest = [t for t in texts[texts.index(key) + 1:] if t]
                    if rest:
                        if target == "sid":
                            sid = rest[0]
                        else:
                            name = rest[0]
        if "발표자" in texts:
            header = r
    if header is None:
        raise SystemExit(f"발표자 머리글을 찾지 못했습니다: {path}")

    if sid.endswith(".0"):
        sid = sid[:-2]

    scores = []
    for r in range(header + 1, ws.max_row + 1):
        who = ws.cell(r, 2).value
        got = ws.cell(r, 9).value          # I열 = 환산
        if who and isinstance(got, (int, float)):
            scores.append((str(who), float(got)))
    return sid, name, scores


# ─────────────────────────── 표 만들기 ───────────────────────────

def write_sheet(ws, title, students, tally, submitted):
    ws.title = title
    ws.append([f"서비스디자인 {title} · 서로평가(듣는 사람 기록지) · 1주차"])
    ws["A1"].font = Font(name=KO, size=12, bold=True)
    ws.append(["동료가 매긴 100점 환산 점수의 평균과, 그것을 10점 만점으로 바꾼 값. "
               "본인이 본인을 평가한 줄은 뺐다."])
    ws["A2"].font = Font(name=KO, size=9, color="666666")
    ws.append([])

    head = ["번호", "이름", "학번", "평가 인원", "평균 / 100", "환산 / 10",
            "최저", "최고", "기록지 제출"]
    ws.append(head)
    for c in ws[4]:
        c.font = Font(name=KO, size=10, bold=True)
        c.fill = PatternFill("solid", fgColor="F0F0F0")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(top=THIN, bottom=THIN)

    for i, (name, sid) in enumerate(students):
        got = tally.get(sid, [])
        mean = sum(got) / len(got) if got else None
        avg = round(mean, 1) if got else ""
        ten = round(mean / 10, 1) if got else ""   # 100점 평균을 10점 만점으로
        ws.append([i + 1, name, sid, len(got) or "", avg, ten,
                   min(got) if got else "", max(got) if got else "",
                   "제출" if sid in submitted else "미제출"])
        r = ws.max_row
        for c in ws[r]:
            c.font = Font(name=KO, size=10)
            c.border = Border(bottom=THIN)
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r, 2).alignment = Alignment(horizontal="left", vertical="center")
        # 성적에 그대로 쓰는 칸이므로 눈에 띄게 둔다
        ws.cell(r, 6).font = Font(name=KO, size=10, bold=True)
        ws.cell(r, 6).number_format = "0.0"
        if sid not in submitted:
            ws.cell(r, 9).font = Font(name=KO, size=10, bold=True, color="B00000")
        if not got:
            for col in (5, 6):
                ws.cell(r, col).font = Font(name=KO, size=10, color="999999")

    for col, w in zip("ABCDEFGHI", (5, 10, 12, 10, 11, 10, 8, 8, 11)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"


def write_notes(ws, notes):
    ws.title = "확인할 것"
    ws.append(["집계하면서 손댄 곳과 가리지 못한 줄"])
    ws["A1"].font = Font(name=KO, size=12, bold=True)
    ws.append([])
    for line in notes:
        ws.append([line])
        ws.cell(ws.max_row, 1).font = Font(name=KO, size=10)
    ws.column_dimensions["A"].width = 110


def main():
    if len(sys.argv) < 4:
        raise SystemExit(__doc__)
    out_dir, rec_dir, roster_paths = sys.argv[1], sys.argv[2], sys.argv[3:]

    rosters = [read_roster(p) for p in roster_paths]
    idx = build_index(rosters)
    by_sid = {sid: (name, sec)
              for sec, students in rosters for name, sid in students}

    # 같은 내용을 여러 번 낸 기록지는 한 부로 친다.
    seen, records, notes = {}, [], []
    for path in sorted(glob.glob(os.path.join(rec_dir, "*.xlsx"))):
        digest = hashlib.md5(open(path, "rb").read()).hexdigest()
        sid, name, scores = read_record(path)
        key = (sid, tuple(sorted((re.sub(r"\s+", "", w), s) for w, s in scores)))
        if key in seen:
            notes.append(f"{name}({sid}) 기록지가 같은 내용으로 여러 부 왔습니다. 한 부만 셌습니다.")
            continue
        seen[key] = path
        records.append((sid, name, scores))

    tally = collections.defaultdict(list)
    submitted = set()
    for sid, name, scores in records:
        who = by_sid.get(sid)
        if not who:
            notes.append(f"기록지의 학번 {sid}({name})이 명단에 없습니다. 학번을 잘못 적은 것으로 보입니다.")
            # 이름으로 다시 맞춰 본다
            hit = idx.get(re.sub(r"\s+", "", name), [])
            if len(hit) == 1:
                sid = hit[0][0]
                who = by_sid[sid]
                notes.append(f"  → 이름이 하나뿐이라 {who[0]}({sid})로 보고 셌습니다.")
            else:
                notes.append("  → 가릴 수 없어 이 기록지는 빼고 셌습니다.")
                continue
        submitted.add(sid)
        section = who[1]

        placed = {}
        for pos, (raw, score) in enumerate(scores):
            target, why = resolve(raw, idx, section)
            if target is None:
                notes.append(f"{who[0]}({sid}) 기록지 — {why}. 그 줄은 빼고 셌습니다.")
                continue
            if why:
                notes.append(f"{who[0]}({sid}) 기록지 — {why}.")
            if target[0] == sid:
                continue                      # 본인이 본인을 평가한 줄
            if target[0] in placed:
                # 같은 사람이 두 줄이면 동명이인을 가리지 못한 것이다.
                # 모든 기록지에서 다른 분반 사람은 명단 아래에 덧붙여 적혀
                # 있으므로, 뒤에 적힌 줄을 다른 분반 사람으로 본다.
                other = [h for h in idx.get(clean(raw)[0], [])
                         if h[1] != section]
                tag = by_sid[target[0]][0]
                if len(other) == 1 and other[0][0] not in placed:
                    placed[other[0][0]] = score
                    notes.append(
                        f"{who[0]}({sid}) 기록지 — 「{tag}」가 두 줄입니다. "
                        f"뒤에 적힌 줄을 {other[0][1]}분반 {tag}로 보고 셌습니다.")
                else:
                    notes.append(f"{who[0]}({sid}) 기록지 — 「{tag}」가 두 줄인데 "
                                 "가릴 수 없어 뒤의 줄은 빼고 셌습니다.")
                continue
            placed[target[0]] = score
        for target_sid, score in placed.items():
            tally[target_sid].append(score)

    wb = Workbook()
    wb.remove(wb.active)
    for section, students in rosters:
        write_sheet(wb.create_sheet(), f"{section}분반", students, tally, submitted)
    write_notes(wb.create_sheet(), notes or ["손댄 곳이 없습니다."])

    path = os.path.join(out_dir, "서비스디자인_서로평가_2026-2.xlsx")
    wb.save(path)

    for section, students in rosters:
        done = sum(1 for _, s in students if s in submitted)
        print(f"{section}분반: 명단 {len(students)}명 · 기록지 제출 {done}명")
    print(f"기록지 {len(records)}부 · 확인할 것 {len(notes)}건 → {path}")


if __name__ == "__main__":
    main()
