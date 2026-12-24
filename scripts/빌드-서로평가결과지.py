#!/usr/bin/env python3
"""서로평가 결과지 — 학생에게 돌려주는 A4 한 장.

듣는 사람 기록지를 발표자 쪽으로 돌려 세워, 한 사람이 동료들에게서
받은 결과를 한 장에 담는다. 학생 수만큼 쪽이 나오는 PDF 한 벌이므로,
쪽을 갈라 각자에게 보내거나 인쇄해 나눠 줄 수 있다.

한 장에 담는 것
  · 받은 평균 (100점과 10점 환산) · 평가 인원 · 분반 평균과의 차이
  · 다섯 항목(서비스·일관성·완결성·장면·작업량)의 평균
  · 동료가 '가장 좋았던 발표'·'가장 아쉬웠던 발표'로 꼽은 횟수
  · 동료가 적어 준 글 — 누가 썼는지는 적지 않는다

코멘트는 --코멘트없이 를 주면 빼고 만든다. 비판하는 글이 그대로
전해지는 것이 걱정되면 그렇게 쓴다.

실행
  python3 빌드-서로평가결과지.py <출력디렉터리> <기록지디렉터리> <출결부...> [--코멘트없이]
"""

import sys
import os
import re
import glob
import html
import hashlib
import collections
import statistics

import xlrd
from openpyxl import load_workbook

ITEMS = ["서비스", "일관성", "완결성", "장면", "작업량"]
ITEM_HINT = {
    "서비스": "한 줄로 설명되는가",
    "일관성": "한 시스템으로 보이는가",
    "완결성": "빠진 화면·단계가 없는가",
    "장면": "패널에 실릴 장면이 있는가",
    "작업량": "작업량이 보이는가",
}
MAX_COMMENTS = 3        # 한 쪽에 들어갈 만큼만 싣는다


# ─────────────────────────── 명단 ───────────────────────────

def read_roster(path):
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
    return section, students


def near_names(name, idx):
    out = []
    for known in idx:
        if len(known) == len(name) and \
                sum(1 for a, b in zip(known, name) if a != b) == 1:
            out.append(known)
    return out


def clean(raw):
    s = re.sub(r"\s+", "", str(raw))
    mark = None
    if "1분반" in s or "1반" in s:
        mark = "1"
    elif "2분반" in s or "2반" in s:
        mark = "2"
    s = re.sub(r"\(?\d*분반\)?|\(?\d*반\)?", "", s)
    s = re.sub(r"^\d{6,}", "", s)
    m = re.match(r"^(\d{1,2})(?=[가-힣])", s)
    if m and mark is None:
        mark = {"1": "1", "01": "1", "2": "2", "02": "2"}.get(m.group(1))
    s = re.sub(r"^\d+", "", s)
    return re.sub(r"[^\w가-힣]", "", s), mark


def resolve(raw, idx, section):
    name, mark = clean(raw)
    hits = idx.get(name, [])
    if not hits:
        near = near_names(name, idx)
        if len(near) == 1 and len(idx[near[0]]) == 1:
            return idx[near[0]][0]
        return None
    if len(hits) == 1:
        return hits[0]
    for pick in (mark, section):
        if pick:
            same = [h for h in hits if h[1] == pick]
            if len(same) == 1:
                return same[0]
    return None


# ─────────────────────────── 기록지 ───────────────────────────

def read_record(path):
    """기록지 한 부에서 평가자·점수표·최고/최저 블록을 읽는다."""
    ws = load_workbook(path, data_only=True).worksheets[0]

    def text(r, c):
        v = ws.cell(r, c).value
        return "" if v is None else str(v).strip()

    sid = header = None
    best = worst = None
    for r in range(1, ws.max_row + 1):
        line = " ".join(text(r, c) for c in range(1, ws.max_column + 1))
        if "학번" in line and sid is None:
            rest = [text(r, c) for c in range(1, ws.max_column + 1) if text(r, c)]
            if "학번" in rest:
                after = rest[rest.index("학번") + 1:]
                if after:
                    sid = after[0]
        if "발표자" in line and header is None and "기록" not in line:
            header = r
        if "가장 높은 발표" in line:
            best = r
        if "가장 낮은 발표" in line:
            worst = r
    if sid and sid.endswith(".0"):
        sid = sid[:-2]

    scores = []
    if header:
        for r in range(header + 1, (best or ws.max_row + 1)):
            who = ws.cell(r, 2).value
            conv = ws.cell(r, 9).value
            if who and isinstance(conv, (int, float)):
                items = [ws.cell(r, c).value for c in range(3, 8)]
                scores.append((str(who), float(conv),
                               [float(v) if isinstance(v, (int, float)) else None
                                for v in items]))

    def block(start):
        if not start:
            return None
        who = text(start + 1, 2)
        notes = []
        for r in range(start + 2, start + 10):
            q, a = text(r, 2), text(r, 5)
            if q and a:
                notes.append((q, a))
        return (who, notes) if who else None

    return sid, scores, block(best), block(worst)


def read_author_name(path):
    """기록지에 적힌 평가자 이름. 학번이 틀렸을 때 대신 쓴다."""
    ws = load_workbook(path, data_only=True).worksheets[0]
    for r in range(1, min(ws.max_row, 20) + 1):
        texts = [("" if ws.cell(r, c).value is None else str(ws.cell(r, c).value).strip())
                 for c in range(1, ws.max_column + 1)]
        if "이름" in texts:
            rest = [t for t in texts[texts.index("이름") + 1:] if t]
            if rest:
                return rest[0]
    return ""


# ─────────────────────────── 쪽 만들기 ───────────────────────────

CSS = """
@page { size: A4; margin: 14mm 15mm; }
* { box-sizing: border-box; }
body { margin:0; font-family:"Noto Sans KR","Apple SD Gothic Neo","Malgun Gothic",sans-serif;
       color:#111; -webkit-print-color-adjust:exact; }
.page { page-break-after: always; padding: 2mm 0; }
.page:last-child { page-break-after: auto; }
.kicker { font-size:9pt; color:#777; letter-spacing:.02em; }
h1 { font-size:19pt; margin:3px 0 2px; letter-spacing:-.01em; }
.sub { font-size:10pt; color:#555; margin-bottom:10px;
       border-bottom:1.5px solid #111; padding-bottom:9px; }
.big { display:flex; gap:26px; align-items:flex-end; margin:14px 0 4px; }
.score { font-size:40pt; font-weight:700; line-height:1; letter-spacing:-.02em; }
.score small { font-size:13pt; font-weight:400; color:#888; margin-left:3px; }
.meta { font-size:9.5pt; color:#555; line-height:1.7; }
h2 { font-size:11pt; margin:18px 0 7px; padding-bottom:5px;
     border-bottom:1px solid #ddd; }
table { width:100%; border-collapse:collapse; font-size:9.5pt; }
td { padding:4px 0; vertical-align:middle; }
td.nm { width:88px; }
td.ht { width:132px; color:#888; font-size:8.5pt; }
td.bar { padding-right:10px; }
.track { background:#eee; height:9px; position:relative; }
.fill { background:#111; height:9px; }
td.v { width:52px; text-align:right; font-variant-numeric:tabular-nums; }
.picks { font-size:9.5pt; color:#333; line-height:1.8; }
.c { margin:7px 0; font-size:9.5pt; line-height:1.55; }
.c b { display:block; font-size:8.5pt; color:#888; font-weight:400; margin-bottom:1px; }
.foot { margin-top:16px; padding-top:8px; border-top:1px solid #ddd;
        font-size:8.5pt; color:#888; line-height:1.6; }
"""


def esc(s):
    return html.escape(str(s))


def page(name, sid, section, got, items, rank_note, best_n, worst_n,
         goods, bads, section_mean, show_comments):
    mean = sum(got) / len(got)
    out = [f'<div class="page">',
           f'<div class="kicker">서비스디자인 · {esc(section)}분반 · 2026-2학기 1주차</div>',
           f'<h1>{esc(name)} 서로평가 결과</h1>',
           f'<div class="sub">학번 {esc(sid)} · 동료 {len(got)}명이 매긴 점수입니다. '
           f'누가 몇 점을 주었는지는 알려 드리지 않습니다.</div>']

    diff = mean - section_mean
    sign = "높습니다" if diff >= 0 else "낮습니다"
    out.append('<div class="big">'
               f'<div class="score">{mean:.1f}<small>/ 100</small></div>'
               f'<div class="score">{mean/10:.1f}<small>/ 10</small></div>'
               f'<div class="meta">가장 낮은 점수 {min(got):g} · 가장 높은 점수 {max(got):g}<br>'
               f'분반 평균 {section_mean:.1f}점보다 {abs(diff):.1f}점 {sign}</div></div>')
    if rank_note:
        out.append(f'<div class="meta">{esc(rank_note)}</div>')

    out.append("<h2>항목별로 받은 점수</h2><table>")
    for key in ITEMS:
        vals = items.get(key, [])
        if not vals:
            continue
        avg = sum(vals) / len(vals)
        out.append(f'<tr><td class="nm">{esc(key)}</td>'
                   f'<td class="ht">{esc(ITEM_HINT[key])}</td>'
                   f'<td class="bar"><div class="track">'
                   f'<div class="fill" style="width:{avg/5*100:.0f}%"></div></div></td>'
                   f'<td class="v">{avg:.1f} / 5</td></tr>')
    out.append("</table>")

    out.append("<h2>동료들이 꼽은 횟수</h2>")
    out.append(f'<div class="picks">가장 좋았던 발표로 꼽힌 횟수 — <b>{best_n}회</b><br>'
               f'가장 아쉬웠던 발표로 꼽힌 횟수 — <b>{worst_n}회</b></div>')

    if show_comments and (goods or bads):
        if goods:
            out.append("<h2>동료가 적어 준 글 — 좋게 본 점</h2>")
            for q, a in goods[:MAX_COMMENTS]:
                out.append(f'<div class="c"><b>{esc(q)}</b>{esc(a)}</div>')
        if bads:
            out.append("<h2>동료가 적어 준 글 — 아쉬워한 점</h2>")
            for q, a in bads[:MAX_COMMENTS]:
                out.append(f'<div class="c"><b>{esc(q)}</b>{esc(a)}</div>')

    out.append('<div class="foot">이 점수는 1주차 발표를 들은 같은 분반 동료들이 '
               '다섯 항목에 1~5점씩 매긴 것을 100점으로 환산해 평균 낸 값입니다. '
               '한 시점의 의견이므로 그대로 실력을 뜻하지는 않습니다. '
               '항목 가운데 낮게 나온 것이 무엇인지만 보고 다음 작업에 쓰시면 됩니다.</div>')
    out.append("</div>")
    return "\n".join(out)


def main():
    args = [a for a in sys.argv[1:] if a != "--코멘트없이"]
    show_comments = "--코멘트없이" not in sys.argv[1:]
    if len(args) < 3:
        raise SystemExit(__doc__)
    out_dir, rec_dir, roster_paths = args[0], args[1], args[2:]

    rosters = [read_roster(p) for p in roster_paths]
    idx = collections.defaultdict(list)
    by_sid = {}
    for section, students in rosters:
        for name, sid in students:
            idx[re.sub(r"\s+", "", name)].append((sid, section))
            by_sid[sid] = (name, section)

    convs = collections.defaultdict(list)
    items = collections.defaultdict(lambda: collections.defaultdict(list))
    best_n = collections.Counter()
    worst_n = collections.Counter()
    goods = collections.defaultdict(list)
    bads = collections.defaultdict(list)

    seen = set()
    for path in sorted(glob.glob(os.path.join(rec_dir, "*.xlsx"))):
        sid, scores, best, worst = read_record(path)
        key = hashlib.md5(repr((sid, scores)).encode()).hexdigest()
        if key in seen:
            continue
        seen.add(key)
        section = by_sid.get(sid, (None, None))[1]
        if section is None:
            # 학번을 잘못 적은 기록지가 있다. 이름이 명단에 하나뿐이면
            # 그 사람으로 보고 센다. 통째로 버리면 평균이 달라진다.
            guess = idx.get(re.sub(r"\s+", "", read_author_name(path)), [])
            if len(guess) != 1:
                continue
            sid, section = guess[0]

        placed = set()
        for raw, conv, vals in scores:
            who = resolve(raw, idx, section)
            if who is None or who[0] == sid:
                continue
            if who[0] in placed:
                # 같은 이름이 두 줄이면 뒤에 적힌 줄이 다른 분반 사람이다.
                # 집계-서로평가.py 와 같은 규칙으로 맞춘다.
                other = [h for h in idx.get(clean(raw)[0], []) if h[1] != section]
                if len(other) != 1 or other[0][0] in placed:
                    continue
                who = other[0]
            placed.add(who[0])
            convs[who[0]].append(conv)
            for key_name, v in zip(ITEMS, vals):
                if v is not None:
                    items[who[0]][key_name].append(v)

        for block, counter, bag in ((best, best_n, goods), (worst, worst_n, bads)):
            if not block:
                continue
            who = resolve(block[0], idx, section)
            if who and who[0] != sid:
                counter[who[0]] += 1
                bag[who[0]].extend(block[1])

    section_mean = {}
    for section, students in rosters:
        vals = [sum(convs[s]) / len(convs[s]) for _, s in students if convs[s]]
        section_mean[section] = statistics.mean(vals) if vals else 0.0

    pages = []
    made = 0
    for section, students in rosters:
        ranked = sorted((s for _, s in students if convs[s]),
                        key=lambda s: -sum(convs[s]) / len(convs[s]))
        for name, sid in students:
            got = convs.get(sid)
            if not got:
                continue
            place = ranked.index(sid) + 1
            note = f"같은 분반 {len(ranked)}명 가운데 {place}번째 점수입니다."
            pages.append(page(name, sid, section, got, items[sid], note,
                              best_n[sid], worst_n[sid],
                              goods[sid], bads[sid],
                              section_mean[section], show_comments))
            made += 1

    doc = ("<!doctype html><html lang=\"ko\"><head><meta charset=\"utf-8\">"
           "<title>서로평가 결과지</title><style>" + CSS + "</style></head><body>"
           + "\n".join(pages) + "</body></html>")
    path = os.path.join(out_dir, "서비스디자인_서로평가_결과지.html")
    with open(path, "w", encoding="utf-8") as f:
        f.write(doc)
    print(f"결과지 {made}쪽 → {path}")


if __name__ == "__main__":
    main()
