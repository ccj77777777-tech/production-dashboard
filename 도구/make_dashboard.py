"""생산·품질 하루 현황 대시보드 생성기.

사용법: python 도구/make_dashboard.py 2026-11-24  →  docs/index.html

- 데이터/ 의 엑셀은 읽기 전용으로만 연다.
- 이상값은 숨기지도 고치지도 않고 집계에 그대로 포함하며 '데이터 확인 필요'로 표시한다.
- 계산 정의는 plan.md "계산 정의" 참고.
"""
import html
import json
import sys
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
OUT = ROOT / "docs" / "index.html"

F_PROD = "생산실적_2026-11.xlsx"
F_QUAL = "품질검사_2026-11.xlsx"
QUAL_SHEET = "검사결과"
F_DEF = "불량이력_2026-11.xlsx"
F_STD = "관리기준.xlsx"

ACH_LIMIT = 150.0  # 로트 달성률 이 값(%) 초과 → 데이터 확인 필요


# ---------------------------------------------------------------- 읽기
def read_sheet(fname, sheet=None):
    wb = openpyxl.load_workbook(DATA / fname, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    head = [str(h).strip() for h in rows[0]]
    out = []
    for i, r in enumerate(rows[1:], start=2):  # 엑셀 행 번호
        if all(v is None for v in r):
            continue
        d = dict(zip(head, r))
        d["_row"] = i
        out.append(d)
    return out


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def day_of(v):
    return str(v)[:10] if v is not None else ""


def pct(a, b):
    return a / b * 100 if b else None


# ---------------------------------------------------------------- 집계
def aggregate(date):
    prod = read_sheet(F_PROD)
    qual = read_sheet(F_QUAL, QUAL_SHEET)
    defects = read_sheet(F_DEF)
    std_rows = read_sheet(F_STD)

    std = {r["라인"]: r for r in std_rows}
    lot_line = {}
    for r in prod:
        lot_line.setdefault(r["로트번호"], r["라인"])
    qual_lots = {r["로트번호"] for r in qual}

    p_day = [r for r in prod if day_of(r["일자"]) == date]
    q_day = [r for r in qual if day_of(r["검사일"]) == date]
    d_day = [r for r in defects if day_of(r["발생일시"]) == date]
    if not p_day and not q_day and not d_day:
        raise SystemExit(f"[오류] {date} 에 해당하는 데이터가 없습니다.")

    # ---- 이상값 (데이터 확인 필요)
    anomalies = []  # {파일, 행, 로트, 라인, 구분, 내용, 영향}

    def flag(src, row, kind, detail, affects):
        anomalies.append({
            "파일": src, "행": row["_row"], "로트": row.get("로트번호"),
            "라인": row.get("라인") or lot_line.get(row.get("로트번호")),
            "구분": kind, "내용": detail, "영향": affects,
        })

    prod_lot_count = Counter(r["로트번호"] for r in prod)
    for r in p_day:
        plan, out = r["계획량(톤)"], r["생산량(톤)"]
        if out is None or out == "":
            flag(F_PROD, r, "생산량 빈칸", f"계획량 {plan}톤, 생산량 빈칸", "생산")
        elif not is_num(out) or out < 0:
            flag(F_PROD, r, "생산량 이상", f"생산량 값 '{out}'", "생산")
        elif is_num(plan) and plan > 0 and out / plan * 100 > ACH_LIMIT:
            flag(F_PROD, r, f"달성률 {ACH_LIMIT:.0f}% 초과",
                 f"계획량 {plan}톤, 생산량 {out}톤 → 로트 달성률 {out / plan * 100:,.1f}%", "생산")
        if not is_num(plan) or plan <= 0:
            flag(F_PROD, r, "계획량 이상", f"계획량 값 '{plan}'", "생산")
        if prod_lot_count[r["로트번호"]] > 1:
            flag(F_PROD, r, "같은 로트 중복",
                 f"로트번호가 생산실적에 {prod_lot_count[r['로트번호']]}행 있음 (이 행도 집계에 포함)", "생산")
        if r["로트번호"] not in qual_lots:
            flag(F_PROD, r, "검사 기록 없음", "품질검사(검사결과)에 이 로트가 없음 (검사일 기준 합격률에는 영향 없음)", "참고")

    qual_lot_count = Counter(r["로트번호"] for r in qual)
    for r in q_day:
        if r["로트번호"] not in lot_line:
            flag(F_QUAL, r, "생산 기록에 없는 로트", "검사 로트가 생산실적에 없어 라인을 알 수 없음", "품질")
        if qual_lot_count[r["로트번호"]] > 1:
            flag(F_QUAL, r, "같은 로트 중복", f"검사결과에 {qual_lot_count[r['로트번호']]}행 있음", "품질")
        if r["판정"] not in ("합격", "불합격"):
            flag(F_QUAL, r, "판정 값 이상", f"판정 '{r['판정']}'", "품질")

    def_lot_count = Counter(r["로트번호"] for r in defects)
    for r in d_day:
        if r["로트번호"] not in lot_line:
            flag(F_DEF, r, "생산 기록에 없는 로트",
                 f"불량이력 로트가 생산실적에 없음 (불량중량 {r['불량중량(톤)']}톤은 집계에 포함)", "불량")
        elif lot_line[r["로트번호"]] != r["라인"]:
            flag(F_DEF, r, "라인 불일치",
                 f"불량이력 라인 {r['라인']} ≠ 생산실적 라인 {lot_line[r['로트번호']]}", "불량")
        if def_lot_count[r["로트번호"]] > 1:
            flag(F_DEF, r, "같은 로트 중복", f"불량이력에 {def_lot_count[r['로트번호']]}행 있음", "불량")
        if not is_num(r["불량중량(톤)"]) or r["불량중량(톤)"] < 0:
            flag(F_DEF, r, "불량중량 이상", f"불량중량 값 '{r['불량중량(톤)']}'", "불량")

    # ---- 라인별 집계 (이상값 포함)
    lines = list(std.keys())
    for src in (p_day, d_day):
        for r in src:
            if r["라인"] not in lines:
                lines.append(r["라인"])
    for r in q_day:
        ln = lot_line.get(r["로트번호"])
        if ln and ln not in lines:
            lines.append(ln)

    acc = {ln: defaultdict(float) for ln in lines}
    for r in p_day:
        a = acc[r["라인"]]
        if is_num(r["계획량(톤)"]):
            a["plan"] += r["계획량(톤)"]
        if is_num(r["생산량(톤)"]):
            a["prod"] += r["생산량(톤)"]
        if is_num(r["비가동(분)"]):
            a["down"] += r["비가동(분)"]
        a["rows"] += 1
    unknown_q = defaultdict(float)
    for r in q_day:
        ln = lot_line.get(r["로트번호"])
        a = acc[ln] if ln else unknown_q
        a["insp"] += 1
        a["pass"] += r["판정"] == "합격"
    for r in d_day:
        if is_num(r["불량중량(톤)"]):
            acc[r["라인"]]["defect"] += r["불량중량(톤)"]
        acc[r["라인"]]["defect_n"] += 1

    flagged = defaultdict(set)  # 라인 → 영향 받는 영역
    for a in anomalies:
        flagged[a["라인"]].add(a["영향"])

    def build(name, a, std_row, flags):
        ach = pct(a["prod"], a["plan"])
        pr = pct(a["pass"], a["insp"])
        dr = pct(a["defect"], a["prod"])
        return {
            "라인": name,
            "계획량": round(a["plan"], 4), "생산량": round(a["prod"], 4),
            "달성률": ach, "로트행수": int(a["rows"]),
            "검사건수": int(a["insp"]), "합격건수": int(a["pass"]), "합격률": pr,
            "불량건수": int(a["defect_n"]), "불량중량": round(a["defect"], 4), "불량률": dr,
            "비가동": a["down"],
            "목표달성률": std_row.get("목표달성률(%)") if std_row else None,
            "목표합격률": std_row.get("목표합격률(%)") if std_row else None,
            "불량률한계": std_row.get("불량률관리한계(%)") if std_row else None,
            "확인필요": sorted(flags),
            "달성률150초과": ach is not None and ach > ACH_LIMIT,
        }

    line_stats = [build(ln, acc[ln], std.get(ln), flagged.get(ln, set())) for ln in lines]

    tot = defaultdict(float)
    for ln in lines:
        for k, v in acc[ln].items():
            tot[k] += v
    for k, v in unknown_q.items():
        tot[k] += v
    all_flags = {a["영향"] for a in anomalies}
    total = build("전체", tot, None, all_flags)
    total["라인미상검사"] = int(unknown_q["insp"])

    # ---- 관리기준 이탈
    breaches = []
    for s in line_stats:
        if s["목표달성률"] is not None and s["달성률"] is not None and s["달성률"] < s["목표달성률"]:
            breaches.append({"라인": s["라인"], "항목": "달성률",
                             "내용": f"{s['달성률']:,.1f}% < 목표 {s['목표달성률']}%"})
        if s["목표합격률"] is not None and s["합격률"] is not None and s["합격률"] < s["목표합격률"]:
            breaches.append({"라인": s["라인"], "항목": "합격률",
                             "내용": f"{s['합격률']:,.1f}% < 목표 {s['목표합격률']}%"})
        if s["불량률한계"] is not None and s["불량률"] is not None and s["불량률"] > s["불량률한계"]:
            breaches.append({"라인": s["라인"], "항목": "불량률",
                             "내용": f"{s['불량률']:,.2f}% > 한계 {s['불량률한계']}%"})
    for r in p_day:
        need = std.get(r["라인"], {}).get("비가동사유필수(분)")
        if need is not None and is_num(r["비가동(분)"]) and r["비가동(분)"] >= need and not r["비가동사유"]:
            breaches.append({"라인": r["라인"], "항목": "비가동 사유 누락",
                             "내용": f"{r['로트번호']} 비가동 {r['비가동(분)']}분 (≥{need}분) 인데 사유 빈칸"})

    return {
        "기준일": date, "전체": total, "라인별": line_stats,
        "관리기준이탈": breaches, "데이터확인필요": anomalies,
        "건수": {"생산행": len(p_day), "검사": len(q_day), "불량": len(d_day)},
    }


# ---------------------------------------------------------------- 표시 형식
def e(v):
    return html.escape(str(v), quote=True)


def f_t(v):
    return "—" if v is None else f"{v:,.2f}"


def f_p(v, d=1):
    return "—" if v is None else f"{v:,.{d}f}%"


BADGE = '<span class="badge warn" title="원본 데이터에 말이 안 되는 값이 있습니다. 아래 \'데이터 확인 필요\' 목록 참고">⚠ 데이터 확인 필요</span>'
BAD = '<span class="badge bad">▲ 기준 이탈</span>'


# ---------------------------------------------------------------- SVG 막대
def hbar_svg(title, rows, axis_max, fmt, ref_name, label_id):
    """rows: [{name, value, ref, bad, check}] — 가로 막대, 축 밖 값은 잘라 그리고 실제 값을 적는다."""
    W, L, R = 470, 74, 150
    PW = W - L - R
    top, rh, bh = 30, 52, 22
    H = top + rh * len(rows) + 26
    x = lambda v: L + PW * max(0.0, min(v, axis_max)) / axis_max
    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-labelledby="{label_id}" class="chart">',
           f'<title id="{label_id}">{e(title)}</title>']
    # 격자·눈금
    step = next(st for st in (0.5, 1, 2, 2.5, 5, 10, 25, 50, 100) if axis_max / st <= 6)
    n = int(round(axis_max / step))
    for i in range(n + 1):
        v = step * i
        xx = x(v)
        out.append(f'<line x1="{xx:.1f}" y1="{top - 6}" x2="{xx:.1f}" y2="{H - 22}" class="grid"/>')
        out.append(f'<text x="{xx:.1f}" y="{H - 6}" class="tick" text-anchor="middle">{e(fmt(v, axis=True))}</text>')
    for i, r in enumerate(rows):
        y = top + i * rh + (rh - bh) / 2
        cy = y + bh / 2
        out.append(f'<text x="{L - 10}" y="{cy + 4:.1f}" class="lab" text-anchor="end">{e(r["name"])}</text>')
        v = r["value"]
        tip = f'{r["name"]} {title}: ' + ("값 없음" if v is None else fmt(v))
        if r["ref"] is not None:
            tip += f' / {ref_name} {fmt(r["ref"])}'
        if v is None:
            out.append(f'<text x="{L + 4}" y="{cy + 4:.1f}" class="val">값 없음</text>')
        else:
            x1 = x(v)
            cls = "bar bad" if r["bad"] else "bar"
            if x1 - L >= 1:
                rr = min(4, (x1 - L) / 2, bh / 2)
                out.append(
                    f'<path class="{cls}" d="M{L},{y:.1f} H{x1 - rr:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + rr:.1f} '
                    f'V{y + bh - rr:.1f} Q{x1:.1f},{y + bh:.1f} {x1 - rr:.1f},{y + bh:.1f} H{L} Z">'
                    f'<title>{e(tip)}</title></path>')
            clipped = v > axis_max
            if clipped:  # 축 밖: 물결 절단 표시
                bx = x1 - 16
                out.append(f'<path class="cut" d="M{bx},{y - 3:.1f} l-5,{bh + 6} M{bx + 6},{y - 3:.1f} l-5,{bh + 6}"/>')
            label = fmt(v) + (" (축 밖)" if clipped else "")
            out.append(f'<text x="{x1 + 8:.1f}" y="{cy + 4:.1f}" class="val">{e(label)}</text>')
            if r["check"]:
                out.append(f'<text x="{x1 + 8:.1f}" y="{cy + 20:.1f}" class="valwarn">⚠ 데이터 확인 필요</text>')
            elif r["bad"]:
                out.append(f'<text x="{x1 + 8:.1f}" y="{cy + 20:.1f}" class="valbad">▲ 기준 이탈</text>')
        if r["ref"] is not None:
            rx = x(r["ref"])
            out.append(f'<line x1="{rx:.1f}" y1="{y - 5:.1f}" x2="{rx:.1f}" y2="{y + bh + 5:.1f}" class="ref"/>')
    refs = {r["ref"] for r in rows if r["ref"] is not None}
    if len(refs) == 1:
        rv = refs.pop()
        out.append(f'<text x="{x(rv):.1f}" y="{top - 12}" class="reflab" text-anchor="middle">{e(ref_name)} {e(fmt(rv))}</text>')
    out.append("</svg>")
    return "\n".join(out)


def nice_max(v):
    for m in (1, 2, 2.5, 5, 10, 20, 25, 50, 100, 150, 200):
        if v <= m:
            return m
    return v


# ---------------------------------------------------------------- HTML
CSS = """
:root{--page:#f9f9f9;--surface:#ffffff;--ink:#191919;--ink2:#666666;--line:#e7e7e7;
--series:#257de0;--critical:#dc3c3d;--warn:#fbb315;--warn-bg:#fff4d6;--warn-ink:#6b4a00;
--bad-bg:#fde8e8;--bad-ink:#a51f20;--ok:#0aac23;}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--page:#0b0b0b;--surface:#191919;--ink:#efefef;
--ink2:#9c9c9c;--line:#303030;--series:#338ced;--warn-bg:#3a2e0a;--warn-ink:#ffd36b;--bad-bg:#3b1717;--bad-ink:#ff8a8a;}}
:root[data-theme="dark"]{--page:#0b0b0b;--surface:#191919;--ink:#efefef;--ink2:#9c9c9c;--line:#303030;
--series:#338ced;--warn-bg:#3a2e0a;--warn-ink:#ffd36b;--bad-bg:#3b1717;--bad-ink:#ff8a8a;}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);
font-family:"Malgun Gothic","Apple SD Gothic Neo","Noto Sans KR",system-ui,sans-serif;font-size:15px;line-height:1.5}
.wrap{max-width:1080px;margin:0 auto;padding:24px 16px 48px}
header{display:flex;flex-wrap:wrap;align-items:baseline;justify-content:space-between;gap:8px;margin-bottom:20px}
h1{font-size:22px;margin:0}
.date{font-size:15px;color:var(--ink2)}.date b{color:var(--ink);font-size:20px;margin-left:6px}
h2{font-size:17px;margin:32px 0 10px}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(200px,100%),1fr));gap:12px}
.card{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.card.warn{border:2px solid var(--warn)}
.card .k{font-size:13px;color:var(--ink2)}
.card .v{font-size:30px;font-weight:700;margin:2px 0 4px;font-variant-numeric:tabular-nums;word-break:break-all}
.card .s{font-size:12px;color:var(--ink2)}
.badge{display:inline-block;font-size:12px;font-weight:700;border-radius:6px;padding:1px 7px;white-space:nowrap}
.badge.warn{background:var(--warn);color:#0b0b0b}
.badge.bad{background:var(--bad-bg);color:var(--bad-ink)}
.badge.ok{color:var(--ink2);font-weight:400}
.tbl{overflow-x:auto;background:var(--surface);border:1px solid var(--line);border-radius:10px}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:8px 10px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}
th{font-size:12px;color:var(--ink2);font-weight:600;background:var(--surface)}
td.l,th.l{text-align:left}td.txt{white-space:normal;min-width:220px}tr:last-child td{border-bottom:0}
tr.total td{font-weight:700;border-top:2px solid var(--line)}
td.flag{background:var(--warn-bg);color:var(--warn-ink);font-weight:700}
td.breach{background:var(--bad-bg);color:var(--bad-ink);font-weight:700}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(320px,100%),1fr));gap:12px}
.chartbox{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px 14px}
.chartbox h3{font-size:14px;margin:0}.chartbox p{font-size:12px;color:var(--ink2);margin:2px 0 6px}
svg.chart{width:100%;height:auto;display:block}
svg .grid{stroke:var(--line);stroke-width:1}
svg .tick{fill:var(--ink2);font-size:12px}
svg .lab{fill:var(--ink);font-size:14px}
svg .val{fill:var(--ink);font-size:14px;font-weight:700}
svg .valwarn{fill:var(--warn-ink);font-size:12px;font-weight:700}
svg .valbad{fill:var(--bad-ink);font-size:12px;font-weight:700}
svg .bar{fill:var(--series)}svg .bar.bad{fill:var(--critical)}
svg .bar:hover{opacity:.8}
svg .cut{stroke:var(--surface);stroke-width:3}
svg .ref{stroke:var(--ink);stroke-width:2;stroke-dasharray:3 2}
svg .reflab{fill:var(--ink2);font-size:12px}
.alert{background:var(--warn-bg);border:2px solid var(--warn);border-radius:10px;padding:2px 0}
.alert h2{margin:12px 16px 4px;color:var(--warn-ink)}
.alert p{margin:0 16px 10px;font-size:13px;color:var(--warn-ink)}
.alert .tbl{border-radius:0 0 8px 8px;border:0}
.empty{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px 16px;color:var(--ink2)}
footer{margin-top:36px;font-size:12px;color:var(--ink2)}
footer li{margin:2px 0}
"""


def render(res):
    t = res["전체"]
    date = res["기준일"]
    lines = res["라인별"]
    anomalies = res["데이터확인필요"]
    breaches = res["관리기준이탈"]
    breach_keys = {(b["라인"], b["항목"]) for b in breaches}

    def card(key, value, sub, warn):
        return (f'<div class="card{" warn" if warn else ""}"><div class="k">{e(key)}</div>'
                f'<div class="v">{e(value)}</div><div class="s">{sub}</div>'
                f'{BADGE if warn else ""}</div>')

    pw, qw, dw = "생산" in t["확인필요"], "품질" in t["확인필요"], ("불량" in t["확인필요"] or "생산" in t["확인필요"])
    cards = "".join([
        card("전체 생산량", f"{f_t(t['생산량'])} 톤", f"계획 {f_t(t['계획량'])}톤 · 생산 {t['로트행수']}행", pw),
        card("달성률", f_p(t["달성률"]), "생산량 합 ÷ 계획량 합", pw),
        card("합격률", f_p(t["합격률"]), f"검사일 {date} · 합격 {t['합격건수']} / 검사 {t['검사건수']}건", qw),
        card("불량률", f_p(t["불량률"], 2), f"불량 {t['불량건수']}건 {f_t(t['불량중량'])}톤 ÷ 생산량", dw),
    ])

    # 라인별 표
    trs = []
    for s in lines + [t]:
        is_total = s is t
        f = s["확인필요"]

        def td(val, area=None, breach=None):
            cls = []
            if area and any(a in f for a in area):
                cls.append("flag")
            elif breach and (s["라인"], breach) in breach_keys:
                cls.append("breach")
            mark = " ⚠" if "flag" in cls else (" ▲" if "breach" in cls else "")
            return f'<td class="{" ".join(cls)}">{e(val)}{mark}</td>'

        state = []
        if f:
            state.append(BADGE)
        if not is_total and any(b == s["라인"] for b, _ in breach_keys):
            state.append(BAD)
        if not state:
            state.append('<span class="badge ok">정상</span>')
        trs.append(
            f'<tr class="{"total" if is_total else ""}"><td class="l">{e(s["라인"])}</td>'
            + td(f_t(s["계획량"]), ["생산"]) + td(f_t(s["생산량"]), ["생산"])
            + td(f_p(s["달성률"]), ["생산"], "달성률")
            + f'<td>{s["검사건수"]}</td>' + td(f_p(s["합격률"]), ["품질"], "합격률")
            + td(f_t(s["불량중량"]), ["불량"]) + td(f_p(s["불량률"], 2), ["불량", "생산"], "불량률")
            + td(f'{s["비가동"]:,.0f}', None, "비가동 사유 누락") + '<td class="l">' + " ".join(state) + '</td></tr>')
    table = ('<div class="tbl"><table><thead><tr><th class="l">라인</th><th>계획량(톤)</th><th>생산량(톤)</th>'
             '<th>달성률</th><th>검사 건수</th><th>합격률</th><th>불량중량(톤)</th><th>불량률</th>'
             '<th>비가동(분)</th><th class="l">상태</th></tr></thead><tbody>' + "".join(trs) + "</tbody></table></div>")
    if t.get("라인미상검사"):
        table += f'<p class="s">※ 라인을 알 수 없는 검사 {t["라인미상검사"]}건은 전체 합격률에만 포함</p>'

    # 차트
    def pfmt(d):
        return lambda v, axis=False: f"{v:,.0f}%" if axis else f"{v:,.{d}f}%"

    ach_rows = [{"name": s["라인"], "value": s["달성률"], "ref": s["목표달성률"],
                 "bad": (s["라인"], "달성률") in breach_keys, "check": "생산" in s["확인필요"]} for s in lines]
    ach_svg = hbar_svg("라인별 달성률", ach_rows, ACH_LIMIT, pfmt(1), "목표", "c-ach")
    dvals = [s["불량률"] for s in lines if s["불량률"] is not None] + [s["불량률한계"] or 0 for s in lines]
    d_max = nice_max(max(dvals + [1]) * 1.15)
    def_rows = [{"name": s["라인"], "value": s["불량률"], "ref": s["불량률한계"],
                 "bad": (s["라인"], "불량률") in breach_keys,
                 "check": bool({"불량", "생산"} & set(s["확인필요"]))} for s in lines]
    def_svg = hbar_svg("라인별 불량률", def_rows, d_max,
                       lambda v, axis=False: f"{v:,.1f}%" if axis else f"{v:,.2f}%", "한계", "c-def")

    # 관리기준 이탈
    if breaches:
        brows = "".join(f'<tr><td class="l">{e(b["라인"])}</td><td class="l">{e(b["항목"])}</td>'
                        f'<td class="l txt">{e(b["내용"])}</td></tr>' for b in breaches)
        breach_html = ('<div class="tbl"><table><thead><tr><th class="l">라인</th><th class="l">항목</th>'
                       '<th class="l">내용</th></tr></thead><tbody>' + brows + "</tbody></table></div>")
    else:
        breach_html = '<div class="empty">관리기준 이탈 없음</div>'

    # 데이터 확인 필요
    if anomalies:
        arows = "".join(
            f'<tr><td class="l">{e(a["구분"])}</td><td class="l">{e(a["로트"])}</td><td class="l">{e(a["라인"] or "—")}</td>'
            f'<td class="l">{e(a["파일"])} {a["행"]}행</td><td class="l txt">{e(a["내용"])}</td></tr>' for a in anomalies)
        anomaly_html = (
            f'<section class="alert" id="check"><h2>⚠ 데이터 확인 필요 ({len(anomalies)}건)</h2>'
            '<p>아래 값은 고치거나 빼지 않고 원본 그대로 위 집계에 포함했습니다. 원본 엑셀을 확인해 주세요.</p>'
            '<div class="tbl"><table><thead><tr><th class="l">구분</th><th class="l">로트번호</th><th class="l">라인</th>'
            '<th class="l">위치</th><th class="l">내용(원본 값)</th></tr></thead><tbody>' + arows + "</tbody></table></div></section>")
    else:
        anomaly_html = '<h2>데이터 확인 필요</h2><div class="empty">해당 없음</div>'

    data_json = json.dumps(res, ensure_ascii=False, default=str).replace("</", "<\\/")
    return f"""<!doctype html>
<html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>생산·품질 하루 현황</title>
<style>{CSS}</style></head>
<body><div class="wrap">
<header><h1>생산·품질 하루 현황</h1><div class="date">기준일<b>{e(date)}</b></div></header>
{('<p><a href="#check" class="badge warn">⚠ 데이터 확인 필요 ' + str(len(anomalies)) + '건 — 아래 목록 보기</a></p>') if anomalies else ''}
<section class="cards">{cards}</section>
<h2>라인별 현황</h2>{table}
<h2>라인별 그래프</h2>
<div class="charts">
<div class="chartbox"><h3>라인별 달성률</h3><p>점선 = 목표 달성률 · 축은 0~{ACH_LIMIT:.0f}%, 넘는 값은 잘라 그리고 실제 값 표기</p>{ach_svg}</div>
<div class="chartbox"><h3>라인별 불량률</h3><p>점선 = 불량률 관리한계 · 빨간 막대 = 한계 초과</p>{def_svg}</div>
</div>
<h2>관리기준 이탈</h2>{breach_html}
<div style="height:24px"></div>
{anomaly_html}
<footer><ul>
<li>달성률 = 생산량 합 ÷ 계획량 합 (기준일 생산실적 전 행, 이상값 포함 · 생산량 빈칸은 더하지 않음)</li>
<li>합격률 = 합격 건수 ÷ 검사 건수 (검사일 = 기준일, 라인은 로트번호로 생산실적에서 찾음)</li>
<li>불량률 = 불량중량 합 (발생일시 = 기준일) ÷ 생산량 합</li>
<li>원본: {e(F_PROD)}, {e(F_QUAL)}(검사결과), {e(F_DEF)}, {e(F_STD)} · 가상 데이터</li>
<li>생성: python 도구/make_dashboard.py {e(date)}</li>
</ul></footer>
</div>
<script type="application/json" id="dashboard-data">{data_json}</script>
</body></html>
"""


def main():
    if len(sys.argv) != 2:
        raise SystemExit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    date = sys.argv[1]
    try:
        datetime.strptime(date, "%Y-%m-%d")
    except ValueError:
        raise SystemExit(f"[오류] 날짜 형식이 아닙니다: {date} (예: 2026-11-24)")
    res = aggregate(date)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    OUT.write_text(render(res), encoding="utf-8")

    # 터미널 요약
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    t = res["전체"]
    print(f"기준일 {date}  →  {OUT.relative_to(ROOT)}")
    print(f"{'라인':<8}{'계획량':>10}{'생산량':>12}{'달성률':>12}{'검사':>6}{'합격률':>9}{'불량중량':>9}{'불량률':>9}{'비가동':>7}")
    for s in res["라인별"] + [t]:
        print(f"{s['라인']:<8}{f_t(s['계획량']):>10}{f_t(s['생산량']):>12}{f_p(s['달성률']):>12}"
              f"{s['검사건수']:>6}{f_p(s['합격률']):>9}{f_t(s['불량중량']):>9}{f_p(s['불량률'], 2):>9}{s['비가동']:>7,.0f}")
    print(f"\n관리기준 이탈 {len(res['관리기준이탈'])}건")
    for b in res["관리기준이탈"]:
        print(f"  - {b['라인']} {b['항목']}: {b['내용']}")
    print(f"데이터 확인 필요 {len(res['데이터확인필요'])}건")
    for a in res["데이터확인필요"]:
        print(f"  - [{a['구분']}] {a['로트']} ({a['라인']}) {a['파일']} {a['행']}행: {a['내용']}")


if __name__ == "__main__":
    main()
