"""생산·품질 하루 현황 대시보드 생성기.

사용법: python 도구/make_dashboard.py 2026-11-24  →  docs/index.html

- 데이터/ 의 엑셀은 읽기 전용으로만 연다.
- 이상값은 숨기지도 고치지도 않고 집계에 그대로 포함하며 '데이터 확인 필요'로 표시한다.
- 계산 정의는 plan.md "계산 정의" 참고.
"""
import html
import json
import math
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

    # ---- 로트 상세 (기준일 생산실적 전 행, 원본 값 그대로)
    qual_by_lot = {}
    for r in qual:
        qual_by_lot.setdefault(r["로트번호"], r)
    row_flags = defaultdict(list)
    for a in anomalies:
        row_flags[(a["파일"], a["행"])].append(a["구분"])
    def_by_lot = defaultdict(list)
    for r in d_day:
        def_by_lot[r["로트번호"]].append(r)
    lots = []
    for r in p_day:
        plan, out = r["계획량(톤)"], r["생산량(톤)"]
        q = qual_by_lot.get(r["로트번호"])
        lots.append({
            "행": r["_row"], "로트": r["로트번호"], "라인": r["라인"], "근무": r["근무"], "교대조": r["교대조"],
            "강종": r["강종"], "계획량": plan, "생산량": out,
            "달성률": out / plan * 100 if is_num(out) and is_num(plan) and plan > 0 else None,
            "비가동": r["비가동(분)"], "비가동사유": r["비가동사유"],
            "판정": q["판정"] if q else None, "검사일": day_of(q["검사일"]) if q else None,
            "불량": [{"유형": d["불량유형"], "중량": d["불량중량(톤)"], "조치": d["조치"]}
                   for d in def_by_lot.get(r["로트번호"], [])],
            "확인필요": row_flags.get((F_PROD, r["_row"]), []),
        })

    # ---- 불량유형별 (라인 필터별로 미리 계산)
    def_types = {}
    for key in ["전체"] + lines:
        agg = {}
        for r in d_day:
            if key != "전체" and r["라인"] != key:
                continue
            t_ = agg.setdefault(r["불량유형"], {"유형": r["불량유형"], "건수": 0, "중량": 0.0, "로트": []})
            t_["건수"] += 1
            if is_num(r["불량중량(톤)"]):
                t_["중량"] = round(t_["중량"] + r["불량중량(톤)"], 4)
            t_["로트"].append(r["로트번호"])
        def_types[key] = sorted(agg.values(), key=lambda v: -v["중량"])

    return {
        "기준일": date, "전체": total, "라인별": line_stats,
        "관리기준이탈": breaches, "데이터확인필요": anomalies,
        "로트": lots, "불량유형별": def_types,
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


# ---------------------------------------------------------------- SVG 공통
def nice_step(span, max_ticks=6):
    raw = span / max_ticks if span > 0 else 1
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


def nice_max(v):
    if not v or v <= 0:
        return 1
    st = nice_step(v, 5)
    return math.ceil(v / st - 1e-9) * st


def bar_path(x0, x1, y, h, cls, extra=""):
    if x1 - x0 < 0.5:
        return ""
    r = min(4, (x1 - x0) / 2, h / 2)
    return (f'<path class="{cls}" {extra} d="M{x0:.1f},{y:.1f} H{x1 - r:.1f} Q{x1:.1f},{y:.1f} {x1:.1f},{y + r:.1f} '
            f'V{y + h - r:.1f} Q{x1:.1f},{y + h:.1f} {x1 - r:.1f},{y + h:.1f} H{x0:.1f} Z"/>')


def hbar_svg(title, rows, axis_max, fmt, ref_name, label_id, pick="line"):
    """가로 막대. rows: [{key, name, value, ref, bad, check, tip}].
    축 밖 값은 잘라 그리고 실제 값을 적는다. 각 행 전체가 툴팁·클릭 영역."""
    W, L, R = 470, 74, 150
    PW = W - L - R
    top, rh, bh = 30, 52, 22
    H = top + rh * len(rows) + 26
    x = lambda v: L + PW * max(0.0, min(v, axis_max)) / axis_max
    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-labelledby="{label_id}" class="chart">',
           f'<title id="{label_id}">{e(title)}</title>']
    step = nice_step(axis_max, 5)
    n = int(round(axis_max / step))
    for i in range(n + 1):
        xx = x(step * i)
        out.append(f'<line x1="{xx:.1f}" y1="{top - 6}" x2="{xx:.1f}" y2="{H - 22}" class="grid"/>')
        out.append(f'<text x="{xx:.1f}" y="{H - 6}" class="tick" text-anchor="middle">{e(fmt(step * i, axis=True))}</text>')
    for i, r in enumerate(rows):
        y = top + i * rh + (rh - bh) / 2
        cy = y + bh / 2
        out.append(f'<g class="crow" data-{pick}="{e(r["key"])}">')
        out.append(f'<text x="{L - 10}" y="{cy + 4:.1f}" class="lab" text-anchor="end">{e(r["name"])}</text>')
        v = r["value"]
        if v is None:
            out.append(f'<text x="{L + 4}" y="{cy + 4:.1f}" class="val">값 없음</text>')
        else:
            x1 = x(v)
            out.append(bar_path(L, x1, y, bh, "bar bad" if r["bad"] else "bar"))
            clipped = v > axis_max
            if clipped:
                bx = x1 - 16
                out.append(f'<path class="cut" d="M{bx},{y - 3:.1f} l-5,{bh + 6} M{bx + 6},{y - 3:.1f} l-5,{bh + 6}"/>')
            out.append(f'<text x="{x1 + 8:.1f}" y="{cy + 4:.1f}" class="val">{e(fmt(v) + (" (축 밖)" if clipped else ""))}</text>')
            if r["check"]:
                out.append(f'<text x="{x1 + 8:.1f}" y="{cy + 20:.1f}" class="valwarn">⚠ 데이터 확인 필요</text>')
            elif r["bad"]:
                out.append(f'<text x="{x1 + 8:.1f}" y="{cy + 20:.1f}" class="valbad">▲ 기준 이탈</text>')
        if r.get("ref") is not None:
            rx = x(r["ref"])
            out.append(f'<line x1="{rx:.1f}" y1="{y - 5:.1f}" x2="{rx:.1f}" y2="{y + bh + 5:.1f}" class="ref"/>')
        out.append(f'<rect class="hit" x="0" y="{top + i * rh}" width="{W}" height="{rh}" tabindex="0" role="button" '
                   f'data-pick-{pick}="{e(r["key"])}" data-tip="{e(r["tip"])}" aria-label="{e(r["tip"])}"/>')
        out.append("</g>")
    refs = {r.get("ref") for r in rows if r.get("ref") is not None}
    if len(refs) == 1:
        rv = refs.pop()
        out.append(f'<text x="{x(rv):.1f}" y="{top - 12}" class="reflab" text-anchor="middle">{e(ref_name)} {e(fmt(rv))}</text>')
    out.append("</svg>")
    return "\n".join(out)


# ---------------------------------------------------------------- HTML
CSS = """
:root{--page:#f9f9f9;--surface:#ffffff;--ink:#191919;--ink2:#666666;--line:#e7e7e7;
--series:#257de0;--critical:#dc3c3d;--warn:#fbb315;--warn-bg:#fff4d6;--warn-ink:#6b4a00;
--bad-bg:#fde8e8;--bad-ink:#a51f20;--hl:#257de0;--tip-bg:#191919;--tip-ink:#ffffff;}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--page:#0b0b0b;--surface:#191919;--ink:#efefef;
--ink2:#9c9c9c;--line:#303030;--series:#338ced;--warn-bg:#3a2e0a;--warn-ink:#ffd36b;--bad-bg:#3b1717;--bad-ink:#ff8a8a;
--hl:#6aabf1;--tip-bg:#efefef;--tip-ink:#191919;}}
:root[data-theme="dark"]{--page:#0b0b0b;--surface:#191919;--ink:#efefef;--ink2:#9c9c9c;--line:#303030;
--series:#338ced;--warn-bg:#3a2e0a;--warn-ink:#ffd36b;--bad-bg:#3b1717;--bad-ink:#ff8a8a;--hl:#6aabf1;--tip-bg:#efefef;--tip-ink:#191919;}
*{box-sizing:border-box}[hidden]{display:none!important}html{scroll-padding-top:110px}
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
.badge.info{background:var(--line);color:var(--ink);font-weight:400}
.tbl{overflow-x:auto;background:var(--surface);border:1px solid var(--line);border-radius:10px}
table{border-collapse:collapse;width:100%;font-variant-numeric:tabular-nums}
th,td{padding:8px 10px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}
th{font-size:12px;color:var(--ink2);font-weight:600;background:var(--surface)}
td.l,th.l{text-align:left}td.txt{white-space:normal;min-width:220px}tr:last-child td{border-bottom:0}
tr.total td{font-weight:700;border-top:2px solid var(--line)}
tr[data-pick-line]{cursor:pointer}
td.flag{background:var(--warn-bg);color:var(--warn-ink);font-weight:700}
td.breach{background:var(--bad-bg);color:var(--bad-ink);font-weight:700}
.filters{position:sticky;top:0;z-index:5;display:flex;flex-wrap:wrap;align-items:center;gap:8px 16px;
background:var(--page);padding:10px 0;margin-top:24px;border-bottom:1px solid var(--line)}
.seg{display:flex;flex-wrap:wrap;align-items:center;gap:4px;font-size:13px;color:var(--ink2)}
.seg span{margin-right:4px}
button{font:inherit;font-size:13px;color:var(--ink);background:var(--surface);border:1px solid var(--line);
border-radius:6px;padding:4px 10px;cursor:pointer}
button[aria-pressed="true"]{background:var(--ink);color:var(--surface);border-color:var(--ink)}
button:focus-visible,[tabindex]:focus-visible{outline:2px solid var(--hl);outline-offset:2px}
.fnote{font-size:12px;color:var(--ink2)}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(440px,100%),1fr));gap:12px}
.chartbox{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px 14px}
.chartbox h3{font-size:14px;margin:0}.chartbox p{font-size:12px;color:var(--ink2);margin:2px 0 6px}
.cbar{display:flex;justify-content:space-between;align-items:flex-start;gap:8px;flex-wrap:wrap}
svg.chart{width:100%;height:auto;display:block}
svg .grid{stroke:var(--line);stroke-width:1}
svg .tick{fill:var(--ink2);font-size:12px}
svg .lab{fill:var(--ink);font-size:14px}
svg .val{fill:var(--ink);font-size:14px;font-weight:700}
svg .valwarn{fill:var(--warn-ink);font-size:12px;font-weight:700}
svg .valbad{fill:var(--bad-ink);font-size:12px;font-weight:700}
svg .bar{fill:var(--series)}svg .bar.bad{fill:var(--critical)}
svg .cut{stroke:var(--surface);stroke-width:3}
svg .ref{stroke:var(--ink);stroke-width:2;stroke-dasharray:3 2}
svg .reflab{fill:var(--ink2);font-size:12px}
svg .hit{fill:transparent;cursor:pointer}
svg .crow:hover .bar{opacity:.8}
svg .crow.sel .lab{font-weight:700}
.dim{opacity:.28;transition:opacity .15s}
.lotchart{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:8px 0}
.lotrow,.lothead{display:grid;grid-template-columns:200px 1fr 230px;grid-template-areas:"lab bar val";
align-items:center;gap:4px 12px;padding:6px 14px}
.lotrow{border-top:1px solid var(--line);cursor:default}
.lotrow.warn{background:var(--warn-bg)}
.lotrow.hl{box-shadow:inset 4px 0 0 var(--hl);background:color-mix(in srgb,var(--hl) 12%,var(--surface))}
.lotrow.flash{animation:flash 1.2s}
@keyframes flash{0%,60%{box-shadow:inset 0 0 0 3px var(--hl)}}
.lotlab{grid-area:lab;font-size:13px;line-height:1.3}.lotlab small{display:block;color:var(--ink2);font-size:12px}
.lotrow svg{grid-area:bar;width:100%;height:28px;display:block}
.lotval{grid-area:val;font-size:13px;line-height:1.35;font-variant-numeric:tabular-nums}
.lotval .badge{margin:2px 4px 0 0}
.lotaxis{grid-area:bar;position:relative;height:18px;font-size:11px;color:var(--ink2)}
.lotaxis span{position:absolute;transform:translateX(-50%)}
.lotkey{font-size:12px;color:var(--ink2);padding:0 14px 6px}
.lotkey i{display:inline-block;width:14px;height:8px;border-radius:2px;background:var(--series);margin:0 4px 0 0;vertical-align:middle}
.lotkey b{display:inline-block;width:2px;height:12px;background:var(--ink);margin:0 4px 0 8px;vertical-align:middle}
.lotempty{padding:12px 14px;color:var(--ink2);font-size:13px;border-top:1px solid var(--line)}
svg .pl{stroke:var(--ink);stroke-width:2}
svg .lg{stroke:var(--line);stroke-width:1}
@media (max-width:640px){.lotrow,.lothead{grid-template-columns:1fr 1fr;grid-template-areas:"lab val" "bar bar"}
.lothead .lotlab,.lothead .lotval{display:none}}
#tip{position:fixed;z-index:20;pointer-events:none;background:var(--tip-bg);color:var(--tip-ink);font-size:12px;
line-height:1.45;border-radius:8px;padding:8px 10px;max-width:300px;box-shadow:0 4px 16px rgba(0,0,0,.25)}
#tip .t{font-weight:700;font-size:13px;margin-bottom:2px}
.alert{background:var(--warn-bg);border:2px solid var(--warn);border-radius:10px;padding:2px 0}
.alert h2{margin:12px 16px 4px;color:var(--warn-ink)}
.alert p{margin:0 16px 10px;font-size:13px;color:var(--warn-ink)}
.alert .tbl{border-radius:0 0 8px 8px;border:0}
.alert a{color:var(--hl)}
.empty{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:12px 16px;color:var(--ink2)}
footer{margin-top:36px;font-size:12px;color:var(--ink2)}
footer li{margin:2px 0}
"""

JS = r"""
(function(){
  var state={line:'전체',shift:'전체',type:null};
  var $=function(s,r){return Array.prototype.slice.call((r||document).querySelectorAll(s));};
  var counts=JSON.parse(document.getElementById('lot-counts').textContent);
  function apply(){
    $('[data-filter] button').forEach(function(b){
      b.setAttribute('aria-pressed', String(state[b.parentNode.getAttribute('data-filter')]===b.getAttribute('data-v')));});
    // 라인 강조: 표·그래프·목록
    $('[data-line]').forEach(function(el){
      if(el.classList.contains('lotrow')) return;
      var on=state.line==='전체'||el.getAttribute('data-line')===state.line;
      el.classList.toggle('dim',!on);
      el.classList.toggle('sel',state.line!=='전체'&&on);});
    // 로트 차트: 라인·근무로 거르고, 불량유형 선택 시 강조
    $('.lotrow').forEach(function(el){
      var show=(state.line==='전체'||el.getAttribute('data-line')===state.line)&&
               (state.shift==='전체'||el.getAttribute('data-shift')===state.shift);
      el.hidden=!show;
      var hit=state.type&&(' '+el.getAttribute('data-types')+' ').indexOf(' '+state.type+' ')>=0;
      el.classList.toggle('hl',!!hit);
      el.classList.toggle('dim',!!state.type&&!hit);});
    var c=counts[state.line+'|'+state.shift]||0;
    document.getElementById('lot-count').textContent=c+'행 표시';
    document.getElementById('lot-empty').hidden=c>0;
    // 불량유형 차트: 라인별 버전
    $('[data-for-line]').forEach(function(el){el.hidden=el.getAttribute('data-for-line')!==state.line;});
    $('[data-type]').forEach(function(el){el.classList.toggle('dim',!!state.type&&el.getAttribute('data-type')!==state.type);});
    var tn=document.getElementById('type-note');
    tn.hidden=!state.type;
    if(state.type) document.getElementById('type-name').textContent=state.type;
    document.getElementById('filter-note').textContent=
      state.line==='전체'&&state.shift==='전체'?'':'카드 4개는 항상 전체 기준 · 근무 필터는 로트 차트에만 적용';
  }
  document.addEventListener('click',function(ev){
    var t=ev.target.closest('button[data-v]');
    if(t&&t.parentNode.hasAttribute('data-filter')){state[t.parentNode.getAttribute('data-filter')]=t.getAttribute('data-v');apply();return;}
    t=ev.target.closest('[data-pick-line]');
    if(t){var v=t.getAttribute('data-pick-line');state.line=(state.line===v||v==='전체')?'전체':v;apply();return;}
    t=ev.target.closest('[data-pick-type]');
    if(t){var y=t.getAttribute('data-pick-type');state.type=state.type===y?null:y;apply();
      var first=$('.lotrow.hl').filter(function(r){return !r.hidden;})[0];
      if(first) first.scrollIntoView({behavior:'smooth',block:'center'});return;}
    if(ev.target.closest('#type-clear')){state.type=null;apply();return;}
    t=ev.target.closest('button[data-axis]');
    if(t){$('button[data-axis]').forEach(function(b){b.setAttribute('aria-pressed',String(b===t));});
      $('[data-axis-view]').forEach(function(v){v.hidden=v.getAttribute('data-axis-view')!==t.getAttribute('data-axis');});return;}
    t=ev.target.closest('a[href^="#lot-"]');
    if(t){ev.preventDefault();state.line='전체';state.shift='전체';state.type=null;apply();
      var row=document.getElementById(t.getAttribute('href').slice(1));
      if(row){row.scrollIntoView({behavior:'smooth',block:'center'});row.classList.remove('flash');void row.offsetWidth;row.classList.add('flash');}}
  });
  document.addEventListener('keydown',function(ev){
    if((ev.key==='Enter'||ev.key===' ')&&ev.target.matches('[data-pick-line],[data-pick-type]')){ev.preventDefault();ev.target.dispatchEvent(new MouseEvent('click',{bubbles:true}));}
    if(ev.key==='Escape'){hide();}
  });
  // 툴팁
  var tip=document.getElementById('tip'),cur=null;
  function fill(el){
    if(cur===el) return; cur=el; tip.textContent='';
    el.getAttribute('data-tip').split('\n').forEach(function(s,i){var d=document.createElement('div');if(i===0)d.className='t';d.textContent=s;tip.appendChild(d);});
    tip.hidden=false;}
  function place(x,y){
    var w=tip.offsetWidth,h=tip.offsetHeight,vw=window.innerWidth,vh=window.innerHeight;
    var l=x+14,t=y+14; if(l+w>vw-8) l=Math.max(8,x-w-14); if(t+h>vh-8) t=Math.max(8,y-h-14);
    tip.style.left=l+'px'; tip.style.top=t+'px';}
  function hide(){tip.hidden=true;cur=null;}
  function onPoint(ev){var el=ev.target.closest&&ev.target.closest('[data-tip]');if(el){fill(el);place(ev.clientX,ev.clientY);}else hide();}
  document.addEventListener('pointermove',onPoint);
  document.addEventListener('pointerdown',onPoint);
  document.addEventListener('focusin',function(ev){var el=ev.target.closest('[data-tip]');if(!el)return;fill(el);var r=el.getBoundingClientRect();place(r.left+Math.min(r.width/2,160),r.top+r.height/2);});
  document.addEventListener('focusout',hide);
  window.addEventListener('scroll',hide,{passive:true});
  apply();
})();
"""


def render(res):
    t = res["전체"]
    date = res["기준일"]
    lines = res["라인별"]
    line_names = [s["라인"] for s in lines]
    anomalies = res["데이터확인필요"]
    breaches = res["관리기준이탈"]
    breach_keys = {(b["라인"], b["항목"]) for b in breaches}
    kinds_by_line = defaultdict(list)
    for a in anomalies:
        if a["구분"] not in kinds_by_line[a["라인"]]:
            kinds_by_line[a["라인"]].append(a["구분"])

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

    # ---- 필터 줄
    lot_rows = res["로트"]
    counts = {}
    for ln in ["전체"] + line_names:
        for sh in ("전체", "주간", "야간"):
            counts[f"{ln}|{sh}"] = sum(1 for r in lot_rows if (ln == "전체" or r["라인"] == ln) and (sh == "전체" or r["근무"] == sh))
    shifts = ["전체"] + sorted({r["근무"] for r in lot_rows}, key=lambda s: (s != "주간", s))
    filters = (
        '<div class="filters" role="toolbar" aria-label="필터">'
        '<div class="seg" data-filter="line"><span>라인</span>'
        + "".join(f'<button type="button" data-v="{e(v)}" aria-pressed="{str(v == "전체").lower()}">{e(v)}</button>'
                  for v in ["전체"] + line_names) + '</div>'
        '<div class="seg" data-filter="shift"><span>근무</span>'
        + "".join(f'<button type="button" data-v="{e(v)}" aria-pressed="{str(v == "전체").lower()}">{e(v)}</button>'
                  for v in shifts) + '</div>'
        '<span class="fnote" id="filter-note"></span></div>')

    # ---- 라인별 표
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
        attrs = 'class="total"' if is_total else (
            f'data-line="{e(s["라인"])}" data-pick-line="{e(s["라인"])}" tabindex="0" '
            f'title="클릭하면 {e(s["라인"])}만 강조"')
        trs.append(
            f'<tr {attrs}><td class="l">{e(s["라인"])}</td>'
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

    # ---- 라인별 달성률 (축 2가지)
    def pfmt(d, axis_d=0):
        return lambda v, axis=False: f"{v:,.{axis_d}f}%" if axis else f"{v:,.{d}f}%"

    def ach_tip(s):
        lines_ = [s["라인"], f"달성률 {f_p(s['달성률'])}"]
        if s["달성률"] is not None and s["목표달성률"] is not None:
            lines_[-1] += f" (목표 {s['목표달성률']}%, 차이 {s['달성률'] - s['목표달성률']:+,.1f}%p)"
        lines_.append(f"생산 {f_t(s['생산량'])}톤 / 계획 {f_t(s['계획량'])}톤 · {s['로트행수']}행")
        k = [a["구분"] for a in anomalies if a["라인"] == s["라인"] and a["영향"] == "생산"]
        if k:
            lines_.append("⚠ 데이터 확인 필요: " + ", ".join(dict.fromkeys(k)))
        if (s["라인"], "달성률") in breach_keys:
            lines_.append("▲ 목표 미달")
        lines_.append("클릭: 이 라인만 보기")
        return "\n".join(lines_)

    ach_rows = [{"key": s["라인"], "name": s["라인"], "value": s["달성률"], "ref": s["목표달성률"],
                 "bad": (s["라인"], "달성률") in breach_keys, "check": "생산" in s["확인필요"], "tip": ach_tip(s)}
                for s in lines]
    ach_clip = hbar_svg("라인별 달성률 (0~150%)", ach_rows, ACH_LIMIT, pfmt(1), "목표", "c-ach")
    full_max = nice_max(max([s["달성률"] or 0 for s in lines] + [ACH_LIMIT]))
    ach_full = hbar_svg("라인별 달성률 (전체 값)", ach_rows, full_max, pfmt(1), "목표", "c-ach-full")

    # ---- 라인별 불량률
    def def_tip(s):
        lines_ = [s["라인"], f"불량률 {f_p(s['불량률'], 2)}"]
        if s["불량률"] is not None and s["불량률한계"] is not None:
            lines_[-1] += f" (한계 {s['불량률한계']}%, 차이 {s['불량률'] - s['불량률한계']:+,.2f}%p)"
        lines_.append(f"불량 {s['불량건수']}건 {f_t(s['불량중량'])}톤 ÷ 생산 {f_t(s['생산량'])}톤")
        k = [a["구분"] for a in anomalies if a["라인"] == s["라인"] and a["영향"] in ("생산", "불량")]
        if k:
            lines_.append("⚠ 데이터 확인 필요: " + ", ".join(dict.fromkeys(k)))
        lines_.append("클릭: 이 라인만 보기")
        return "\n".join(lines_)

    dvals = [s["불량률"] for s in lines if s["불량률"] is not None] + [s["불량률한계"] or 0 for s in lines]
    d_max = nice_max(max(dvals + [1]) * 1.15)
    def_rows = [{"key": s["라인"], "name": s["라인"], "value": s["불량률"], "ref": s["불량률한계"],
                 "bad": (s["라인"], "불량률") in breach_keys,
                 "check": bool({"불량", "생산"} & set(s["확인필요"])), "tip": def_tip(s)} for s in lines]
    def_svg = hbar_svg("라인별 불량률", def_rows, d_max,
                       lambda v, axis=False: f"{v:,.1f}%" if axis else f"{v:,.2f}%", "한계", "c-def")

    # ---- 불량유형별 (라인 필터별 버전)
    prod_lots = {r["로트"] for r in lot_rows}
    type_views = []
    tmax = nice_max(max([ty["중량"] for v in res["불량유형별"].values() for ty in v] + [0.1]) * 1.15)
    for key in ["전체"] + line_names:
        types = res["불량유형별"].get(key, [])
        hidden = "" if key == "전체" else " hidden"
        if not types:
            type_views.append(f'<div data-for-line="{e(key)}"{hidden}><div class="lotempty">{e(key)} 불량 없음</div></div>')
            continue
        rows_ = []
        for ty in types:
            missing = [l for l in ty["로트"] if l not in prod_lots]
            tip = [ty["유형"], f"{ty['건수']}건 · {f_t(ty['중량'])}톤", "로트: " + ", ".join(ty["로트"])]
            if missing:
                tip.append("⚠ 기준일 생산실적에 없는 로트: " + ", ".join(missing))
            tip.append("클릭: 로트 차트에서 강조")
            rows_.append({"key": ty["유형"], "name": ty["유형"], "value": ty["중량"], "ref": None, "bad": False,
                          "check": bool(missing), "tip": "\n".join(tip)})
        svg = hbar_svg(f"불량유형별 중량 ({key})", rows_, tmax,
                       lambda v, axis=False: f"{v:,.1f}" if axis else f"{v:,.2f}톤", "", f"c-type-{len(type_views)}",
                       pick="type")
        type_views.append(f'<div data-for-line="{e(key)}"{hidden}>{svg}</div>')

    # ---- 로트별 계획 vs 생산
    plans = [r["계획량"] for r in lot_rows if is_num(r["계획량"])]
    lot_max = nice_max(max(plans + [1]) * 1.2)
    lstep = nice_step(lot_max, 5)
    lticks = [lstep * i for i in range(int(round(lot_max / lstep)) + 1)]
    VW = 400
    lx = lambda v: VW * max(0.0, min(v, lot_max)) / lot_max
    axis_html = "".join(f'<span style="left:{v / lot_max * 100:.2f}%">{v:,.0f}</span>' for v in lticks)
    lot_html = [f'<div class="lothead" aria-hidden="true"><div class="lotlab"></div><div class="lotaxis">{axis_html}</div>'
                f'<div class="lotval"></div></div>']
    for r in lot_rows:
        out, plan = r["생산량"], r["계획량"]
        grid = "".join(f'<line class="lg" x1="{lx(v):.1f}" y1="0" x2="{lx(v):.1f}" y2="28" vector-effect="non-scaling-stroke"/>'
                       for v in lticks[1:-1])
        bar = ""
        if is_num(out):
            bar = bar_path(0, lx(out), 7, 14, "bar")
            if out > lot_max:
                bx = lx(out) - 14
                bar += f'<path class="cut" vector-effect="non-scaling-stroke" d="M{bx},4 l-4,20 M{bx + 5},4 l-4,20"/>'
        pl = (f'<line class="pl" x1="{lx(plan):.1f}" y1="2" x2="{lx(plan):.1f}" y2="26" vector-effect="non-scaling-stroke"/>'
              if is_num(plan) else "")
        svg = f'<svg viewBox="0 0 {VW} 28" preserveAspectRatio="none" aria-hidden="true">{grid}{bar}{pl}</svg>'
        val = ("값 없음" if out is None else f_t(out)) + f" / {f_t(plan) if is_num(plan) else '—'}톤"
        if r["달성률"] is not None:
            val += f" · {r['달성률']:,.1f}%"
        badges = [f'<span class="badge warn">⚠ {e(k)}</span>' for k in r["확인필요"]]
        if r["판정"] == "불합격":
            badges.append('<span class="badge bad">불합격</span>')
        for d in r["불량"]:
            badges.append(f'<span class="badge info">불량 {e(d["유형"])} {f_t(d["중량"])}톤</span>')
        if r["비가동"]:
            badges.append(f'<span class="badge info">비가동 {r["비가동"]}분{" · 사유 빈칸" if not r["비가동사유"] else ""}</span>')
        if out is not None and is_num(out) and out > lot_max:
            val += " (축 밖)"
        tip = [f"{r['로트']} · {r['라인']}",
               f"{r['근무']} {r['교대조']} · {r['강종']}",
               f"생산 {'값 없음' if out is None else f_t(out)}톤 / 계획 {f_t(plan) if is_num(plan) else '—'}톤"
               + (f" · 달성 {r['달성률']:,.1f}%" if r["달성률"] is not None else ""),
               f"판정 {r['판정'] or '기록 없음'}" + (f" (검사일 {r['검사일']})" if r["검사일"] else "")]
        for d in r["불량"]:
            tip.append(f"불량 {d['유형']} {f_t(d['중량'])}톤 → {d['조치']}")
        if r["비가동"]:
            tip.append(f"비가동 {r['비가동']}분 · 사유 {r['비가동사유'] or '빈칸'}")
        if r["확인필요"]:
            tip.append("⚠ 데이터 확인 필요: " + ", ".join(r["확인필요"]))
        types = " ".join(dict.fromkeys(d["유형"] for d in r["불량"]))
        lot_html.append(
            f'<div class="lotrow{" warn" if r["확인필요"] else ""}" id="lot-{r["행"]}" data-line="{e(r["라인"])}" '
            f'data-shift="{e(r["근무"])}" data-types="{e(types)}" tabindex="0" data-tip="{e(chr(10).join(tip))}">'
            f'<div class="lotlab"><b>{e(r["로트"])}</b><small>{e(r["라인"])} · {e(r["근무"])} {e(r["교대조"])} · {e(r["강종"])}</small></div>'
            f'{svg}<div class="lotval">{e(val)}<br>{"".join(badges)}</div></div>')
    lot_html.append('<div class="lotempty" id="lot-empty" hidden>조건에 맞는 로트가 없습니다</div>')

    # ---- 관리기준 이탈
    if breaches:
        brows = "".join(f'<tr data-line="{e(b["라인"])}"><td class="l">{e(b["라인"])}</td><td class="l">{e(b["항목"])}</td>'
                        f'<td class="l txt">{e(b["내용"])}</td></tr>' for b in breaches)
        breach_html = ('<div class="tbl"><table><thead><tr><th class="l">라인</th><th class="l">항목</th>'
                       '<th class="l">내용</th></tr></thead><tbody>' + brows + "</tbody></table></div>")
    else:
        breach_html = '<div class="empty">관리기준 이탈 없음</div>'

    # ---- 데이터 확인 필요
    if anomalies:
        def lot_cell(a):
            if a["파일"] == F_PROD:
                return f'<a href="#lot-{a["행"]}" title="로트 차트에서 보기">{e(a["로트"])}</a>'
            return e(a["로트"])
        arows = "".join(
            f'<tr data-line="{e(a["라인"] or "")}"><td class="l">{e(a["구분"])}</td><td class="l">{lot_cell(a)}</td>'
            f'<td class="l">{e(a["라인"] or "—")}</td>'
            f'<td class="l">{e(a["파일"])} {a["행"]}행</td><td class="l txt">{e(a["내용"])}</td></tr>' for a in anomalies)
        anomaly_html = (
            f'<section class="alert" id="check"><h2>⚠ 데이터 확인 필요 ({len(anomalies)}건)</h2>'
            '<p>아래 값은 고치거나 빼지 않고 원본 그대로 위 집계에 포함했습니다. 원본 엑셀을 확인해 주세요. '
            '로트번호를 누르면 로트 차트의 해당 행으로 이동합니다.</p>'
            '<div class="tbl"><table><thead><tr><th class="l">구분</th><th class="l">로트번호</th><th class="l">라인</th>'
            '<th class="l">위치</th><th class="l">내용(원본 값)</th></tr></thead><tbody>' + arows + "</tbody></table></div></section>")
    else:
        anomaly_html = '<h2>데이터 확인 필요</h2><div class="empty">해당 없음</div>'

    data_json = json.dumps(res, ensure_ascii=False, default=str).replace("</", "<\\/")
    counts_json = json.dumps(counts, ensure_ascii=False)
    return f"""<!doctype html>
<html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>생산·품질 하루 현황</title>
<style>{CSS}</style></head>
<body><div class="wrap">
<header><h1>생산·품질 하루 현황</h1><div class="date">기준일<b>{e(date)}</b></div></header>
{('<p><a href="#check" class="badge warn">⚠ 데이터 확인 필요 ' + str(len(anomalies)) + '건 — 아래 목록 보기</a></p>') if anomalies else ''}
<section class="cards">{cards}</section>
{filters}
<h2>라인별 현황 <span class="fnote">행을 누르면 그 라인만 강조</span></h2>{table}
<h2>라인별 그래프 <span class="fnote">막대에 마우스를 올리거나 탭하면 상세, 누르면 라인 선택</span></h2>
<div class="charts">
<div class="chartbox"><div class="cbar"><div><h3>라인별 달성률</h3><p>점선 = 목표 달성률</p></div>
<div class="seg" role="group" aria-label="달성률 축 범위"><button type="button" data-axis="clip" aria-pressed="true">0~{ACH_LIMIT:.0f}%</button><button type="button" data-axis="full" aria-pressed="false">전체 값</button></div></div>
<div data-axis-view="clip">{ach_clip}<p>축 밖 값은 잘라 그리고 실제 값을 적었습니다</p></div>
<div data-axis-view="full" hidden>{ach_full}<p>원본 값 그대로의 축 — 이상값 때문에 다른 막대가 작아 보일 수 있습니다</p></div></div>
<div class="chartbox"><h3>라인별 불량률</h3><p>점선 = 불량률 관리한계 · 빨간 막대 = 한계 초과</p>{def_svg}</div>
<div class="chartbox"><h3>불량유형별 중량</h3><p>불량이력 발생일 = 기준일 · 누르면 해당 로트를 아래 로트 차트에서 강조</p>{"".join(type_views)}</div>
</div>
<h2>로트별 계획 vs 생산 <span class="fnote" id="lot-count"></span></h2>
<div class="lotchart">
<div class="lotkey"><i></i>생산량<b></b>계획량 · ⚠ 노란 행 = 데이터 확인 필요
<span id="type-note" hidden> · 불량유형 <strong id="type-name"></strong> 로트 강조 중 <button type="button" id="type-clear">해제</button></span></div>
{"".join(lot_html)}
</div>
<h2>관리기준 이탈</h2>{breach_html}
<div style="height:24px"></div>
{anomaly_html}
<footer><ul>
<li>달성률 = 생산량 합 ÷ 계획량 합 (기준일 생산실적 전 행, 이상값 포함 · 생산량 빈칸은 더하지 않음)</li>
<li>합격률 = 합격 건수 ÷ 검사 건수 (검사일 = 기준일, 라인은 로트번호로 생산실적에서 찾음)</li>
<li>불량률 = 불량중량 합 (발생일시 = 기준일) ÷ 생산량 합</li>
<li>모든 수치는 파이썬이 계산했고, 화면의 필터·툴팁은 그 값을 보여 주기만 합니다</li>
<li>원본: {e(F_PROD)}, {e(F_QUAL)}(검사결과), {e(F_DEF)}, {e(F_STD)} · 가상 데이터</li>
<li>생성: python 도구/make_dashboard.py {e(date)}</li>
</ul></footer>
</div>
<div id="tip" role="tooltip" hidden></div>
<script type="application/json" id="lot-counts">{counts_json}</script>
<script type="application/json" id="dashboard-data">{data_json}</script>
<script>{JS}</script>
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
