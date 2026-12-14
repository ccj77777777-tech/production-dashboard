"""대시보드 검산: 원본 엑셀에서 make_dashboard.py 와 별도로 다시 계산해 docs/index.html 수치와 비교한다.

사용법: python 도구/check_dashboard.py 2026-11-24
"""
import json
import re
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"


def rows(fname, sheet=None):
    wb = openpyxl.load_workbook(DATA / fname, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    it = ws.iter_rows(values_only=True)
    head = next(it)
    out = [dict(zip(head, r)) for r in it]
    wb.close()
    return out


def main():
    date = sys.argv[1]
    sys.stdout.reconfigure(encoding="utf-8")
    page = HTML.read_text(encoding="utf-8")
    shown = json.loads(re.search(r'<script type="application/json" id="dashboard-data">(.*?)</script>', page, re.S)
                       .group(1).replace("<\\/", "</"))

    prod = rows("생산실적_2026-11.xlsx")
    qual = rows("품질검사_2026-11.xlsx", "검사결과")
    dfx = rows("불량이력_2026-11.xlsx")
    std = {r["라인"]: r for r in rows("관리기준.xlsx")}
    line_of = {}
    for r in prod:
        line_of.setdefault(r["로트번호"], r["라인"])

    P = [r for r in prod if str(r["일자"])[:10] == date]
    Q = [r for r in qual if str(r["검사일"])[:10] == date]
    D = [r for r in dfx if str(r["발생일시"])[:10] == date]

    def calc(line=None):
        p = [r for r in P if line is None or r["라인"] == line]
        q = [r for r in Q if line is None or line_of.get(r["로트번호"]) == line]
        d = [r for r in D if line is None or r["라인"] == line]
        plan = sum(r["계획량(톤)"] for r in p if isinstance(r["계획량(톤)"], (int, float)))
        out = sum(r["생산량(톤)"] for r in p if isinstance(r["생산량(톤)"], (int, float)))
        npass = sum(1 for r in q if r["판정"] == "합격")
        dw = sum(r["불량중량(톤)"] for r in d)
        return {"계획량": plan, "생산량": out,
                "달성률": out / plan * 100 if plan else None,
                "검사건수": len(q), "합격률": npass / len(q) * 100 if q else None,
                "불량중량": dw, "불량률": dw / out * 100 if out else None,
                "비가동": sum(r["비가동(분)"] for r in p)}

    fails = []

    def cmp(label, mine, theirs):
        ok = (mine is None and theirs is None) or (
            mine is not None and theirs is not None and abs(mine - theirs) < 1e-6 * max(1, abs(mine)))
        print(f"  {'OK ' if ok else 'NG '} {label}: 검산 {mine} / 화면 {theirs}")
        if not ok:
            fails.append(label)

    print("[1] 수치 비교 (검산값 vs HTML 내장값)")
    targets = [("전체", None, shown["전체"])] + [(s["라인"], s["라인"], s) for s in shown["라인별"]]
    for name, line, s in targets:
        c = calc(line)
        for k in c:
            cmp(f"{name} {k}", c[k], s[k])

    print("[2] 화면 글자에 수치가 실제로 찍혔는지")
    t = calc()
    for txt in (f"{t['생산량']:,.2f} 톤", f"{t['달성률']:,.1f}%", f"{t['합격률']:,.1f}%", f"{t['불량률']:,.2f}%"):
        ok = txt in page
        print(f"  {'OK ' if ok else 'NG '} 카드 '{txt}'")
        if not ok:
            fails.append(f"카드 {txt}")

    print("[3] 이상값이 '데이터 확인 필요'에 모두 들어갔는지")
    expect = set()
    from collections import Counter
    cnt = Counter(r["로트번호"] for r in prod)
    for r in P:
        o, pl = r["생산량(톤)"], r["계획량(톤)"]
        if o is None or (isinstance(o, (int, float)) and pl and o / pl > 1.5) or cnt[r["로트번호"]] > 1:
            expect.add(r["로트번호"])
    for r in D:
        if r["로트번호"] not in line_of:
            expect.add(r["로트번호"])
    got = {a["로트"] for a in shown["데이터확인필요"]}
    for lot in sorted(expect):
        ok = lot in got and lot in page
        print(f"  {'OK ' if ok else 'NG '} {lot}")
        if not ok:
            fails.append(f"이상값 {lot}")
    ok = "데이터 확인 필요" in page
    print(f"  {'OK ' if ok else 'NG '} '데이터 확인 필요' 문구 표시")

    print("[4] 관리기준 이탈")
    exp_b = set()
    for ln, sr in std.items():
        c = calc(ln)
        if c["달성률"] is not None and c["달성률"] < sr["목표달성률(%)"]:
            exp_b.add((ln, "달성률"))
        if c["합격률"] is not None and c["합격률"] < sr["목표합격률(%)"]:
            exp_b.add((ln, "합격률"))
        if c["불량률"] is not None and c["불량률"] > sr["불량률관리한계(%)"]:
            exp_b.add((ln, "불량률"))
    for r in P:
        if r["비가동(분)"] >= std[r["라인"]]["비가동사유필수(분)"] and not r["비가동사유"]:
            exp_b.add((r["라인"], "비가동 사유 누락"))
    got_b = {(b["라인"], b["항목"]) for b in shown["관리기준이탈"]}
    ok = exp_b == got_b
    print(f"  {'OK ' if ok else 'NG '} 검산 {sorted(exp_b)} / 화면 {sorted(got_b)}")
    if not ok:
        fails.append("관리기준 이탈")

    print("[5] 로트 차트 — 기준일 생산실적 모든 행이 원본 값 그대로 있는지")
    got_lots = [(l["로트"], l["계획량"], l["생산량"]) for l in shown["로트"]]
    exp_lots = [(r["로트번호"], r["계획량(톤)"], r["생산량(톤)"]) for r in P]
    ok = got_lots == exp_lots
    print(f"  {'OK ' if ok else 'NG '} 로트 행 {len(exp_lots)}개 일치")
    if not ok:
        fails.append("로트 행")
    missing = [l["로트"] for l in shown["로트"] if f'id="lot-{l["행"]}"' not in page]
    print(f"  {'OK ' if not missing else 'NG '} 로트 행 모두 화면에 그려짐 {missing or ''}")
    if missing:
        fails.append(f"로트 행 표시 {missing}")

    print("[6] 불량유형별 합계")
    for key in ["전체"] + list(std):
        exp_t = {}
        for r in D:
            if key == "전체" or r["라인"] == key:
                exp_t[r["불량유형"]] = exp_t.get(r["불량유형"], 0) + r["불량중량(톤)"]
        got_t = {t_["유형"]: t_["중량"] for t_ in shown["불량유형별"].get(key, [])}
        ok = set(exp_t) == set(got_t) and all(abs(exp_t[k] - got_t[k]) < 1e-6 for k in exp_t)
        print(f"  {'OK ' if ok else 'NG '} {key}: 검산 { {k: round(v, 4) for k, v in exp_t.items()} } / 화면 {got_t}")
        if not ok:
            fails.append(f"불량유형 {key}")

    print("[7] 단일 파일·외부 링크 없음")
    ext = re.findall(r'(?:https?:)?//[\w.-]+\.\w+|<link\b|<img\b|@import|src=', page)
    ok = not ext
    print(f"  {'OK ' if ok else 'NG '} 외부 참조 {ext or '없음'}")
    if not ok:
        fails.append("외부 참조")

    print("\n결과:", "모두 통과" if not fails else f"불일치 {len(fails)}건 → {fails}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
