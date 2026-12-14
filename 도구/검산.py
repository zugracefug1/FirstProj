"""검산: index.html (저장소 루트) 의 수치를 make_dashboard.py 와 독립적으로 다시 계산해 비교한다.

사용법:  python 도구/make_dashboard.py 2026-11-24 && python 도구/검산.py 2026-11-24

- make_dashboard.py 를 import 하지 않고, pandas 대신 openpyxl + 순수 파이썬으로 계산한다.
- 데이터/ 는 읽기만 한다.
- 하나라도 다르면 종료 코드 1.
"""
import html as H
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "index.html"


def rows(fname, sheet=None):
    wb = load_workbook(DATA / fname, read_only=True, data_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    it = ws.iter_rows(values_only=True)
    head = next(it)
    out = [dict(zip(head, r)) for r in it if any(v is not None for v in r)]
    wb.close()
    return out


def num(v):
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return None
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def p1(v): return "-" if v is None else f"{v:,.1f}%"
def p2(v): return "-" if v is None else f"{v:,.2f}%"


# ---------------------------------------------------------------- 기대값 계산
def expected(D):
    prod = rows("생산실적_2026-11.xlsx")
    qual = rows("품질검사_2026-11.xlsx", "검사결과")
    spec = {r["강종"]: r for r in rows("품질검사_2026-11.xlsx", "강종별규격")}
    defect = rows("불량이력_2026-11.xlsx")
    std = {r["라인"]: r for r in rows("관리기준.xlsx")}

    lot_cnt = Counter(r["로트번호"] for r in prod)
    day = [r for r in prod if str(r["일자"])[:10] == D]

    used, n_excl = [], 0
    excl_lots = set()
    for r in day:
        plan, made = num(r["계획량(톤)"]), num(r["생산량(톤)"])
        bad = (made is None or plan is None or plan <= 0
               or made / plan * 100 > 150 or lot_cnt[r["로트번호"]] > 1)
        if bad:
            n_excl += 1
            excl_lots.add(r["로트번호"])
        else:
            used.append(r)

    q_by = defaultdict(list)
    for q in qual:
        q_by[q["로트번호"]].append(q)
    d_by = defaultdict(float)
    for d in defect:
        d_by[d["로트번호"]] += num(d["불량중량(톤)"]) or 0.0

    def calc(rs):
        plan = sum(num(r["계획량(톤)"]) for r in rs)
        made = sum(num(r["생산량(톤)"]) for r in rs)
        insp = [q for r in rs for q in q_by[r["로트번호"]]]
        ok = sum(1 for q in insp if q["판정"] == "합격")
        bad = sum(d_by[r["로트번호"]] for r in rs)
        return {
            "로트": len(rs), "계획": plan, "생산": made,
            "달성률": made / plan * 100 if plan else None,
            "검사": len(insp), "합격": ok,
            "합격률": ok / len(insp) * 100 if insp else None,
            "불량": bad, "불량률": bad / made * 100 if made else None,
            "비가동": int(sum(num(r["비가동(분)"]) or 0 for r in rs)),
        }

    lines = sorted({r["라인"] for r in day})
    per = {ln: calc([r for r in used if r["라인"] == ln]) for ln in lines}
    excl_line = Counter(r["라인"] for r in day if r["로트번호"] in excl_lots)
    for ln in lines:
        per[ln]["제외"] = excl_line[ln]
    tot = calc(used)

    # 관리기준 이탈 (대상, 항목)
    breach = []
    for ln in lines:
        s, k = per[ln], std[ln]
        if s["달성률"] is not None and s["달성률"] < k["목표달성률(%)"]:
            breach.append((ln, "달성률 미달"))
        if s["합격률"] is not None and s["합격률"] < k["목표합격률(%)"]:
            breach.append((ln, "합격률 미달"))
        if s["불량률"] is not None and s["불량률"] > k["불량률관리한계(%)"]:
            breach.append((ln, "불량률 초과"))
    for r in used:
        need = std[r["라인"]]["비가동사유필수(분)"]
        reason = r["비가동사유"]
        if (num(r["비가동(분)"]) or 0) >= need and (reason is None or str(reason).strip() == ""):
            breach.append((f"{r['라인']} {r['로트번호']}", "비가동 사유 누락"))

    # 데이터 확인 필요 (로트, 구분) — 한 행이 여러 규칙에 걸리면 각각 1줄
    issues = []
    for r in day:
        plan, made = num(r["계획량(톤)"]), num(r["생산량(톤)"])
        if made is None:
            issues.append((r["로트번호"], "생산량 빈칸"))
        if plan is None or plan <= 0:
            issues.append((r["로트번호"], "계획량 이상"))
        elif made is not None and made / plan * 100 > 150:
            issues.append((r["로트번호"], "달성률 150% 초과"))
        if lot_cnt[r["로트번호"]] > 1:
            issues.append((r["로트번호"], "로트 중복"))
    day_lots = {r["로트번호"] for r in day}
    for lot in sorted(day_lots):
        if len(q_by[lot]) > 1:
            issues.append((lot, "검사 기록 중복"))
    for r in used:
        if not q_by[r["로트번호"]]:
            issues.append((r["로트번호"], "검사 기록 없음"))
    for lot in day_lots:
        for q in q_by[lot]:
            s = spec.get(q["강종"])
            if not s:
                continue
            dev = num(q["실측두께(mm)"]) - num(q["목표두께(mm)"])
            t_ok = abs(round(dev, 6)) <= s["두께공차(±mm)"]
            st = num(q["인장강도(MPa)"])
            s_ok = s["인장강도_하한(MPa)"] <= st <= s["인장강도_상한(MPa)"]
            if ("합격" if t_ok and s_ok else "불합격") != q["판정"]:
                issues.append((lot, "판정·규격 불일치"))
    all_lots = set(lot_cnt)
    for d in defect:
        if str(d["발생일시"])[:10] == D and d["로트번호"] not in all_lots:
            issues.append((d["로트번호"], "불량 로트 없음"))

    return {"day_rows": len(day), "n_excl": n_excl, "tot": tot, "per": per,
            "breach": breach, "issues": issues}


# ---------------------------------------------------------------- HTML 읽기
def text(s):
    return H.unescape(re.sub(r"<[^>]+>", "", s)).replace("⚠", "").strip()


def section(doc, title_prefix):
    m = re.search(rf"<h2>{re.escape(title_prefix)}.*?</h2>(.*?)(?=<h2>|<footer>)", doc, re.S)
    return m.group(1) if m else ""


def table_rows(chunk):
    out = []
    for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", chunk, re.S):
        cells = [text(c) for c in re.findall(r"<t[hd][^>]*>(.*?)</t[hd]>", tr, re.S)]
        out.append(cells)
    return out


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    if len(sys.argv) != 2:
        sys.exit("사용법: python 도구/검산.py YYYY-MM-DD")
    D = sys.argv[1]
    doc = HTML.read_text(encoding="utf-8")
    e = expected(D)
    t = e["tot"]
    fails, n = [], 0

    def check(name, got, want):
        nonlocal n
        n += 1
        if got != want:
            fails.append(f"{name}: HTML='{got}' 기대='{want}'")

    # 1) 카드
    cards = dict((text(k), text(v)) for k, v in re.findall(
        r'<div class="k">(.*?)</div><div class="v">(.*?)</div>', doc, re.S))
    check("카드 기준일", cards.get("기준일"), D)
    check("카드 생산량", cards.get("전체 생산량"), f"{t['생산']:,.2f}톤")
    check("카드 달성률", cards.get("달성률"), p1(t["달성률"]))
    check("카드 합격률", cards.get("합격률"), p1(t["합격률"]))
    check("카드 불량률", cards.get("불량률"), p2(t["불량률"]))

    # 2) 라인별 표
    trs = table_rows(section(doc, "라인별 현황"))[1:]
    got = {r[0]: r for r in trs}
    for ln, s in list(e["per"].items()) + [("전체", dict(t, 제외=e["n_excl"]))]:
        want = [ln, str(s["로트"]), str(s["제외"]), f"{s['계획']:,.2f}", f"{s['생산']:,.2f}",
                p1(s["달성률"]), str(s["검사"]), p1(s["합격률"]), f"{s['불량']:,.2f}",
                p2(s["불량률"]), f"{s['비가동']:,}"]
        check(f"표 {ln}", got.get(ln), want)
    check("표 행 수", len(trs), len(e["per"]) + 1)

    # 3) 그래프 라벨 (막대 값)
    svgs = re.findall(r"<svg.*?</svg>", doc, re.S)
    check("그래프 수", len(svgs), 2)
    if len(svgs) == 2:
        for svg, key, f in [(svgs[0], "달성률", p1), (svgs[1], "불량률", p2)]:
            labels = [text(x) for x in re.findall(r'font-weight="600"[^>]*>(.*?)</text>', svg)]
            want = [f(s[key]) for s in e["per"].values() if s[key] is not None]
            check(f"그래프 {key} 값", labels, want)

    # 4) 관리기준 이탈
    m = re.search(r"<h2>관리기준 이탈 \((\d+)건\)</h2>", doc)
    check("이탈 건수", int(m.group(1)) if m else None, len(e["breach"]))
    brs = table_rows(section(doc, "관리기준 이탈"))[1:]
    check("이탈 목록", sorted((r[0], r[1]) for r in brs), sorted(e["breach"]))

    # 5) 데이터 확인 필요
    m = re.search(r"<h2>데이터 확인 필요 \((\d+)건\)</h2>", doc)
    check("확인 필요 건수", int(m.group(1)) if m else None, len(e["issues"]))
    iss = table_rows(section(doc, "데이터 확인 필요"))[1:]
    check("확인 필요 목록", sorted((r[1], r[0]) for r in iss), sorted(e["issues"]))
    check("제외 행 수 안내", f"생산실적 {e['n_excl']}행은" in doc or e["n_excl"] == 0, True)

    # 6) 단일 파일 · 외부 참조 없음
    # 인라인 <script> 는 허용(그래프 툴팁), 외부 파일을 부르는 것은 모두 금지
    ext = re.findall(r"https?://|<script[^>]*\bsrc\s*=|<link|<img|<iframe|@import|url\(|\bfetch\(|XMLHttpRequest|\bimport\(", doc, re.I)
    check("외부 참조", ext, [])

    print(f"[검산 {D}] {n}개 항목 중 {n - len(fails)}개 일치")
    for f in fails:
        print("  ✗", f)
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
