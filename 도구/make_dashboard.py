"""생산·품질 하루 현황 대시보드 생성기.

사용법:  python 도구/make_dashboard.py 2026-11-24   → index.html (저장소 루트)

데이터/ 는 읽기만 한다. 지표 정의와 이상값 규칙은 prd.md 5·6장을 따른다.
"""
import argparse
import sys
from datetime import date
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
OUT = ROOT / "index.html"  # GitHub Pages: main 브랜치 / (루트)

F_PROD = DATA / "생산실적_2026-11.xlsx"
F_QUAL = DATA / "품질검사_2026-11.xlsx"
F_DEFECT = DATA / "불량이력_2026-11.xlsx"
F_STD = DATA / "관리기준.xlsx"

MAX_ACHIEVE = 150.0  # 달성률이 이 값을 넘으면 '데이터 확인 필요'


# ---------------------------------------------------------------- 읽기
def load():
    prod = pd.read_excel(F_PROD)
    qual = pd.read_excel(F_QUAL, sheet_name="검사결과")
    spec = pd.read_excel(F_QUAL, sheet_name="강종별규격")
    defect = pd.read_excel(F_DEFECT)
    std = pd.read_excel(F_STD)

    # 날짜 열은 문자열로 저장되어 있다 → 앞 10글자(YYYY-MM-DD)로 비교
    prod["_일"] = prod["일자"].astype(str).str[:10]
    qual["_일"] = qual["검사일"].astype(str).str[:10]
    defect["_일"] = defect["발생일시"].astype(str).str[:10]
    for c in ["계획량(톤)", "생산량(톤)", "비가동(분)"]:
        prod[c] = pd.to_numeric(prod[c], errors="coerce")
    defect["불량중량(톤)"] = pd.to_numeric(defect["불량중량(톤)"], errors="coerce")
    return prod, qual, spec, defect, std


# ---------------------------------------------------------------- 이상값
def find_issues(day, prod, qual, spec, defect, D):
    """반환: (제외할 생산 행 index 집합, 확인 필요 목록[dict])"""
    issues, excluded = [], set()

    def add(kind, row, detail, exclude):
        issues.append({
            "구분": kind,
            "로트번호": row.get("로트번호", ""),
            "라인": row.get("라인", ""),
            "내용": detail,
            "합계": exclude if isinstance(exclude, str) else ("제외" if exclude else "포함"),
        })

    dup_lots = set(prod.loc[prod["로트번호"].duplicated(keep=False), "로트번호"])
    for i, r in day.iterrows():
        plan, made = r["계획량(톤)"], r["생산량(톤)"]
        if pd.isna(made):
            add("생산량 빈칸", r, f"계획 {plan}톤 / 생산량 빈칸", True); excluded.add(i)
        if pd.isna(plan) or plan <= 0:
            add("계획량 이상", r, f"계획량 {plan}", True); excluded.add(i)
        elif pd.notna(made) and made / plan * 100 > MAX_ACHIEVE:
            add("달성률 150% 초과", r,
                f"계획 {plan}톤 / 생산 {made}톤 (달성률 {made / plan * 100:,.1f}%)", True)
            excluded.add(i)
        if r["로트번호"] in dup_lots:
            n = int((prod["로트번호"] == r["로트번호"]).sum())
            add("로트 중복", r, f"생산실적에 같은 로트번호 {n}행 (엑셀 {i + 2}행)", True)
            excluded.add(i)

    # --- 표시만 (합계 포함)
    lots = set(day["로트번호"])
    line_of = dict(zip(day["로트번호"], day["라인"]))
    q = qual[qual["로트번호"].isin(lots)]
    for lot in sorted(set(q.loc[q["로트번호"].duplicated(), "로트번호"])):
        add("검사 기록 중복", {"로트번호": lot, "라인": line_of[lot]},
            "품질검사에 같은 로트 여러 행", False)
    for i, r in day.drop(index=list(excluded)).iterrows():
        if r["로트번호"] not in set(qual["로트번호"]):
            add("검사 기록 없음", r, "품질검사 검사결과 시트에 이 로트가 없음", False)

    m = q.merge(spec, on="강종", how="left")
    for _, r in m.iterrows():
        if pd.isna(r["두께공차(±mm)"]):
            continue
        dev = r["실측두께(mm)"] - r["목표두께(mm)"]
        t_ok = abs(round(dev, 6)) <= r["두께공차(±mm)"]
        s_ok = r["인장강도_하한(MPa)"] <= r["인장강도(MPa)"] <= r["인장강도_상한(MPa)"]
        spec_pass = "합격" if (t_ok and s_ok) else "불합격"
        if spec_pass != r["판정"]:
            why = []
            if not t_ok:
                why.append(f"두께 편차 {dev:+.3f}mm (공차 ±{r['두께공차(±mm)']})")
            if not s_ok:
                why.append(f"인장강도 {r['인장강도(MPa)']} (규격 {r['인장강도_하한(MPa)']}~{r['인장강도_상한(MPa)']})")
            if not why:
                why.append("규격 안인데")
            add("판정·규격 불일치", {"로트번호": r["로트번호"], "라인": line_of[r["로트번호"]]},
                f"{', '.join(why)} → 판정 '{r['판정']}'", False)

    orphan = defect[(defect["_일"] == D) & ~defect["로트번호"].isin(set(prod["로트번호"]))]
    for _, r in orphan.iterrows():
        add("불량 로트 없음", r,
            f"{r['발생일시']} {r['불량유형']} {r['불량중량(톤)']}톤 — 생산실적에 없는 로트",
            "미반영(연결 로트 없음)")
    return excluded, issues


# ---------------------------------------------------------------- 집계
def pct(a, b):
    return a / b * 100 if b else None


def summarize(g, qual, defect):
    lots = set(g["로트번호"])
    q = qual[qual["로트번호"].isin(lots)]
    plan, made = g["계획량(톤)"].sum(), g["생산량(톤)"].sum()
    bad = defect.loc[defect["로트번호"].isin(lots), "불량중량(톤)"].sum()
    n_pass = int((q["판정"] == "합격").sum())
    return {
        "로트수": len(g),
        "계획량": plan,
        "생산량": made,
        "달성률": pct(made, plan),
        "검사수": len(q),
        "합격수": n_pass,
        "합격률": pct(n_pass, len(q)),
        "불량중량": bad,
        "불량률": pct(bad, made),
        "비가동": int(g["비가동(분)"].sum()),
    }


def aggregate(D):
    prod, qual, spec, defect, std = load()
    day = prod[prod["_일"] == D]
    if day.empty:
        days = sorted(prod["_일"].unique())
        sys.exit(f"[오류] 생산실적에 {D} 데이터가 없습니다. 가능한 날짜: {days[0]} ~ {days[-1]}")

    excluded, issues = find_issues(day, prod, qual, spec, defect, D)
    used = day.drop(index=list(excluded))
    n_excl_rows = len(excluded)

    total = summarize(used, qual, defect)
    lines = {}
    for line in sorted(day["라인"].unique()):
        lines[line] = summarize(used[used["라인"] == line], qual, defect)
        lines[line]["제외행"] = sum(1 for i in excluded if day.at[i, "라인"] == line)

    # 관리기준 이탈
    std_by = std.set_index("라인")
    breaches = []
    for line, s in lines.items():
        if line not in std_by.index:
            breaches.append({"대상": line, "항목": "관리기준 없음", "값": "-", "기준": "-"})
            continue
        k = std_by.loc[line]
        if s["달성률"] is not None and s["달성률"] < k["목표달성률(%)"]:
            breaches.append({"대상": line, "항목": "달성률 미달",
                             "값": f"{s['달성률']:.1f}%", "기준": f"{k['목표달성률(%)']}% 이상"})
        if s["합격률"] is not None and s["합격률"] < k["목표합격률(%)"]:
            breaches.append({"대상": line, "항목": "합격률 미달",
                             "값": f"{s['합격률']:.1f}%", "기준": f"{k['목표합격률(%)']}% 이상"})
        if s["불량률"] is not None and s["불량률"] > k["불량률관리한계(%)"]:
            breaches.append({"대상": line, "항목": "불량률 초과",
                             "값": f"{s['불량률']:.2f}%", "기준": f"{k['불량률관리한계(%)']}% 이하"})
    for _, r in used.iterrows():
        need = std_by.loc[r["라인"], "비가동사유필수(분)"] if r["라인"] in std_by.index else None
        reason = r["비가동사유"]
        if need is not None and r["비가동(분)"] >= need and (pd.isna(reason) or str(reason).strip() == ""):
            breaches.append({"대상": f"{r['라인']} {r['로트번호']}", "항목": "비가동 사유 누락",
                             "값": f"{int(r['비가동(분)'])}분, 사유 빈칸", "기준": f"{need}분 이상이면 사유 필수"})

    return {
        "기준일": D,
        "전체": total,
        "라인": lines,
        "이탈": breaches,
        "확인필요": issues,
        "제외행수": n_excl_rows,
        "전체행수": len(day),
        "원본행": day,
        "관리기준": std,
    }


# ---------------------------------------------------------------- 출력
def fmt(v, nd=1, unit=""):
    return "-" if v is None else f"{v:,.{nd}f}{unit}"


def print_summary(r):
    t = r["전체"]
    print(f"\n■ 기준일 {r['기준일']}  (생산실적 {r['전체행수']}행 중 확인 필요 {r['제외행수']}행 제외)")
    print(f"  생산량 {fmt(t['생산량'], 2, '톤')} / 계획 {fmt(t['계획량'], 2, '톤')}"
          f" | 달성률 {fmt(t['달성률'], 1, '%')}"
          f" | 합격률 {fmt(t['합격률'], 1, '%')} ({t['합격수']}/{t['검사수']})"
          f" | 불량률 {fmt(t['불량률'], 2, '%')} ({fmt(t['불량중량'], 2, '톤')})")
    print("\n■ 라인별")
    print(f"  {'라인':<7}{'로트':>4}{'제외':>4}{'계획량':>9}{'생산량':>9}{'달성률':>8}"
          f"{'검사':>5}{'합격률':>8}{'불량톤':>7}{'불량률':>7}{'비가동':>6}")
    for line, s in r["라인"].items():
        print(f"  {line:<7}{s['로트수']:>5}{s['제외행']:>5}{s['계획량']:>10.2f}{s['생산량']:>10.2f}"
              f"{fmt(s['달성률'], 1, '%'):>9}{s['검사수']:>5}{fmt(s['합격률'], 1, '%'):>9}"
              f"{s['불량중량']:>8.2f}{fmt(s['불량률'], 2, '%'):>8}{s['비가동']:>7}")
    print("\n■ 관리기준 이탈")
    if not r["이탈"]:
        print("  - 없음")
    for b in r["이탈"]:
        print(f"  - {b['대상']} | {b['항목']} | {b['값']} | 기준 {b['기준']}")
    print("\n■ 데이터 확인 필요")
    if not r["확인필요"]:
        print("  - 없음")
    for i in r["확인필요"]:
        print(f"  - [{i['구분']}] {i['로트번호']} {i['라인']} | {i['내용']} | 합계 {i['합계']}")


# ---------------------------------------------------------------- HTML
CSS = """
:root{color-scheme:light;--page:#f9f9f9;--surface:#fff;--ink:#191919;--ink2:#666;
--grid:#e7e7e7;--axis:#c2c2c2;--series:#257de0;--crit:#dc3c3d;--crit-bg:#fdecec;
--warn:#fbb315;--warn-bg:#fff6e0;--warn-ink:#7a5200;--good:#006c10;--ring:rgba(11,11,11,.10)}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--page:#0b0b0b;--surface:#191919;
--ink:#efefef;--ink2:#9c9c9c;--grid:#303030;--axis:#474747;--series:#338ced;--crit:#eb6263;
--crit-bg:#3a1c1c;--warn:#fbb315;--warn-bg:#3a2e10;--warn-ink:#fbd06a;--good:#53c556;
--ring:rgba(255,255,255,.10)}}
*{box-sizing:border-box}
body{margin:0;background:var(--page);color:var(--ink);
font-family:system-ui,-apple-system,"Segoe UI","Malgun Gothic",sans-serif;line-height:1.5}
main{max-width:1100px;margin:0 auto;padding:24px 16px 48px}
h1{font-size:22px;margin:0 0 4px}h2{font-size:17px;margin:32px 0 10px}
.sub{color:var(--ink2);font-size:14px;margin:0}
.panel{background:var(--surface);border:1px solid var(--ring);border-radius:10px;padding:16px}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px;margin-top:20px}
.card .k{color:var(--ink2);font-size:13px}.card .v{font-size:28px;font-weight:700;margin:2px 0}
.card .d{color:var(--ink2);font-size:12px}
.notice{margin-top:12px;padding:10px 14px;border-radius:8px;background:var(--warn-bg);
color:var(--warn-ink);border-left:4px solid var(--warn);font-weight:600;font-size:14px}
table{width:100%;border-collapse:collapse;font-size:14px;font-variant-numeric:tabular-nums}
th,td{padding:8px 10px;border-bottom:1px solid var(--grid);text-align:left;vertical-align:top;white-space:nowrap}
td.wrap{white-space:normal;min-width:240px}
th{color:var(--ink2);font-weight:600;font-size:13px}
td.n,th.n{text-align:right}
.scroll{overflow-x:auto}
.charts{display:grid;grid-template-columns:repeat(auto-fit,minmax(320px,1fr));gap:12px}
.charts h3{font-size:15px;margin:0 0 4px}.charts .sub{font-size:12px;margin-bottom:6px}
svg text{font-family:inherit}
.bad{color:var(--crit);font-weight:700}
tr.check td{background:var(--warn-bg)}
.tag{display:inline-block;padding:1px 8px;border-radius:999px;font-size:12px;font-weight:700;white-space:nowrap}
.tag.ex{background:var(--crit);color:#fff}.tag.in{background:var(--warn);color:#0b0b0b}
.tag.na{border:1px solid var(--ink2);color:var(--ink2)}
.none{color:var(--ink2)}
footer{margin-top:32px;color:var(--ink2);font-size:12px}
/* 그래프 인터랙션: 마우스·키보드로 막대를 고르면 강조 + 카드형 툴팁 */
.bar{cursor:pointer;outline:none}
.bar .hit{fill-opacity:0;transition:fill-opacity .12s}
.bar .mkg{transition:opacity .12s}
svg.has-hi .bar:not(.hi) .mkg{opacity:.35}
.bar.hi .hit{fill:var(--grid);fill-opacity:.55}
.bar:focus-visible .hit{fill:var(--grid);fill-opacity:.55;stroke:var(--series);stroke-width:2}
#tip{position:fixed;z-index:10;display:none;pointer-events:none;max-width:280px;padding:10px 12px;
background:var(--surface);color:var(--ink);border:1px solid var(--ring);border-radius:8px;
box-shadow:0 4px 16px rgba(0,0,0,.18);font-size:12px;line-height:1.45}
#tip .t-k{color:var(--ink2)}
#tip .t-v{font-size:20px;font-weight:700;font-variant-numeric:tabular-nums;margin:1px 0 2px}
#tip .t-s{font-weight:600;margin-bottom:4px}#tip .t-s.bad{color:var(--crit)}
#tip .t-d{color:var(--ink2);font-variant-numeric:tabular-nums}
@media (prefers-reduced-motion:reduce){.bar .hit,.bar .mkg{transition:none}}
"""

# 인라인 스크립트: 외부 파일 없음. 값은 모두 data-* 속성(파이썬 계산값)에서 읽고 textContent 로만 넣는다.
JS = r"""
(function () {
  var tip = document.getElementById('tip');
  var bars = Array.prototype.slice.call(document.querySelectorAll('svg .bar'));
  if (!tip || !bars.length) return;
  // JS 가 켜져 있으면 브라우저 기본 툴팁(<title>)은 지우고 카드형 툴팁을 쓴다
  bars.forEach(function (g) { var t = g.querySelector('title'); if (t) t.remove(); });

  function el(cls, text) { var d = document.createElement('div'); d.className = cls; d.textContent = text; return d; }
  function clear() {
    document.querySelectorAll('.bar.hi').forEach(function (g) { g.classList.remove('hi'); });
    document.querySelectorAll('svg.has-hi').forEach(function (s) { s.classList.remove('has-hi'); });
  }
  function place(x, y) {
    var r = tip.getBoundingClientRect(), l = x + 14, t = y + 14;
    if (l + r.width > window.innerWidth - 8) l = x - r.width - 14;
    if (t + r.height > window.innerHeight - 8) t = y - r.height - 14;
    tip.style.left = Math.max(8, l) + 'px';
    tip.style.top = Math.max(8, t) + 'px';
  }
  function show(g, x, y) {
    var d = g.dataset;
    tip.replaceChildren(
      el('t-k', d.chart + ' · ' + d.name),
      el('t-v', d.value),
      el('t-s' + (g.classList.contains('bad') ? ' bad' : ''), d.state + ' · 기준 ' + d.limit + ' · 차이 ' + d.diff)
    );
    if (d.extra) d.extra.split('|').forEach(function (s) { tip.appendChild(el('t-d', s)); });
    tip.style.display = 'block';
    place(x, y);
    clear();
    g.classList.add('hi');
    g.ownerSVGElement.classList.add('has-hi');
  }
  function hide() { tip.style.display = 'none'; clear(); }
  function anchor(g) { var r = g.querySelector('.mk').getBoundingClientRect(); return [r.right, r.top]; }

  bars.forEach(function (g) {
    g.addEventListener('pointerenter', function (e) { show(g, e.clientX, e.clientY); });
    g.addEventListener('pointermove', function (e) { place(e.clientX, e.clientY); });
    g.addEventListener('pointerleave', function (e) { if (e.pointerType === 'mouse') hide(); });
    g.addEventListener('focus', function () { var a = anchor(g); show(g, a[0], a[1]); });
    g.addEventListener('blur', hide);
    g.addEventListener('keydown', function (e) { if (e.key === 'Escape') { hide(); g.blur(); } });
  });
  // 터치: 막대 밖을 누르면 닫힘. 스크롤하면 닫힘
  document.addEventListener('pointerdown', function (e) { if (!e.target.closest || !e.target.closest('.bar')) hide(); });
  window.addEventListener('scroll', hide, { passive: true });
})();
"""


def esc(v):
    import html
    return html.escape("" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v))


def bar_chart(title, sub, rows, limit, limit_label, is_bad, nd, unit, details=None, bad_word="이탈"):
    """가로 막대 그래프 (인라인 SVG). rows=[(라인, 값 또는 None)]. 축은 0부터.

    details={라인: [툴팁 보조 줄, ...]} — 툴팁 숫자는 모두 여기(파이썬)에서 만든다. JS 는 보여 주기만 한다.
    """
    details = details or {}
    W, top, rowh, left, right = 480, 26, 44, 78, 120
    H = top + rowh * len(rows) + 26
    vals = [v for _, v in rows if v is not None]
    vmax = max(vals + [limit]) * 1.15 or 1
    x = lambda v: left + (W - left - right) * v / vmax
    o = [f'<svg viewBox="0 0 {W} {H}" width="100%" role="img" aria-label="{esc(title)}">']
    # 눈금
    step = 1
    for s in [0.5, 1, 2, 5, 10, 20, 25, 50, 100, 200]:
        if vmax / s <= 6:
            step = s
            break
    t = 0.0
    while t <= vmax:
        o.append(f'<line x1="{x(t):.1f}" y1="{top - 6}" x2="{x(t):.1f}" y2="{H - 22}" stroke="var(--grid)" stroke-width="1"/>')
        o.append(f'<text x="{x(t):.1f}" y="{H - 6}" font-size="11" fill="var(--ink2)" text-anchor="middle">{t:g}{unit}</text>')
        t += step
    o.append(f'<line x1="{left}" y1="{top - 6}" x2="{left}" y2="{H - 22}" stroke="var(--axis)" stroke-width="1"/>')
    for i, (name, v) in enumerate(rows):
        y = top + i * rowh
        cy = y + rowh / 2 - 4
        name_label = (f'<text x="{left - 10}" y="{cy + 4:.1f}" font-size="13" fill="var(--ink)" '
                      f'text-anchor="end" pointer-events="none">{esc(name)}</text>')
        if v is None:
            o.append(name_label)
            o.append(f'<text x="{left + 8}" y="{cy + 4:.1f}" font-size="12" fill="var(--ink2)">집계 대상 없음</text>')
            continue
        bad = is_bad(v)
        w = max(x(v) - left, 0)
        r = min(4, w / 2)
        bh = 18
        diff = v - limit
        state = f"⚠ {bad_word}" if bad else "기준 충족"
        tip = f"{name} {v:.{nd}f}{unit} (기준 {limit_label}, 차이 {diff:+.{nd}f}%p, {state})"
        extra = "|".join(details.get(name, []))
        # 한 막대 = 한 그룹. 그룹 전체(행 높이 투명 사각형 포함)가 마우스·키보드 대상
        # <title> 은 JS 가 꺼져 있을 때의 기본 툴팁 (JS 가 켜지면 지우고 카드형 툴팁으로 바꿈)
        o.append(f'<g class="bar{' bad' if bad else ''}" tabindex="0" role="img" aria-label="{esc(tip)}" '
                 f'data-name="{esc(name)}" data-chart="{esc(title)}" data-value="{v:.{nd}f}{unit}" '
                 f'data-limit="{esc(limit_label)}" data-diff="{diff:+.{nd}f}%p" data-state="{esc(state)}" '
                 f'data-extra="{esc(extra)}"><title>{esc(tip)}</title>'
                 f'<rect class="hit" x="0" y="{y:.1f}" width="{W}" height="{rowh}" fill="transparent"/>'
                 f'<g class="mkg"><rect class="mk" x="{left}" y="{cy - bh / 2:.1f}" width="{max(w - r, 0):.1f}" height="{bh}" fill="var(--series)"/>'
                 f'<rect class="mk" x="{left + max(w - 2 * r, 0):.1f}" y="{cy - bh / 2:.1f}" width="{min(2 * r, w):.1f}" height="{bh}" rx="{r:.1f}" fill="var(--series)"/></g></g>')
        o.append(name_label)  # 강조 배경 위에 오도록 막대 그룹 뒤에 그림
        # 값 라벨은 기준선과 겹치지 않도록 오른쪽 고정 열에 둔다
        lab = f"{v:.{nd}f}{unit}"
        lx = W - right + 14
        o.append(f'<text x="{lx}" y="{cy + 4:.1f}" font-size="13" font-weight="600" fill="var(--ink)" pointer-events="none">{lab}</text>')
        if bad:
            o.append(f'<text x="{lx + 50}" y="{cy + 4:.1f}" font-size="12" font-weight="700" fill="var(--crit)" pointer-events="none">⚠ 이탈</text>')
    # 기준선
    o.append(f'<line x1="{x(limit):.1f}" y1="{top - 10}" x2="{x(limit):.1f}" y2="{H - 22}" stroke="var(--crit)" stroke-width="2" stroke-dasharray="5 4"/>')
    o.append(f'<text x="{x(limit):.1f}" y="{top - 13}" font-size="11" fill="var(--ink2)" text-anchor="middle">기준 {esc(limit_label)}</text>')
    o.append("</svg>")
    return (f'<div class="panel"><h3>{esc(title)}</h3><p class="sub">{esc(sub)}</p>'
            + "".join(o) + "</div>")


def render_html(r, std):
    D, t = r["기준일"], r["전체"]
    std_by = std.set_index("라인")
    lines = r["라인"]
    excl = r["제외행수"]

    def card(k, v, d):
        return f'<div class="panel card"><div class="k">{esc(k)}</div><div class="v">{esc(v)}</div><div class="d">{esc(d)}</div></div>'

    cards = "".join([
        card("기준일", D, f"생산실적 {r['전체행수']}행"),
        card("전체 생산량", fmt(t["생산량"], 2, "톤"), f"계획 {fmt(t['계획량'], 2, '톤')}"),
        card("달성률", fmt(t["달성률"], 1, "%"), "생산량 ÷ 계획량"),
        card("합격률", fmt(t["합격률"], 1, "%"), f"합격 {t['합격수']} / 검사 {t['검사수']}로트"),
        card("불량률", fmt(t["불량률"], 2, "%"), f"불량 {fmt(t['불량중량'], 2, '톤')} ÷ 생산량"),
    ])
    notice = ""
    if r["확인필요"]:
        notice = (f'<div class="notice">⚠ 데이터 확인 필요 {len(r["확인필요"])}건 — '
                  f'그중 생산실적 {excl}행은 카드·표·그래프 합계에서 제외했습니다. 원래 값은 아래 목록에 그대로 있습니다.</div>')

    # 라인별 표
    head = ("<tr><th>라인</th><th class='n'>집계 로트</th><th class='n'>제외 행</th><th class='n'>계획량(톤)</th>"
            "<th class='n'>생산량(톤)</th><th class='n'>달성률</th><th class='n'>검사 로트</th><th class='n'>합격률</th>"
            "<th class='n'>불량중량(톤)</th><th class='n'>불량률</th><th class='n'>비가동(분)</th></tr>")
    body = []
    for line, s in lines.items():
        k = std_by.loc[line] if line in std_by.index else None

        def mark(val, bad, nd):
            txt = fmt(val, nd, "%")
            return f'<span class="bad">⚠ {txt}</span>' if (val is not None and k is not None and bad) else txt
        a = mark(s["달성률"], k is not None and s["달성률"] is not None and s["달성률"] < k["목표달성률(%)"], 1)
        p = mark(s["합격률"], k is not None and s["합격률"] is not None and s["합격률"] < k["목표합격률(%)"], 1)
        d = mark(s["불량률"], k is not None and s["불량률"] is not None and s["불량률"] > k["불량률관리한계(%)"], 2)
        ex = f'<span class="tag ex">{s["제외행"]}</span>' if s["제외행"] else "0"
        body.append(f"<tr><td>{esc(line)}</td><td class='n'>{s['로트수']}</td><td class='n'>{ex}</td>"
                    f"<td class='n'>{s['계획량']:,.2f}</td><td class='n'>{s['생산량']:,.2f}</td><td class='n'>{a}</td>"
                    f"<td class='n'>{s['검사수']}</td><td class='n'>{p}</td><td class='n'>{s['불량중량']:,.2f}</td>"
                    f"<td class='n'>{d}</td><td class='n'>{s['비가동']:,}</td></tr>")
    body.append(f"<tr><th>전체</th><th class='n'>{t['로트수']}</th><th class='n'>{excl}</th>"
                f"<th class='n'>{t['계획량']:,.2f}</th><th class='n'>{t['생산량']:,.2f}</th><th class='n'>{fmt(t['달성률'], 1, '%')}</th>"
                f"<th class='n'>{t['검사수']}</th><th class='n'>{fmt(t['합격률'], 1, '%')}</th><th class='n'>{t['불량중량']:,.2f}</th>"
                f"<th class='n'>{fmt(t['불량률'], 2, '%')}</th><th class='n'>{t['비가동']:,}</th></tr>")
    line_table = f'<div class="panel scroll"><table>{head}{"".join(body)}</table></div>'

    # 그래프 (관리기준은 라인마다 같을 때만 기준선 하나로 그림)
    def one(col):
        vals = set(std[col])
        return vals.pop() if len(vals) == 1 else None
    tgt, lim = one("목표달성률(%)"), one("불량률관리한계(%)")
    charts = []
    if tgt is not None:
        det = {n: [f"생산 {s['생산량']:,.2f}톤 / 계획 {s['계획량']:,.2f}톤",
                   f"집계 로트 {s['로트수']}개" + (f" (확인 필요 {s['제외행']}행 제외)" if s["제외행"] else "")]
               for n, s in lines.items()}
        charts.append(bar_chart("라인별 달성률", "생산량 ÷ 계획량, 점선 = 목표달성률",
                                [(n, s["달성률"]) for n, s in lines.items()], tgt, f"{tgt}%",
                                lambda v: v < tgt, 1, "%", det, "미달"))
    if lim is not None:
        det2 = {n: [f"불량 {s['불량중량']:,.2f}톤 / 생산 {s['생산량']:,.2f}톤",
                    f"검사 {s['검사수']}로트 중 합격 {s['합격수']}"]
                for n, s in lines.items()}
        charts.append(bar_chart("라인별 불량률", "불량중량 ÷ 생산량, 점선 = 불량률 관리한계",
                                [(n, s["불량률"]) for n, s in lines.items()], lim, f"{lim}%",
                                lambda v: v > lim, 2, "%", det2, "초과"))
    charts_html = f'<div class="charts">{"".join(charts)}</div>'

    # 관리기준 이탈
    if r["이탈"]:
        rows = "".join(f'<tr><td>{esc(b["대상"])}</td><td class="bad">⚠ {esc(b["항목"])}</td>'
                       f'<td>{esc(b["값"])}</td><td>{esc(b["기준"])}</td></tr>' for b in r["이탈"])
        breach = (f'<div class="panel scroll"><table><tr><th>대상</th><th>항목</th><th>값</th><th>기준</th></tr>'
                  f'{rows}</table></div>')
    else:
        breach = '<div class="panel none">관리기준 이탈 없음</div>'

    # 데이터 확인 필요
    if r["확인필요"]:
        def tag(v):
            cls = {"제외": "ex", "포함": "in"}.get(v, "na")
            label = {"제외": "합계 제외", "포함": "합계 포함"}.get(v, v)
            return f'<span class="tag {cls}">{esc(label)}</span>'
        rows = "".join(f'<tr class="check"><td>⚠ {esc(i["구분"])}</td><td>{esc(i["로트번호"])}</td>'
                       f'<td>{esc(i["라인"])}</td><td class="wrap">{esc(i["내용"])}</td><td>{tag(i["합계"])}</td></tr>'
                       for i in r["확인필요"])
        check = (f'<div class="panel scroll"><table><tr><th>구분</th><th>로트번호</th><th>라인</th>'
                 f'<th>원래 값 / 내용</th><th>처리</th></tr>{rows}</table></div>')
    else:
        check = '<div class="panel none">확인 필요한 데이터 없음</div>'

    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>생산·품질 하루 현황 {esc(D)}</title>
<style>{CSS}</style>
</head>
<body>
<main>
<h1>생산·품질 하루 현황</h1>
<p class="sub">기준일 {esc(D)} · 생산일 기준 집계 · 열연 {len(lines)}개 라인</p>
<div class="cards">{cards}</div>
{notice}
<h2>라인별 현황</h2>
{line_table}
<h2>라인별 달성률 · 불량률</h2>
<p class="sub" style="margin-bottom:8px">막대에 마우스를 올리거나 Tab 키로 이동하면 자세한 값이 나옵니다.</p>
{charts_html}
<h2>관리기준 이탈 ({len(r["이탈"])}건)</h2>
{breach}
<h2>데이터 확인 필요 ({len(r["확인필요"])}건)</h2>
<p class="sub" style="margin-bottom:8px">말이 안 되는 값은 숨기거나 고치지 않고 원래 값 그대로 보여 줍니다.</p>
{check}
<footer>
가상 데이터로 만든 예시입니다. · 합격률·불량률은 기준일에 생산한 로트 기준(검사일·발생일과 무관) ·
비가동 사유 필수 = 관리기준 분 이상 · 생성: python 도구/make_dashboard.py {esc(D)}
</footer>
</main>
<div id="tip" role="tooltip"></div>
<script>{JS}</script>
</body>
</html>
"""


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="생산·품질 하루 현황 대시보드 생성")
    ap.add_argument("기준일", help="YYYY-MM-DD")
    D = ap.parse_args().기준일
    try:
        date.fromisoformat(D)
    except ValueError:
        sys.exit(f"[오류] 날짜 형식이 아닙니다: {D} (예: 2026-11-24)")
    r = aggregate(D)
    print_summary(r)
    OUT.write_text(render_html(r, r["관리기준"]), encoding="utf-8", newline="\n")
    print(f"\n→ {OUT.relative_to(ROOT)} 저장")


if __name__ == "__main__":
    main()
