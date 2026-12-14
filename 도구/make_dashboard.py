"""생산·품질 하루 현황 대시보드 생성기.

사용법:  python 도구/make_dashboard.py 2026-11-24
입력:    데이터/*.xlsx (읽기 전용)
출력:    docs/index.html  (집계 요약은 터미널에도 출력)

정의는 prd.md 7-1장 결정 사항을 따른다.
"""
import html
import math
import sys
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"

# 이상값 규칙
MAX_ACHIEVEMENT = 150.0  # 로트 달성률(%) 상한


# ---------------------------------------------------------------- 읽기
def read_sheet(filename, sheet=None):
    """엑셀 시트를 {열이름: 값} 행 목록으로 읽는다 (읽기 전용)."""
    wb = openpyxl.load_workbook(DATA / filename, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()
    header = rows[0]
    return [dict(zip(header, r)) for r in rows[1:] if any(v is not None for v in r)]


def load():
    return {
        "prod": read_sheet("생산실적_2026-11.xlsx"),
        "insp": read_sheet("품질검사_2026-11.xlsx", "검사결과"),
        "spec": {s["강종"]: s for s in read_sheet("품질검사_2026-11.xlsx", "강종별규격")},
        "defect": read_sheet("불량이력_2026-11.xlsx"),
        "std": {s["라인"]: s for s in read_sheet("관리기준.xlsx")},
    }


# ---------------------------------------------------------------- 집계
def pct(num, den):
    return None if not den else num / den * 100


def aggregate(data, day):
    prod_all, insp_all, defect_all = data["prod"], data["insp"], data["defect"]
    spec, std = data["spec"], data["std"]

    lot_count = Counter(r["로트번호"] for r in prod_all)
    prod_lots = {r["로트번호"] for r in prod_all}
    insp_by_lot = {r["로트번호"]: r for r in insp_all}

    rows = [dict(r) for r in prod_all if r["일자"] == day]
    if not rows:
        raise SystemExit(f"{day} 생산실적이 없습니다.")
    day_lots = {r["로트번호"] for r in rows}
    lot_line = {r["로트번호"]: r["라인"] for r in rows}

    flags = []  # 데이터 확인 필요 목록

    def flag(kind, lot, line, detail):
        flags.append({"유형": kind, "로트번호": lot, "라인": line, "내용": detail})

    # 1) 생산실적 행 단위 이상값 → 합계 제외
    for r in rows:
        reasons = []
        plan, actual = r["계획량(톤)"], r["생산량(톤)"]
        if actual is None:
            reasons.append("생산량 빈칸")
        elif plan and actual / plan * 100 > MAX_ACHIEVEMENT:
            reasons.append(f"달성률 {actual / plan * 100:,.1f}% (150% 초과)")
        if lot_count[r["로트번호"]] > 1:
            reasons.append(f"같은 로트 {lot_count[r['로트번호']]}행 중복")
        r["확인필요"] = reasons
        for reason in reasons:
            flag("생산실적", r["로트번호"], r["라인"],
                 f"{reason} (계획 {plan}톤, 생산 {actual if actual is not None else '빈칸'})")
    # 중복은 행마다 한 번씩 찍히므로 같은 내용은 한 번만 남긴다
    seen, uniq = set(), []
    for f in flags:
        key = tuple(f.values())
        if key not in seen:
            seen.add(key)
            uniq.append(f)
    flags[:] = uniq

    # 2) 검사 기록 없음 / 판정-규격 불일치
    insp_rows = []
    for lot in sorted(day_lots):
        q = insp_by_lot.get(lot)
        if q is None:
            flag("검사결과", lot, lot_line[lot], "생산은 있으나 검사 기록 없음")
            continue
        insp_rows.append({**q, "라인": lot_line[lot]})
        s = spec.get(q["강종"])
        if s:
            dev = abs(q["실측두께(mm)"] - q["목표두께(mm)"])
            ok = dev <= s["두께공차(±mm)"] and \
                s["인장강도_하한(MPa)"] <= q["인장강도(MPa)"] <= s["인장강도_상한(MPa)"]
            if ok != (q["판정"] == "합격"):
                flag("검사결과", lot, lot_line[lot],
                     f"판정 '{q['판정']}'이 규격과 다름 (두께편차 {dev:.3f}mm, 공차 ±{s['두께공차(±mm)']}mm, "
                     f"인장강도 {q['인장강도(MPa)']}MPa, 규격 {s['인장강도_하한(MPa)']}~{s['인장강도_상한(MPa)']})")

    # 3) 불량이력: 기준일 생산 로트에 연결, 생산실적에 없는 로트는 표시
    defects = []
    for d in defect_all:
        if d["로트번호"] in day_lots:
            defects.append(d)
        elif d["로트번호"] not in prod_lots and str(d["발생일시"]).startswith(day):
            flag("불량이력", d["로트번호"], d["라인"],
                 f"생산실적에 없는 로트번호 (불량중량 {d['불량중량(톤)']}톤, {d['발생일시']})")
    excluded_lots = {r["로트번호"] for r in rows if r["확인필요"]}

    # 4) 라인별 집계
    lines = sorted({r["라인"] for r in rows} | set(std))
    by_line = {}
    for line in lines:
        ok_rows = [r for r in rows if r["라인"] == line and not r["확인필요"]]
        plan = sum(r["계획량(톤)"] for r in ok_rows)
        actual = sum(r["생산량(톤)"] for r in ok_rows)
        down = sum(r["비가동(분)"] or 0 for r in ok_rows)
        qs = [q for q in insp_rows if q["라인"] == line]
        passed = sum(q["판정"] == "합격" for q in qs)
        dw = sum(d["불량중량(톤)"] for d in defects
                 if lot_line[d["로트번호"]] == line and d["로트번호"] not in excluded_lots)
        by_line[line] = {
            "행수": sum(r["라인"] == line for r in rows),
            "제외행": sum(r["라인"] == line and bool(r["확인필요"]) for r in rows),
            "계획량": plan, "생산량": actual, "달성률": pct(actual, plan),
            "검사수": len(qs), "합격수": passed, "합격률": pct(passed, len(qs)),
            "불량중량": dw, "불량률": pct(dw, actual), "비가동": down,
        }

    t = {k: sum(v[k] for v in by_line.values())
         for k in ("행수", "제외행", "계획량", "생산량", "검사수", "합격수", "불량중량", "비가동")}
    t["달성률"] = pct(t["생산량"], t["계획량"])
    t["합격률"] = pct(t["합격수"], t["검사수"])
    t["불량률"] = pct(t["불량중량"], t["생산량"])

    # 5) 관리기준 이탈
    breaches = []
    for line, v in by_line.items():
        s = std.get(line)
        if not s:
            continue
        if v["달성률"] is not None and v["달성률"] < s["목표달성률(%)"]:
            breaches.append((line, "달성률", f"{v['달성률']:.1f}% < 목표 {s['목표달성률(%)']}%"))
        if v["합격률"] is not None and v["합격률"] < s["목표합격률(%)"]:
            breaches.append((line, "합격률", f"{v['합격률']:.1f}% < 목표 {s['목표합격률(%)']}%"))
        if v["불량률"] is not None and v["불량률"] > s["불량률관리한계(%)"]:
            breaches.append((line, "불량률", f"{v['불량률']:.2f}% > 한계 {s['불량률관리한계(%)']}%"))
        for r in rows:
            if r["라인"] == line and (r["비가동(분)"] or 0) >= s["비가동사유필수(분)"] and not r["비가동사유"]:
                breaches.append((line, "비가동 사유 누락",
                                 f"{r['로트번호']} 비가동 {r['비가동(분)']}분, 사유 빈칸 (≥{s['비가동사유필수(분)']}분 필수)"))

    return {"day": day, "rows": rows, "by_line": by_line, "total": t,
            "flags": flags, "breaches": breaches, "defects": defects,
            "std": std, "insp_by_lot": insp_by_lot}


# ---------------------------------------------------------------- 출력
def fmt(v, nd=1, unit=""):
    return "-" if v is None else f"{v:,.{nd}f}{unit}"


def print_report(a):
    t = a["total"]
    print(f"\n[기준일] {a['day']}")
    print(f"[카드] 생산량 {fmt(t['생산량'], 2)}톤 | 달성률 {fmt(t['달성률'], 1, '%')} | "
          f"합격률 {fmt(t['합격률'], 1, '%')} | 불량률 {fmt(t['불량률'], 2, '%')}"
          f"   (이상값 {t['제외행']}행 합계 제외)")
    print("\n[라인별]")
    print("라인 | 행 | 제외 | 계획량 | 생산량 | 달성률 | 검사 | 합격 | 합격률 | 불량중량 | 불량률 | 비가동(분)")
    for line, v in list(a["by_line"].items()) + [("전체", t)]:
        print(f"{line} | {v['행수']} | {v['제외행']} | {fmt(v['계획량'], 2)} | {fmt(v['생산량'], 2)} | "
              f"{fmt(v['달성률'], 1, '%')} | {v['검사수']} | {v['합격수']} | {fmt(v['합격률'], 1, '%')} | "
              f"{fmt(v['불량중량'], 2)} | {fmt(v['불량률'], 2, '%')} | {v['비가동']}")
    print("\n[관리기준 이탈]")
    for b in a["breaches"] or [("-", "-", "없음")]:
        print("  ", " | ".join(b))
    print("\n[데이터 확인 필요]")
    for f in a["flags"] or [{"유형": "-", "로트번호": "-", "라인": "-", "내용": "없음"}]:
        print(f"   {f['유형']} | {f['로트번호']} | {f['라인']} | {f['내용']}")


# ---------------------------------------------------------------- HTML
def esc(v):
    return html.escape("" if v is None else str(v))


def common_std(std, key):
    """세 라인 관리기준이 같으면 그 값을, 다르면 None (전체 카드 비교용)."""
    vals = {s[key] for s in std.values()}
    return vals.pop() if len(vals) == 1 else None


def bar_chart(title, items, ref, ref_label, worse, nd, unit="%"):
    """items: [(라인, 값|None)], ref: 기준값, worse(v)->bool: 기준 이탈 여부."""
    W, H, L, R, T, B = 420, 250, 44, 16, 28, 34
    pw, ph = W - L - R, H - T - B
    vmax = max([v for _, v in items if v is not None] + [ref])
    if unit == "%" and vmax <= 100 and ref >= 50:
        top = 110
    else:
        top = vmax * 1.3 if vmax else 1
    step = {110: 25}.get(top) or nice_step(top)
    y = lambda v: T + ph - v / top * ph
    out = [f'<svg viewBox="0 0 {W} {H}" role="img" aria-label="{esc(title)}">']
    g = 0.0
    while g <= top + 1e-9:
        out.append(f'<line class="grid" x1="{L}" x2="{W - R}" y1="{y(g):.1f}" y2="{y(g):.1f}"/>'
                   f'<text class="axis" x="{L - 6}" y="{y(g) + 4:.1f}" text-anchor="end">{g:g}{unit}</text>')
        g += step
    slot = pw / len(items)
    bw = min(64, slot * 0.5)
    for i, (name, v) in enumerate(items):
        cx = L + slot * (i + 0.5)
        out.append(f'<text class="axis" x="{cx:.1f}" y="{H - B + 18}" text-anchor="middle">{esc(name)}</text>')
        if v is None:
            out.append(f'<text class="val" x="{cx:.1f}" y="{T + ph - 6}" text-anchor="middle">-</text>')
            continue
        bad = worse(v)
        x0, x1, yt, yb = cx - bw / 2, cx + bw / 2, y(v), T + ph
        r = min(4, yb - yt)
        d = (f"M{x0:.1f},{yb:.1f} V{yt + r:.1f} Q{x0:.1f},{yt:.1f} {x0 + r:.1f},{yt:.1f} "
             f"H{x1 - r:.1f} Q{x1:.1f},{yt:.1f} {x1:.1f},{yt + r:.1f} V{yb:.1f} Z")
        tip = f"{name} {v:.{nd}f}{unit} ({ref_label} {ref:g}{unit}){' — 기준 이탈' if bad else ''}"
        label = f"{v:.{nd}f}{unit}" + (" ▲이탈" if bad else "")
        out.append(f'<g class="bar{" bad" if bad else ""}"><title>{esc(tip)}</title>'
                   f'<rect class="hit" x="{cx - slot / 2:.1f}" y="{T}" width="{slot:.1f}" height="{ph}"/>'
                   f'<path d="{d}"/>'
                   f'<text class="val" x="{cx:.1f}" y="{yt - 7:.1f}" text-anchor="middle">{esc(label)}</text></g>')
    yr = y(ref)
    out.append(f'<line class="ref" x1="{L}" x2="{W - R}" y1="{yr:.1f}" y2="{yr:.1f}"/>')
    out.append(f'<line class="base" x1="{L}" x2="{W - R}" y1="{T + ph}" y2="{T + ph}"/></svg>')
    out.append(f'<p class="note"><span class="dash"></span> 점선 = {esc(ref_label)} {ref:g}{unit} · '
               f'<span class="st bad">▲이탈</span> = 관리기준 이탈</p>')
    return "".join(out)


def nice_step(top):
    raw = top / 4
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1, 2, 2.5, 5, 10):
        if raw <= m * mag:
            return m * mag
    return 10 * mag


CSS = """
:root{color-scheme:light;--bg:#f5f6f8;--surface:#fff;--text:#191919;--text2:#666;--line:#e3e5e8;
--series:#257de0;--critical:#dc3c3d;--crit-bg:#fdecec;--warn:#fbb315;--warn-bg:#fff6e0;--good:#0a8a1f}
@media (prefers-color-scheme:dark){:root{color-scheme:dark;--bg:#111;--surface:#191919;--text:#efefef;--text2:#9c9c9c;
--line:#333;--series:#338ced;--crit-bg:#3a1c1c;--warn-bg:#3a2f12;--good:#0aac23}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);font:14px/1.5 "Malgun Gothic","Apple SD Gothic Neo","Noto Sans KR",system-ui,sans-serif;font-variant-numeric:tabular-nums}
main{max-width:1120px;margin:0 auto;padding:28px 20px 48px}
header{display:flex;flex-wrap:wrap;align-items:baseline;gap:6px 18px;margin-bottom:18px}
h1{font-size:22px;margin:0}
.day{font-size:15px;color:var(--text2)}.day b{color:var(--text);font-size:20px}
h2{font-size:16px;margin:0 0 12px}
section{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:18px 20px;margin-top:16px}
.alert{background:var(--warn-bg);border:2px solid var(--warn);border-radius:10px;padding:12px 16px;font-weight:600}
.alert a{color:inherit}
.cards{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-top:16px}
.card{background:var(--surface);border:1px solid var(--line);border-radius:10px;padding:16px 18px}
.card .k{color:var(--text2);font-size:13px}.card .v{font-size:30px;font-weight:700;margin:4px 0}
.card .v small{font-size:15px;font-weight:600;color:var(--text2);margin-left:3px}
.card .s{font-size:12.5px;color:var(--text2)}
.st{font-weight:700;white-space:nowrap}.st.ok{color:var(--good)}.st.bad{color:var(--critical)}
.charts{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.charts section{margin-top:0}
.charts-wrap{margin-top:16px}
svg{width:100%;height:auto;display:block}
.grid{stroke:var(--line);stroke-width:1}.base{stroke:var(--text2);stroke-width:1}
.axis{fill:var(--text2);font-size:12px}.val{fill:var(--text);font-size:12.5px;font-weight:700}
.bar path{fill:var(--series)}.bar.bad path{fill:var(--critical)}.bar .hit{fill:transparent}
.bar:hover path{opacity:.8}
.ref{stroke:var(--text2);stroke-width:1.5;stroke-dasharray:6 4}
.dash{display:inline-block;width:22px;border-top:1.5px dashed var(--text2);vertical-align:middle}
table{width:100%;border-collapse:collapse;font-size:13.5px}
th,td{padding:7px 10px;border-bottom:1px solid var(--line);text-align:left;white-space:nowrap}
td.wrap{white-space:normal;min-width:240px}
th{color:var(--text2);font-weight:600;font-size:12.5px;white-space:nowrap}
td.n,th.n{text-align:right}
tr.total td{font-weight:700;border-top:2px solid var(--text2)}
tr.flag td{background:var(--crit-bg)}
.badge{display:inline-block;background:var(--critical);color:#fff;border-radius:4px;padding:1px 7px;font-size:12px;font-weight:700;white-space:nowrap}
.why{color:var(--critical);font-size:12.5px;font-weight:600}
.empty{color:var(--text2)}
.note{color:var(--text2);font-size:12.5px;margin:10px 0 0}
.scroll{overflow-x:auto}
footer{color:var(--text2);font-size:12.5px;margin-top:20px}
footer ul{margin:6px 0;padding-left:18px}
@media (max-width:820px){.cards{grid-template-columns:repeat(2,1fr)}.charts{grid-template-columns:1fr}}
"""


def render_html(a):
    t, std, by_line = a["total"], a["std"], a["by_line"]
    tg_ach = common_std(std, "목표달성률(%)")
    tg_pass = common_std(std, "목표합격률(%)")
    lim_def = common_std(std, "불량률관리한계(%)")
    n_flag = len(a["flags"])

    def status(v, ref, low_is_bad):
        if v is None or ref is None:
            return ""
        bad = v < ref if low_is_bad else v > ref
        return ('<span class="st bad">▲ 기준 이탈</span>' if bad else '<span class="st ok">✓ 기준 충족</span>')

    def card(k, v, unit, sub, st=""):
        return (f'<div class="card"><div class="k">{k}</div><div class="v">{v}<small>{unit}</small></div>'
                f'<div class="s">{sub} {st}</div></div>')

    cards = "".join([
        card("전체 생산량", fmt(t["생산량"], 2), "톤", f"계획 {fmt(t['계획량'], 2)}톤"),
        card("달성률", fmt(t["달성률"], 1), "%", f"목표 {tg_ach}%" if tg_ach is not None else "",
             status(t["달성률"], tg_ach, True)),
        card("합격률", fmt(t["합격률"], 1), "%",
             f"{t['합격수']}/{t['검사수']}로트" + (f" · 목표 {tg_pass}%" if tg_pass is not None else ""),
             status(t["합격률"], tg_pass, True)),
        card("불량률", fmt(t["불량률"], 2), "%",
             f"불량 {fmt(t['불량중량'], 2)}톤" + (f" · 한계 {lim_def}%" if lim_def is not None else ""),
             status(t["불량률"], lim_def, False)),
    ])

    alert = ""
    if n_flag:
        alert = (f'<div class="alert">⚠ 데이터 확인 필요 {n_flag}건 — 이상값 {t["제외행"]}행은 원래 값 그대로 '
                 f'표시하고 합계에서는 제외했습니다. <a href="#check">목록 보기 ↓</a></div>')

    def cell_rate(line, key, v, nd, low_is_bad, std_key):
        s = std.get(line)
        mark = ""
        if s and v is not None:
            bad = v < s[std_key] if low_is_bad else v > s[std_key]
            mark = ' <span class="st bad">▲</span>' if bad else ""
        return f'<td class="n">{fmt(v, nd, "%")}{mark}</td>'

    trs = []
    for line, v in list(by_line.items()) + [("전체", t)]:
        trs.append(
            f'<tr{" class=total" if line == "전체" else ""}><td>{esc(line)}</td>'
            f'<td class="n">{v["행수"]}</td><td class="n">{v["제외행"] or "-"}</td>'
            f'<td class="n">{fmt(v["계획량"], 2)}</td><td class="n">{fmt(v["생산량"], 2)}</td>'
            + cell_rate(line, "달성률", v["달성률"], 1, True, "목표달성률(%)")
            + f'<td class="n">{v["검사수"]}</td><td class="n">{v["합격수"]}</td>'
            + cell_rate(line, "합격률", v["합격률"], 1, True, "목표합격률(%)")
            + f'<td class="n">{fmt(v["불량중량"], 2)}</td>'
            + cell_rate(line, "불량률", v["불량률"], 2, False, "불량률관리한계(%)")
            + f'<td class="n">{v["비가동"]:,}</td></tr>')
    line_table = (
        '<div class="scroll"><table><thead><tr><th>라인</th><th class="n">생산 행</th><th class="n">합계 제외</th>'
        '<th class="n">계획량(톤)</th><th class="n">생산량(톤)</th><th class="n">달성률</th><th class="n">검사</th>'
        '<th class="n">합격</th><th class="n">합격률</th><th class="n">불량중량(톤)</th><th class="n">불량률</th>'
        '<th class="n">비가동(분)</th></tr></thead><tbody>' + "".join(trs) + '</tbody></table></div>'
        '<p class="note">▲ = 관리기준 이탈. 계획량·생산량·불량중량·비가동은 "데이터 확인 필요" 행을 뺀 합계입니다.</p>')

    lines = list(by_line)
    ach_ref = tg_ach if tg_ach is not None else min(s["목표달성률(%)"] for s in std.values())
    def_ref = lim_def if lim_def is not None else max(s["불량률관리한계(%)"] for s in std.values())
    chart_ach = bar_chart("라인별 달성률", [(l, by_line[l]["달성률"]) for l in lines], ach_ref, "목표",
                          lambda v: v < ach_ref, 1)
    chart_def = bar_chart("라인별 불량률", [(l, by_line[l]["불량률"]) for l in lines], def_ref, "한계",
                          lambda v: v > def_ref, 2)

    if a["breaches"]:
        breach_html = ('<table><thead><tr><th>라인</th><th>항목</th><th>내용</th></tr></thead><tbody>'
                       + "".join(f'<tr><td>{esc(l)}</td><td><span class="st bad">▲ {esc(k)}</span></td>'
                                 f'<td>{esc(d)}</td></tr>' for l, k, d in a["breaches"])
                       + '</tbody></table>')
    else:
        breach_html = '<p class="empty">관리기준 이탈 없음</p>'

    if a["flags"]:
        flag_html = ('<div class="scroll"><table><thead><tr><th></th><th>자료</th><th>로트번호</th><th>라인</th>'
                     '<th>내용</th></tr></thead><tbody>'
                     + "".join(f'<tr class="flag"><td><span class="badge">데이터 확인 필요</span></td>'
                               f'<td>{esc(f["유형"])}</td><td>{esc(f["로트번호"])}</td><td>{esc(f["라인"])}</td>'
                               f'<td class="wrap">{esc(f["내용"])}</td></tr>' for f in a["flags"])
                     + '</tbody></table></div>'
                     '<p class="note">값을 고치거나 지우지 않았습니다. 원본 엑셀을 확인해 주세요.</p>')
    else:
        flag_html = '<p class="empty">데이터 확인 필요 항목 없음</p>'

    flagged_lots = {f["로트번호"] for f in a["flags"]}
    drs = []
    for r in a["rows"]:
        q = a["insp_by_lot"].get(r["로트번호"])
        why = "; ".join(r["확인필요"] + [f["내용"] for f in a["flags"]
                                          if f["로트번호"] == r["로트번호"] and f["유형"] != "생산실적"])
        flag = bool(why) or r["로트번호"] in flagged_lots
        actual = r["생산량(톤)"]
        drs.append(
            f'<tr{" class=flag" if flag else ""}><td>{esc(r["라인"])}</td><td>{esc(r["교대조"])} {esc(r["근무"])}</td>'
            f'<td>{esc(r["로트번호"])}</td><td>{esc(r["강종"])}</td>'
            f'<td class="n">{fmt(r["계획량(톤)"], 2)}</td>'
            f'<td class="n">{"<b>빈칸</b>" if actual is None else fmt(actual, 2)}</td>'
            f'<td class="n">{r["비가동(분)"]}</td><td>{esc(r["비가동사유"]) or "-"}</td>'
            f'<td>{esc(q["판정"]) if q else "<b>없음</b>"}</td>'
            f'<td class="wrap">{"<span class=badge>데이터 확인 필요</span> <span class=why>" + esc(why) + "</span>" if flag else ""}</td></tr>')
    detail = ('<div class="scroll"><table><thead><tr><th>라인</th><th>교대</th><th>로트번호</th><th>강종</th>'
              '<th class="n">계획량(톤)</th><th class="n">생산량(톤)</th><th class="n">비가동(분)</th><th>비가동사유</th>'
              '<th>검사판정</th><th>확인</th></tr></thead><tbody>' + "".join(drs) + '</tbody></table></div>')

    return f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>생산·품질 하루 현황 {esc(a["day"])}</title>
<style>{CSS}</style>
</head>
<body>
<main>
<header><h1>생산·품질 하루 현황</h1><div class="day">기준일 <b>{esc(a["day"])}</b></div></header>
{alert}
<div class="cards">{cards}</div>
<section><h2>라인별 현황</h2>{line_table}</section>
<div class="charts-wrap charts">
<section><h2>라인별 달성률</h2>{chart_ach}</section>
<section><h2>라인별 불량률</h2>{chart_def}</section>
</div>
<section><h2>관리기준 이탈</h2>{breach_html}</section>
<section id="check"><h2>데이터 확인 필요</h2>{flag_html}</section>
<section><h2>로트별 상세 (생산실적 원본 값)</h2>{detail}</section>
<footer>
<b>계산 기준</b>
<ul>
<li>달성률 = 생산량 합 ÷ 계획량 합 × 100</li>
<li>합격률 = 기준일 생산 로트의 검사 합격 수 ÷ 검사 수 × 100 (검사일은 다음 날일 수 있음, 판정은 원본 그대로)</li>
<li>불량률 = 기준일 생산 로트의 불량중량 합 ÷ 생산량 합 × 100 (불량이력은 로트의 생산일 기준)</li>
<li>"데이터 확인 필요" 행(달성률 150% 초과, 생산량 빈칸, 같은 로트 중복)은 합계에서 제외</li>
</ul>
자료: 생산실적_2026-11.xlsx · 품질검사_2026-11.xlsx(검사결과) · 불량이력_2026-11.xlsx · 관리기준.xlsx
· 생성: python 도구/make_dashboard.py {esc(a["day"])}
</footer>
</main>
</body>
</html>
"""


def main(argv):
    if len(argv) != 2:
        raise SystemExit("사용법: python 도구/make_dashboard.py YYYY-MM-DD")
    sys.stdout.reconfigure(encoding="utf-8")
    a = aggregate(load(), argv[1])
    print_report(a)
    out = ROOT / "docs" / "index.html"
    out.parent.mkdir(exist_ok=True)
    out.write_text(render_html(a), encoding="utf-8")
    print(f"\n저장: {out.relative_to(ROOT)}")


if __name__ == "__main__":
    main(sys.argv)
