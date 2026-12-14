"""검산: docs/index.html 에 찍힌 숫자를 원본 엑셀에서 독립적으로 다시 계산해 비교한다.

사용법:  python 도구/check_dashboard.py 2026-11-24
make_dashboard.py 를 import 하지 않는다 (같은 실수를 반복하지 않도록 따로 계산).
"""
import re
import sys
from html.parser import HTMLParser
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "데이터"
HTML = ROOT / "docs" / "index.html"


def sheet(name, ws_name=None):
    wb = openpyxl.load_workbook(DATA / name, read_only=True, data_only=True)
    ws = wb[ws_name] if ws_name else wb.active
    it = ws.iter_rows(values_only=True)
    head = next(it)
    out = [dict(zip(head, r)) for r in it]
    wb.close()
    return out


# ---------------------------------------------------------------- 기대값 (독립 계산)
def expected(day):
    prod = sheet("생산실적_2026-11.xlsx")
    insp = {r["로트번호"]: r for r in sheet("품질검사_2026-11.xlsx", "검사결과")}
    defect = sheet("불량이력_2026-11.xlsx")
    std = {r["라인"]: r for r in sheet("관리기준.xlsx")}

    n_lot = {}
    for r in prod:
        n_lot[r["로트번호"]] = n_lot.get(r["로트번호"], 0) + 1

    today = [r for r in prod if r["일자"] == day]
    bad = lambda r: (r["생산량(톤)"] is None or r["생산량(톤)"] > r["계획량(톤)"] * 1.5
                     or n_lot[r["로트번호"]] > 1)
    good = [r for r in today if not bad(r)]
    good_lots = {r["로트번호"] for r in good}
    line_of = {r["로트번호"]: r["라인"] for r in today}

    res = {}
    for line in sorted(std) + ["전체"]:
        sel = lambda r: line == "전체" or r["라인"] == line
        g = [r for r in good if sel(r)]
        plan = sum(r["계획량(톤)"] for r in g)
        act = sum(r["생산량(톤)"] for r in g)
        lots = sorted({r["로트번호"] for r in today if sel(r)})
        judged = [insp[l]["판정"] for l in lots if l in insp]
        dw = sum(d["불량중량(톤)"] for d in defect if d["로트번호"] in good_lots and sel({"라인": line_of[d["로트번호"]]}))
        res[line] = {
            "생산 행": sum(1 for r in today if sel(r)),
            "합계 제외": sum(1 for r in today if sel(r) and bad(r)),
            "계획량(톤)": plan, "생산량(톤)": act,
            "달성률": act / plan * 100 if plan else None,
            "검사": len(judged), "합격": judged.count("합격"),
            "합격률": judged.count("합격") / len(judged) * 100 if judged else None,
            "불량중량(톤)": dw, "불량률": dw / act * 100 if act else None,
            "비가동(분)": sum(r["비가동(분)"] for r in g),
        }
    breaches = set()
    for line, s in std.items():
        v = res[line]
        if v["달성률"] is not None and v["달성률"] < s["목표달성률(%)"]: breaches.add((line, "달성률"))
        if v["합격률"] is not None and v["합격률"] < s["목표합격률(%)"]: breaches.add((line, "합격률"))
        if v["불량률"] is not None and v["불량률"] > s["불량률관리한계(%)"]: breaches.add((line, "불량률"))
        for r in today:
            if r["라인"] == line and r["비가동(분)"] >= s["비가동사유필수(분)"] and not r["비가동사유"]:
                breaches.add((line, "비가동 사유 누락"))
    return res, breaches, len(today)


# ---------------------------------------------------------------- HTML 읽기
class Tables(HTMLParser):
    """section(h2 제목)별로 table 행의 셀 텍스트를 모은다."""
    def __init__(self):
        super().__init__()
        self.sections, self.cur, self.h2, self.row, self.cell = {}, None, False, None, None

    def handle_starttag(self, tag, attrs):
        if tag == "h2": self.h2, self.cur = True, ""
        elif tag == "tr": self.row = []
        elif tag in ("td", "th") and self.row is not None: self.cell = ""

    def handle_endtag(self, tag):
        if tag == "h2": self.h2 = False; self.sections.setdefault(self.cur, [])
        elif tag in ("td", "th") and self.cell is not None: self.row.append(self.cell.strip()); self.cell = None
        elif tag == "tr" and self.row is not None: self.sections[self.cur].append(self.row); self.row = None

    def handle_data(self, data):
        if self.h2: self.cur += data
        elif self.cell is not None: self.cell += data


def num(text):
    t = text.replace(",", "").replace("%", "").replace("▲", "").strip()
    return None if t in ("-", "") else float(t)


# ---------------------------------------------------------------- 비교
def main(day):
    sys.stdout.reconfigure(encoding="utf-8")
    page = HTML.read_text(encoding="utf-8")
    exp, exp_breach, n_today = expected(day)
    fails, n = [], 0

    def check(what, got, want, nd):
        nonlocal n
        n += 1
        w = None if want is None else round(want, nd)
        ok = (got is None and w is None) or (got is not None and w is not None and abs(got - w) < 1e-9)
        if not ok:
            fails.append(f"{what}: 화면 {got} / 검산 {w}")

    # 0) 기준일, 외부 참조
    n += 2
    if f"기준일 <b>{day}</b>" not in page: fails.append("기준일 표시 불일치")
    if re.search(r"https?://|<script|<link|src=", page): fails.append("외부 참조 발견")

    # 1) 카드
    cards = dict(re.findall(r'<div class="k">(.*?)</div><div class="v">(.*?)<small>', page))
    t = exp["전체"]
    check("카드 생산량", num(cards["전체 생산량"]), t["생산량(톤)"], 2)
    check("카드 달성률", num(cards["달성률"]), t["달성률"], 1)
    check("카드 합격률", num(cards["합격률"]), t["합격률"], 1)
    check("카드 불량률", num(cards["불량률"]), t["불량률"], 2)

    # 2) 라인별 표
    p = Tables(); p.feed(page)
    rows = p.sections["라인별 현황"]
    head, body = rows[0], rows[1:]
    nd = {"계획량(톤)": 2, "생산량(톤)": 2, "달성률": 1, "합격률": 1, "불량중량(톤)": 2, "불량률": 2}
    seen = set()
    for r in body:
        line = r[0]; seen.add(line)
        for col, cell in zip(head[1:], r[1:]):
            got = num(cell)
            want = exp[line][col]
            if col == "합계 제외" and want == 0: want = None  # 화면은 0을 '-'로 표시
            check(f"{line} {col}", got, want, nd.get(col, 0))
    n += 1
    if seen != set(exp): fails.append(f"라인 목록 불일치: {sorted(seen)}")

    # 3) 관리기준 이탈
    got_b = {(r[0], r[1].replace("▲", "").strip()) for r in p.sections["관리기준 이탈"][1:]}
    n += 1
    if got_b != exp_breach: fails.append(f"관리기준 이탈 불일치: 화면 {sorted(got_b)} / 검산 {sorted(exp_breach)}")

    # 4) 데이터 확인 필요: prd.md 3장에서 찾은 7건 중 이상값 6건이 모두 보이는지
    must = {"HR2611-0415", "HR2611-0416", "HR2611-0427", "HR2611-0422", "HR2611-0432", "HR2611-1420"}
    got_f = {r[2] for r in p.sections["데이터 확인 필요"][1:]}
    n += 1
    if day == "2026-11-24" and not must <= got_f: fails.append(f"데이터 확인 필요 누락: {sorted(must - got_f)}")

    # 5) 로트별 상세: 원본 행 수 그대로, 이상값 원래 값 그대로
    detail = p.sections["로트별 상세 (생산실적 원본 값)"][1:]
    n += 1
    if len(detail) != n_today: fails.append(f"상세 행 수: 화면 {len(detail)} / 원본 {n_today}")
    if day == "2026-11-24":
        n += 1
        d = {r[2]: r for r in detail}
        if not (d["HR2611-0415"][5] == "24,070.00" and d["HR2611-0416"][5] == "빈칸"
                and sum(r[2] == "HR2611-0427" for r in detail) == 2):
            fails.append("이상값 원래 값 표시 불일치")

    print(f"[검산] {day}: {n}개 항목 중 {n - len(fails)}개 일치")
    for f in fails:
        print("  ✗", f)
    return 1 if fails else 0


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("사용법: python 도구/check_dashboard.py YYYY-MM-DD")
    raise SystemExit(main(sys.argv[1]))
