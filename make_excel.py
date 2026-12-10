"""
output/events.json → reports/아울렛행사_YYYY-MM-DD.xlsx
- 여러 점포에 똑같이 올라온 행사는 한 줄로 합칩니다 (점포 칸에 점포명을 모아 적음)
- 시트: 요약 / 사은행사 / 공통 행사 / 점포별 행사
"""
import json
import re
import os
from collections import OrderedDict

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

FONT = "맑은 고딕"
HDR_FILL = PatternFill("solid", start_color="1F3A5F")
HDR_FONT = Font(name=FONT, bold=True, color="FFFFFF", size=10)
BODY = Font(name=FONT, size=10)
LINK = Font(name=FONT, size=10, color="0563C1", underline="single")
SIDE = Side(style="thin", color="D0D5DD")
BORDER = Border(left=SIDE, right=SIDE, top=SIDE, bottom=SIDE)
WRAP = Alignment(wrap_text=True, vertical="top")

STORE_COUNT = {"현대프리미엄아울렛": 4, "현대시티아울렛": 4, "커넥트현대": 2, "신세계사이먼": 5, "롯데프리미엄아울렛": 6}
BRANDS = list(STORE_COUNT)


def tag(title):
    t = title.upper()
    rules = [("팝업", ["POP-UP", "POP UP", "팝업", "NOW OPEN", "OPENING", "GRAND OPEN", "신규"]),
             ("시즌오프", ["SEASON OFF", "시즌오프", "시즌 오프", "클리어런스", "CLEARANCE"]),
             ("아우터·방한", ["아우터", "OUTER", "패딩", "다운", "모피", "방한"]),
             ("대형행사", ["BLACK FRIDAY", "블랙데이", "SUPER SALE", "페스타", "FESTA", "대전", "감사제", "위크", "WEEK"]),
             ("할인·특가", ["%", "특가", "할인", "SALE", "균일가", "PROMOTION", "프로모션"]),
             ("F&B", ["케이크", "도넛", "떡", "호떡", "옥수수", "다이닝", "식당", "맛집", "커피", "훠궈", "프레시마켓", "밀크바", "캔디"]),
             ("체험·이벤트", ["이벤트", "EVENT", "체험", "LUCKY", "드로우"])]
    for name, kws in rules:
        if any(k in t for k in kws):
            return name
    return "기타"


POINT_WORDS = ["만원", "만 원", "이상", "증정", "드립니다", "적립", "할인", "캐시백", "%", "무이자", "리워드", "상품권", "포인트"]
SKIP_WORDS = ["유의사항", "불가", "제외", "문의", "한정수량", "소진 시 조기", "반납", "영수증에 한", "중복"]


def key_points(detail, limit=3):
    """상세 원문에서 금액 조건·증정 내용이 들어간 문장만 최대 3개 뽑는다."""
    out = []
    text = (detail or "")
    for mark in ["사은종료", "●", "※", "★", "ㆍ"]:
        text = text.replace(mark, " / ")
    for part in text.split(" / "):
        p = part.strip(" ·-*")
        if len(p) < 4 or len(p) > 80:
            continue
        if any(w in p for w in POINT_WORDS) and not any(w in p for w in SKIP_WORDS) and p not in out:
            out.append(p)
        if len(out) >= limit:
            break
    return " / ".join(out)


def event_points(detail):
    """일반 행사 상세에서 참여 브랜드 · 할인율 · 대표 상품을 뽑아 최대 3줄로 만든다."""
    text = detail or ""
    if not text or text == "상세 내용은 이미지로 게시됨":
        return ""
    parts = [p.strip() for p in text.split(" / ")]
    lines = []

    # 참여 브랜드: '참여 브랜드 : …' 문구, 또는 현대 상세의 '브랜드 / 가격정보' 순서
    brands = []
    m = re.search(r"참여\s*브랜드\s*[:：]\s*([^※●/]{2,80})", text)
    if m:
        brands = [b.strip() for b in re.split(r"[,，ㅣ|]", m.group(1)) if b.strip()]
    else:
        for i, p in enumerate(parts[1:], 1):
            prev = parts[i - 1]
            if (p == "가격정보" and 1 < len(prev) <= 20 and prev.count(" ") <= 1 and prev not in brands
                    and not re.search(r"\d|기간|장소|상품|정보|혜택|프로모션|만나|할인|세요|시즌|특가", prev)):
                brands.append(prev)
    if brands:
        lines.append("브랜드: " + ", ".join(brands[:6]) + (" 외" if len(brands) > 6 else ""))

    # 할인율: '최대 60%', 'UP TO 70%', '+20% 추가' 같은 표현
    found = []
    for m in re.finditer(r"(최대\s*|UP TO\s*|Up To\s*|up to\s*|\+\s*)?(\d{1,2}(?:\s*[~∼-]\s*\d{1,2})?)\s*%(\s*(?:추가\s*)?(?:할인|OFF|off|SALE))?", text):
        t = re.sub(r"\s+", " ", m.group(0)).strip()
        if t not in found:
            found.append(t)
    if found:
        lines.append("할인: " + ", ".join(found[:4]))

    # 대표 상품: '제품명 / 이름 / … / 판매가 / 가격' (현대) 또는 '이름 정가원 판매가원' (롯데)
    items = []
    for i, p in enumerate(parts):
        if p != "브랜드명" or i + 1 >= len(parts):
            continue
        brand = parts[i + 1]
        j = next((k for k in range(i + 2, min(i + 5, len(parts))) if parts[k] == "제품명"), None)
        if j is None:
            continue
        g = next((k for k in range(j + 1, min(j + 6, len(parts))) if parts[k] == "가격"), j + 1)
        name = " ".join(parts[j + 1:g]).strip()
        if not name:                     # 브랜드 칸에 상품명이 들어간 경우
            brand, name = "", brand
        price = next((parts[k + 1] for k in range(g, min(g + 6, len(parts) - 1)) if parts[k] == "판매가"), "")
        items.append(" ".join(x for x in [brand, name, price.replace(" ", "")] if x))
        if brand and brand not in brands and len(brands) < 8:
            brands.append(brand)
    if not items:
        for i, p in enumerate(parts):
            if p == "제품명" and i + 1 < len(parts) and parts[i + 1] != "가격":
                price = next((parts[k + 1] for k in range(i + 2, min(i + 9, len(parts) - 1)) if parts[k] == "판매가"), "")
                items.append(f"{parts[i + 1]} {price.replace(' ', '')}".strip())
    if brands and not any(l.startswith("브랜드") for l in lines):
        lines.insert(0, "브랜드: " + ", ".join(brands[:6]) + (" 외" if len(brands) > 6 else ""))
    if not items:
        for m in re.finditer(r"([가-힣A-Za-z][가-힣A-Za-z0-9()&\- ]{2,30}?)\s+([\d,]{4,9})\s*원\s*([\d,]{4,9})\s*원", text):
            items.append(f"{m.group(1).strip()} {m.group(3)}원")
    if not items:
        for m in re.finditer(r"([가-힣A-Za-z][가-힣A-Za-z0-9()&\- ]{2,30}?)\s+([\d,]{4,9})\s*원", text):
            items.append(f"{m.group(1).strip()} {m.group(2)}원")
    if items:
        lines.append("상품: " + ", ".join(items[:3]))
    return " / ".join(lines)


def parse_period(period, collected):
    """'12.1(화) ~ 12.31(목)' 같은 기간 글자를 (시작일, 종료일) 'YYYY-MM-DD'로 바꾼다. 종료일을 모르면 ''."""
    from datetime import date, timedelta
    base = date.fromisoformat(collected)
    text = re.sub(r"\([^)]*\)", "", period or "")

    def one(t):
        m = re.search(r"(\d{2,4})[.\-](\d{1,2})[.\-](\d{1,2})", t)
        if m:
            y = int(m.group(1)); y = y + 2000 if y < 100 else y
            return date(y, int(m.group(2)), int(m.group(3))), True
        m = re.search(r"(\d{1,2})[./](\d{1,2})", t)
        if m:
            return date(base.year, int(m.group(1)), int(m.group(2))), False
        return None, False

    no_end = "OPEN" in text.upper()
    halves = text.split("~", 1)
    try:
        start, s_full = one(halves[0])
        end, e_full = one(halves[1]) if len(halves) > 1 else (start, s_full)
    except ValueError:
        return "", ""
    if start and not s_full and start > base + timedelta(days=60):
        start = start.replace(year=start.year - 1)       # 12월에 수집한 '1.1' 시작은 올해 1월
    if end and not e_full and start and end < start:
        end = end.replace(year=end.year + 1)             # '12.1 ~ 1.7'이면 끝은 내년
    if no_end:
        end = None
    return (start.isoformat() if start else ""), (end.isoformat() if end else "")


def sa_kind(title):
    """사은행사를 사은(증정) / 카드혜택 / 안내로 나눈다."""
    if any(w in title for w in ["기준", "제외", "장소 소개", "프로그램", "안내"]) and "%" not in title:
        if not any(w in title for w in ["무이자", "캐시백"]):
            return "안내"
    if any(w in title for w in ["무이자", "캐시백", "제휴카드", "거스름돈", "카드는"]):
        return "카드혜택"
    return "사은"


def merge(rows):
    """같은 유통사·구분·행사명·기간이면 한 줄로 합치고 점포를 모은다."""
    groups = OrderedDict()
    for r in rows:
        key = (r["유통사"], r["구분"], r["행사명"], r["기간"])
        if key not in groups:
            groups[key] = dict(r, 점포목록=[])
        if r["점포"] not in groups[key]["점포목록"]:
            groups[key]["점포목록"].append(r["점포"])
    out = []
    for g in groups.values():
        stores = g["점포목록"]
        n = len(stores)
        if "전점" in stores or n >= STORE_COUNT.get(g["유통사"], 99):
            g["점포"], g["점포수"] = "전점", STORE_COUNT.get(g["유통사"], n)
        else:
            g["점포"], g["점포수"] = ", ".join(stores), n
        out.append(g)
    return out


def table(ws, widths, name, link_col=None):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=len(widths)):
        for c in row:
            c.font, c.alignment, c.border = BODY, WRAP, BORDER
    for c in ws[1][:len(widths)]:
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    if link_col:
        for r in range(2, ws.max_row + 1):
            c = ws.cell(row=r, column=link_col)
            if c.value and str(c.value).startswith("http"):
                c.hyperlink, c.value, c.font = c.value, "바로가기", LINK
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        t = Table(displayName=name, ref=f"A1:{get_column_letter(len(widths))}{ws.max_row}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
        ws.add_table(t)


def build(data, path):
    rows = merge(data["행사"])
    sa = [r for r in rows if r["구분"] == "사은"]
    ev = [r for r in rows if r["구분"] == "행사"]
    common = [r for r in ev if r["점포수"] >= 3]

    wb = Workbook()
    ws0 = wb.active
    ws0.title = "요약"

    ws1 = wb.create_sheet("사은행사")
    ws1.append(["유통사", "분류", "점포", "행사명", "기간", "장소/참여방법", "핵심 조건·혜택", "상세 원문", "링크"])
    for r in sorted(sa, key=lambda r: ((BRANDS.index(r["유통사"]) if r["유통사"] in BRANDS else 99), ["사은", "카드혜택", "안내"].index(sa_kind(r["행사명"])), r["점포"])):
        ws1.append([r["유통사"], sa_kind(r["행사명"]), r["점포"], r["행사명"], r["기간"], r["장소"], key_points(r["상세"]), r["상세"], r["링크"]])
    table(ws1, [16, 10, 22, 38, 24, 24, 46, 60, 10], "SA", link_col=9)

    ws2 = wb.create_sheet("공통 행사")
    ws2.append(["유통사", "점포 수", "점포", "행사명", "기간", "유형"])
    for r in sorted(common, key=lambda r: ((BRANDS.index(r["유통사"]) if r["유통사"] in BRANDS else 99), -r["점포수"])):
        ws2.append([r["유통사"], r["점포수"], r["점포"], r["행사명"], r["기간"], tag(r["행사명"])])
    table(ws2, [16, 8, 40, 44, 26, 12], "COMMON")

    ws3 = wb.create_sheet("점포별 행사")
    ws3.append(["유통사", "점포", "행사명", "기간", "장소", "유형", "핵심 내용", "상세 원문", "링크"])
    for r in sorted(ev, key=lambda r: ((BRANDS.index(r["유통사"]) if r["유통사"] in BRANDS else 99), r["점포"])):
        ws3.append([r["유통사"], r["점포"], r["행사명"], r["기간"], r["장소"], tag(r["행사명"]), event_points(r["상세"]) or key_points(r["상세"]), r["상세"], r["링크"]])
    table(ws3, [16, 22, 40, 22, 22, 12, 40, 50, 10], "EVENTS", link_col=9)

    # 요약 시트 (건수는 다른 시트를 세는 수식이라 시트를 고치면 같이 바뀜)
    ws0["A1"] = "아울렛 사은행사·행사 주간 수집"
    ws0["A1"].font = Font(name=FONT, bold=True, size=14)
    ws0["A2"] = f"수집일: {data['수집일']} {data.get('수집시각', '')} / 출처: 각 사 공식 홈페이지 / 여러 점포 공통 행사는 한 줄로 합침"
    ws0["A2"].font = Font(name=FONT, size=10, color="555555")
    ws0.append([])
    ws0.append(["유통사", "점포 수", "사은행사", "공통 행사", "점포별 행사"])
    first = ws0.max_row + 1
    for b in BRANDS:
        r = ws0.max_row + 1
        ws0.append([b, STORE_COUNT[b], f"=COUNTIF(사은행사!$A:$A,A{r})",
                    f"=COUNTIF('공통 행사'!$A:$A,A{r})", f"=COUNTIF('점포별 행사'!$A:$A,A{r})"])
    last = ws0.max_row
    ws0.append(["합계"] + [f"=SUM({c}{first}:{c}{last})" for c in "BCDE"])
    total = ws0.max_row
    for i, w in enumerate([16, 10, 12, 12, 14], 1):
        ws0.column_dimensions[get_column_letter(i)].width = w
    for c in ws0[first - 1][:5]:
        c.font, c.fill, c.border = HDR_FONT, HDR_FILL, BORDER
        c.alignment = Alignment(horizontal="center")
    for r in range(first, total + 1):
        for c in ws0[r][:5]:
            c.font, c.border = Font(name=FONT, size=10, bold=(r == total)), BORDER
            if c.column > 1:
                c.alignment = Alignment(horizontal="center")
    notes = ["※ 공통 행사: 같은 유통사의 3개 점포 이상에 똑같이 올라온 행사",
             "※ 유형은 행사명 단어로 자동 분류한 것이라 틀릴 수 있음",
             "※ 신세계사이먼 사은행사는 상세가 이미지로만 게시되어 조건 칸이 비어 있음 (링크로 확인)"]
    if data.get("실패"):
        notes.append("※ 이번 주 수집 실패 점포: " + ", ".join(data["실패"]))
    ws0.append([])
    for n in notes:
        ws0.append([n])
        ws0.cell(row=ws0.max_row, column=1).font = Font(name=FONT, size=10, color="444444")

    os.makedirs(os.path.dirname(path), exist_ok=True)
    wb.save(path)


if __name__ == "__main__":
    with open("output/events.json", encoding="utf-8") as f:
        data = json.load(f)
    out = f"reports/아울렛행사_{data['수집일']}.xlsx"
    build(data, out)
    print("저장:", out)
