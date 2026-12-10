"""
아울렛 사은행사·행사 수집기
- 현대아울렛·커넥트현대 10개점 / 신세계사이먼 5개점 / 롯데프리미엄아울렛 6개점
- 각 사 공식 홈페이지에 공개된 행사 목록만 읽습니다.
- 결과: output/events.json (+ GitHub 실행 화면에 요약표)
"""
import json
import os
import re
import time
from datetime import datetime, timedelta, timezone

import requests
from bs4 import BeautifulSoup

KST = timezone(timedelta(hours=9))
TODAY = datetime.now(KST).date()
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/131.0 Safari/537.36")
PAUSE = 0.4  # 사이트 부담을 줄이기 위해 요청 사이에 쉬는 시간(초)

rows = []      # 수집 결과
problems = []  # 실패한 점포 기록


def add(brand, store, kind, title, period, place="", detail="", link=""):
    rows.append({
        "유통사": brand, "점포": store, "구분": kind,
        "행사명": re.sub(r"\s+", " ", title or "").strip(),
        "기간": re.sub(r"\s+", " ", period or "").strip(),
        "장소": re.sub(r"\s+", " ", place or "").strip(),
        "상세": re.sub(r"\s+", " ", detail or "").strip()[:500],
        "링크": link,
    })


def ended(end_text):
    """기간 끝 날짜가 오늘보다 이전이면 True. 날짜를 못 읽으면 False(남겨둠)."""
    if not end_text:
        return False
    s = re.sub(r"\([^)]*\)", "", end_text).strip()
    m = re.search(r"(\d{2,4})[.\-](\d{1,2})[.\-](\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if y < 100:
            y += 2000
    else:
        m = re.search(r"(\d{1,2})[./](\d{1,2})", s)
        if not m:
            return False
        mo, d = int(m.group(1)), int(m.group(2))
        y = TODAY.year
        if mo < TODAY.month - 6:  # 12월에 '1.3'이 나오면 내년 1월
            y += 1
    try:
        return datetime(y, mo, d).date() < TODAY
    except ValueError:
        return False


# ───────────────────────── 현대아울렛·커넥트현대 ─────────────────────────
HD_STORES = {
    "B00172000": ("현대프리미엄아울렛", "김포점"), "B00174000": ("현대프리미엄아울렛", "송도점"),
    "B00177000": ("현대프리미엄아울렛", "대전점"), "B00178000": ("현대프리미엄아울렛", "SPACE1"),
    "B00173000": ("현대시티아울렛", "동대문점"), "B00175000": ("현대시티아울렛", "가든파이브점"),
    "B00171000": ("현대시티아울렛", "가산점"), "B00176000": ("현대시티아울렛", "대구점"),
    "B00124000": ("커넥트현대", "부산"), "B00179000": ("커넥트현대", "청주"),
}
# 행사가 아닌 안내성 게시물은 제외
HD_SKIP = ["셔틀", "Shuttle", "메뉴모음", "수령처", "Gift Desk", "赠品", "贈品", "プレゼント",
           "VOUCHER", "VIP 선정", "여행사", "사용처", "무료 주차", "우수고객 프로그램",
           "증정 기준", "증정기준", "지급 기준", "제외 브랜드", "장병", "Only at Hyundai"]


def hd_date(s):
    return f"{s[:4]}.{s[4:6]}.{s[6:8]}" if s and len(s) >= 8 else ""


def hd_detail(session, code, branch):
    url = f"https://www.ehyundai.com/newPortal/SN/SN_0201000.do?evntCrdCd={code}&category=event&page=1&branchCd={branch}"
    html = session.get(url, timeout=20).text
    text = BeautifulSoup(html, "html.parser").get_text("\n")
    text = re.sub(r"[ \t]+", " ", text)
    text = re.sub(r"\n\s*\n+", "\n", text)
    a, z = text.find("행사 정보"), text.find("고객님께 추천")
    if a < 0:  # '행사 정보' 칸이 없는 글은 이미지 설명 다음부터 읽음
        a = text.find("이미지 사진")
        a = a + 1 if a >= 0 else -1
    body = text[a + 5:z] if 0 <= a < z else ""
    body = body.split("이미지 사진")[0]
    return " / ".join(x.strip() for x in body.split("\n") if x.strip())


def collect_hyundai():
    cache = {}
    s = requests.Session()
    s.headers["User-Agent"] = UA
    for branch, (brand, store) in HD_STORES.items():
        try:
            page = s.get(f"https://www.ehyundai.com/newPortal/SN/SN_0101000.do?branchCd={branch}&SN=1", timeout=20).text
            m = re.search(r"curtMblDmCd\s*=\s*['\"](D\d+)['\"]", page) or re.search(r"D\d{13}", page)
            dm = m.group(1) if m and m.groups() else (m.group(0) if m else None)
            if not dm:
                raise RuntimeError("점포 코드를 찾지 못함")
            for type_cd, kind in (("02", "사은"), ("01", "행사")):
                pg, pages = 1, 1
                while pg <= pages and pg <= 5:
                    param = f"mblDmCd={dm}&evntCrdTypeCd={type_cd}&pageSize=30&page={pg}"
                    res = s.get("https://www.ehyundai.com/newPortal/SN/GetCmsContentsAJX.do",
                                params={"apiID": "ifAppHdcms012", "param": param}, timeout=20).json()
                    r = res.get("result") or {}
                    pages = r.get("pageCount") or 1
                    for it in r.get("items") or []:
                        title = it.get("evntCrdNm") or ""
                        if any(k in title for k in HD_SKIP):
                            continue
                        start = hd_date(it.get("expsEvntStartDt") or it.get("evntStrtDt"))
                        end = it.get("expsEvntEndTxt") or hd_date(it.get("expsEvntEndDt") or it.get("evntEndDt"))
                        if ended(end):
                            continue
                        code = it.get("evntCrdCd")
                        link = f"https://www.ehyundai.com/newPortal/SN/SN_0201000.do?evntCrdCd={code}&branchCd={branch}"
                        if code not in cache:
                            time.sleep(PAUSE)
                            try:
                                cache[code] = hd_detail(s, code, branch)
                            except Exception:
                                cache[code] = ""
                        detail = cache[code]
                        add(brand, store, kind, title, f"{start} ~ {end}", it.get("evntPlceNm") or "", detail, link)
                    pg += 1
                    time.sleep(PAUSE)
        except Exception as e:
            problems.append(f"{brand} {store}: {e}")


# ───────────────────────── 신세계아울렛 (신세계사이먼) ─────────────────────────
SSG_STORES = {"01": "여주점", "02": "파주점", "03": "부산점", "05": "시흥점", "06": "제주점"}


def collect_simon():
    s = requests.Session()
    s.headers["User-Agent"] = UA
    seen = set()
    for code, store in SSG_STORES.items():
        try:
            for disp, kind in (("GIFT", "사은"), ("NEWS", "행사")):
                q = json.dumps({"searchStoreCode": code, "displayType": disp, "language": "", "currentPage": 1})
                items = s.get("https://www.premiumoutlets.co.kr/api/shopping-info/news-list",
                              params={"q": q, "currentPage": 1, "dataPerPage": 60, "counter": 1}, timeout=20).json()
                for it in items:
                    end = it.get("saleToDate") or "소진시"
                    if ended(it.get("saleToDate")):
                        continue
                    shared = any(sc.get("storeCode") == "00" for sc in it.get("storeCodeList") or [])
                    key = (it.get("id"), "전점" if shared else store)
                    if key in seen:
                        continue
                    seen.add(key)
                    path = "gift" if disp == "GIFT" else "special"
                    body = BeautifulSoup(it.get("content") or "", "html.parser").get_text(" ", strip=True)
                    add("신세계사이먼", "전점" if shared else store, kind, it.get("title"),
                        f"{it.get('saleFromDate') or ''} ~ {end}", "",
                        body or "상세 내용은 이미지로 게시됨",
                        f"https://www.premiumoutlets.co.kr/rpage/shopping-info/news/{path}-detail/{code}/{it.get('id')}")
                time.sleep(PAUSE)
        except Exception as e:
            problems.append(f"신세계사이먼 {store}: {e}")


# ───────────────────────── 롯데아울렛 ─────────────────────────
LT_STORES = {  # 롯데프리미엄아울렛 6개점
    "0406": "의왕점", "0352": "동부산점", "0362": "기흥점",
    "0331": "김해점", "0346": "이천점", "0339": "파주점",
}
LT = "https://www.lotteshopping.com"


def lt_detail(session, url):
    soup = BeautifulSoup(session.get(url, timeout=20).text, "html.parser")
    for tag in soup(["script", "style"]):
        tag.decompose()
    body = soup.select_one(".__body")
    return body.get_text(" ", strip=True) if body else ""


def collect_lotte():
    details = {}
    for code, store in LT_STORES.items():
        try:
            s = requests.Session()  # 롯데는 점포 선택이 접속 기록(세션)에 저장되므로 점포마다 새로 시작
            s.headers["User-Agent"] = UA
            s.get(f"{LT}/contents/shpgInfo?cstrCd={code}", timeout=20)
            for tp, kind in (("C00901", "사은"), ("C00903", "행사")):
                seen = set()
                for pg in range(1, 7):
                    html = s.post(f"{LT}/contents/shpgInfoList",
                                  data={"cntsTpCd": tp, "page": pg, "size": 12, "totalCnt": 0},
                                  headers={"X-Requested-With": "XMLHttpRequest"}, timeout=20).text
                    items = BeautifulSoup(html, "html.parser").select("li.content-item")
                    new = 0
                    for li in items:
                        a = li.find("a")
                        m = re.search(r"goUrl\('(\w+)',\s*'(\w+)'\)", (a.get("onclick") if a else "") or "")
                        no = m.group(2) if m else ""
                        if no in seen:
                            continue
                        seen.add(no)
                        new += 1
                        title = li.select_one(".__title").get_text(" ", strip=True) if li.select_one(".__title") else ""
                        info = [x.get_text(strip=True) for x in li.select(".__info span")]
                        period = li.select_one(".__date").get_text(" ", strip=True) if li.select_one(".__date") else ""
                        if info and info[0].startswith("백화점"):  # 아울렛 목록에 섞여 나오는 백화점 행사 제외
                            continue
                        if ended(period.split("~")[-1]):
                            continue
                        if kind == "사은":
                            link = f"{LT}/thku/thkuDetail?thkuNo={no}"
                        else:
                            link = f"{LT}/shpgnews/shpgnewsDetail?shpgNewsNo={no}"
                        detail = ""
                        if no:
                            if no not in details:
                                time.sleep(PAUSE)
                                try:
                                    details[no] = lt_detail(s, link)
                                except Exception:
                                    details[no] = ""
                            detail = details[no]
                        place = " / ".join(x for x in info if x)
                        add("롯데프리미엄아울렛", store, kind, title, period, place, detail, link)
                    time.sleep(PAUSE)
                    if len(items) < 12 or new == 0:
                        break
        except Exception as e:
            problems.append(f"롯데프리미엄아울렛 {store}: {e}")


# ───────────────────────── 실행 ─────────────────────────
def summary_markdown():
    brands = ["현대프리미엄아울렛", "현대시티아울렛", "커넥트현대", "신세계사이먼", "롯데프리미엄아울렛"]
    lines = [f"## 수집 결과 ({TODAY})", "", "| 유통사 | 사은 | 행사 |", "|---|---|---|"]
    for b in brands:
        sa = sum(1 for r in rows if r["유통사"] == b and r["구분"] == "사은")
        ev = sum(1 for r in rows if r["유통사"] == b and r["구분"] == "행사")
        lines.append(f"| {b} | {sa} | {ev} |")
    lines += ["", f"**실패한 점포: {len(problems)}곳**"] + [f"- {p}" for p in problems]
    lines += ["", "### 사은행사 목록", "", "| 유통사 | 점포 | 행사명 | 기간 |", "|---|---|---|---|"]
    for r in rows:
        if r["구분"] == "사은":
            lines.append(f"| {r['유통사']} | {r['점포']} | {r['행사명'].replace('|', '/')} | {r['기간']} |")
    return "\n".join(lines)


if __name__ == "__main__":
    for name, fn in (("현대", collect_hyundai), ("신세계", collect_simon), ("롯데", collect_lotte)):
        before = len(rows)
        fn()
        print(f"[{name}] {len(rows) - before}건 수집")
    os.makedirs("output", exist_ok=True)
    result = {"수집일": str(TODAY), "수집시각": datetime.now(KST).strftime("%H:%M"), "실패": problems, "행사": rows}
    with open("output/events.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    # 날짜별 기록은 지우지 않고 계속 쌓아 둠 (원문 페이지가 사라져도 내용이 남도록)
    os.makedirs("output/history", exist_ok=True)
    with open(f"output/history/{TODAY}.json", "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=1)
    md = summary_markdown()
    print(md)
    if os.environ.get("GITHUB_STEP_SUMMARY"):
        with open(os.environ["GITHUB_STEP_SUMMARY"], "a", encoding="utf-8") as f:
            f.write(md + "\n")
