"""
output/events.json → docs/index.html (GitHub Pages로 보여줄 웹페이지)
- 지난 수집(output/previous.json)과 비교해 새로 생긴 행사에 NEW 표시
- 최신 엑셀을 docs/latest.xlsx로 복사해 다운로드 버튼 제공
"""
import json
import os
import shutil

from make_excel import merge, tag

TEMPLATE = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>아울렛 행사 모아보기</title>
<style>
  :root { --ink:#1d2433; --sub:#667085; --line:#e4e7ec; --bg:#f6f7f9; --navy:#1f3a5f; --new:#d92d20; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:-apple-system,"Apple SD Gothic Neo","Malgun Gothic",sans-serif; color:var(--ink); background:var(--bg); }
  header { background:var(--navy); color:#fff; padding:20px 24px; }
  header h1 { margin:0 0 6px; font-size:20px; }
  header p { margin:0; font-size:13px; opacity:.85; }
  main { max-width:1200px; margin:0 auto; padding:16px; }
  .cards { display:grid; grid-template-columns:repeat(auto-fit,minmax(150px,1fr)); gap:10px; margin-bottom:14px; }
  .card { background:#fff; border:1px solid var(--line); border-radius:10px; padding:12px 14px; }
  .card b { display:block; font-size:13px; color:var(--sub); font-weight:500; margin-bottom:4px; }
  .card span { font-size:15px; }
  .tabs { display:flex; gap:6px; margin-bottom:10px; flex-wrap:wrap; }
  .tabs button { border:1px solid var(--line); background:#fff; padding:8px 14px; border-radius:999px; cursor:pointer; font-size:14px; }
  .tabs button.on { background:var(--navy); color:#fff; border-color:var(--navy); }
  .filters { display:flex; gap:8px; flex-wrap:wrap; align-items:center; margin-bottom:10px; }
  .filters select, .filters input[type=search] { padding:7px 10px; border:1px solid var(--line); border-radius:8px; font-size:14px; background:#fff; }
  .filters input[type=search] { min-width:200px; flex:1; }
  .filters label { font-size:14px; display:flex; gap:4px; align-items:center; }
  .count { font-size:13px; color:var(--sub); margin:4px 0 8px; }
  table { width:100%; border-collapse:collapse; background:#fff; border:1px solid var(--line); border-radius:10px; overflow:hidden; font-size:14px; }
  th { background:#eef1f5; text-align:left; padding:9px 10px; font-weight:600; white-space:nowrap; }
  td { padding:9px 10px; border-top:1px solid var(--line); vertical-align:top; }
  td:last-child { white-space:nowrap; }
  td.detail { color:var(--sub); font-size:13px; max-width:420px; }
  .new { display:inline-block; background:var(--new); color:#fff; font-size:11px; font-weight:700; padding:1px 6px; border-radius:4px; margin-right:6px; vertical-align:middle; }
  .chip { display:inline-block; background:#eef1f5; border-radius:4px; padding:1px 6px; font-size:12px; }
  a { color:#175cd3; }
  .dl { display:inline-block; background:#fff; color:var(--navy); padding:6px 12px; border-radius:8px; text-decoration:none; font-size:13px; font-weight:600; margin-top:10px; }
  @media (max-width:700px) { .hide-m { display:none; } td.detail { max-width:none; } }
</style>
</head>
<body>
<header>
  <h1>아울렛 사은행사·행사 모아보기</h1>
  <p>현대아울렛 · 커넥트현대 · 신세계아울렛 · 롯데프리미엄아울렛 (21개점) / 수집일 <b id="date"></b> / 각 사 공식 홈페이지 기준</p>
  <a class="dl" href="latest.xlsx">엑셀 내려받기</a>
</header>
<main>
  <div class="cards" id="cards"></div>
  <div class="tabs" id="tabs"></div>
  <div class="filters">
    <select id="fBrand"><option value="">전체 유통사</option></select>
    <select id="fStore"><option value="">전체 점포</option></select>
    <select id="fType"><option value="">전체 유형</option></select>
    <input type="search" id="fText" placeholder="행사명·브랜드 검색">
    <label><input type="checkbox" id="fNew"> 새 행사만</label>
  </div>
  <div class="count" id="count"></div>
  <table><thead id="thead"></thead><tbody id="tbody"></tbody></table>
</main>
<script>
const DATA = __DATA__;
const TABS = [["사은","사은행사"],["공통","공통 행사 (3개점 이상)"],["행사","점포별 행사"]];
let tab = "사은";
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
$("date").textContent = DATA.date;

const brands = [...new Set(DATA.rows.map(r => r.b))];
$("cards").innerHTML = brands.map(b => {
  const rs = DATA.rows.filter(r => r.b === b);
  const sa = rs.filter(r => r.k === "사은").length, ev = rs.filter(r => r.k === "행사").length, nw = rs.filter(r => r.n).length;
  return `<div class="card"><b>${esc(b)}</b><span>사은 ${sa} · 행사 ${ev}${nw ? ` · <span style="color:var(--new)">NEW ${nw}</span>` : ""}</span></div>`;
}).join("");
$("tabs").innerHTML = TABS.map(([k, l]) => `<button data-k="${k}">${l}</button>`).join("");
$("tabs").onclick = e => { if (e.target.dataset.k) { tab = e.target.dataset.k; render(); } };
brands.forEach(b => $("fBrand").add(new Option(b, b)));
[...new Set(DATA.rows.map(r => r.t))].sort().forEach(t => $("fType").add(new Option(t, t)));
function fillStores() {
  const b = $("fBrand").value, cur = $("fStore").value;
  const stores = [...new Set(DATA.rows.filter(r => !b || r.b === b).flatMap(r => r.sl))].sort();
  $("fStore").innerHTML = '<option value="">전체 점포</option>' + stores.map(s => `<option>${esc(s)}</option>`).join("");
  if (stores.includes(cur)) $("fStore").value = cur;
}
["fBrand","fStore","fType","fText","fNew"].forEach(id => $(id).addEventListener("input", () => { if (id === "fBrand") fillStores(); render(); }));

function render() {
  document.querySelectorAll("#tabs button").forEach(b => b.classList.toggle("on", b.dataset.k === tab));
  const b = $("fBrand").value, s = $("fStore").value, t = $("fType").value, q = $("fText").value.trim().toLowerCase(), onlyNew = $("fNew").checked;
  let rs = DATA.rows.filter(r => tab === "사은" ? r.k === "사은" : tab === "공통" ? (r.k === "행사" && r.c >= 3) : r.k === "행사");
  rs = rs.filter(r => (!b || r.b === b) && (!s || r.sl.includes(s) || r.s === "전점") && (!t || r.t === t) && (!onlyNew || r.n)
                   && (!q || (r.title + " " + r.d + " " + r.p).toLowerCase().includes(q)));
  $("count").textContent = `${rs.length}건`;
  const head = tab === "사은" ? ["유통사","점포","행사명","기간","상세(조건·증정품)",""] : ["유통사","점포","행사명","기간","장소","유형",""];
  $("thead").innerHTML = "<tr>" + head.map((h, i) => `<th class="${(tab === "사은" && i === 4) || (tab !== "사은" && i === 4) ? "hide-m" : ""}">${h}</th>`).join("") + "</tr>";
  $("tbody").innerHTML = rs.map(r => {
    const title = (r.n ? '<span class="new">NEW</span>' : "") + esc(r.title);
    const link = r.l ? `<a href="${esc(r.l)}" target="_blank" rel="noopener">보기</a>` : "";
    return tab === "사은"
      ? `<tr><td>${esc(r.b)}</td><td>${esc(r.s)}</td><td>${title}</td><td>${esc(r.p)}</td><td class="detail hide-m">${esc(r.d)}</td><td>${link}</td></tr>`
      : `<tr><td>${esc(r.b)}</td><td>${esc(r.s)}</td><td>${title}</td><td>${esc(r.p)}</td><td class="hide-m">${esc(r.pl)}</td><td><span class="chip">${esc(r.t)}</span></td><td>${link}</td></tr>`;
  }).join("") || `<tr><td colspan="7" style="color:var(--sub)">조건에 맞는 행사가 없습니다.</td></tr>`;
}
fillStores();
render();
</script>
</body>
</html>
"""


def key(r):
    return (r["유통사"], r["점포"], r["구분"], r["행사명"])


if __name__ == "__main__":
    with open("output/events.json", encoding="utf-8") as f:
        data = json.load(f)
    old_keys = set()
    if os.path.exists("output/previous.json"):
        with open("output/previous.json", encoding="utf-8") as f:
            old_keys = {key(r) for r in json.load(f).get("행사", [])}
    new_keys = {key(r) for r in data["행사"] if old_keys and key(r) not in old_keys}

    rows = []
    for r in merge(data["행사"]):
        is_new = any((r["유통사"], s, r["구분"], r["행사명"]) in new_keys for s in r["점포목록"])
        rows.append({"b": r["유통사"], "s": r["점포"], "sl": r["점포목록"], "c": r["점포수"], "k": r["구분"],
                     "title": r["행사명"], "p": r["기간"], "pl": r["장소"], "d": r["상세"], "l": r["링크"],
                     "t": tag(r["행사명"]), "n": is_new})

    payload = json.dumps({"date": data["수집일"], "rows": rows}, ensure_ascii=False).replace("</", "<\\/")
    os.makedirs("docs", exist_ok=True)
    with open("docs/index.html", "w", encoding="utf-8") as f:
        f.write(TEMPLATE.replace("__DATA__", payload))
    xlsx = f"reports/아울렛행사_{data['수집일']}.xlsx"
    if os.path.exists(xlsx):
        shutil.copy(xlsx, "docs/latest.xlsx")
    print("페이지 저장: docs/index.html", f"(NEW {len(new_keys)}건)")
