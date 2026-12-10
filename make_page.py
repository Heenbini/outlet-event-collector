"""
output/events.json → docs/index.html (GitHub Pages로 보여줄 웹페이지)
- 위 탭: 사은행사 / 행사
- 유통사 버튼: 현대프리미엄 / 현대시티 / 커넥트현대 / 신세계 / 롯데프리미엄 → 누르면 점포 버튼이 나옴
- 지난 수집(output/previous.json)과 비교해 새로 생긴 행사에 NEW 표시
- 최신 엑셀을 docs/latest.xlsx로 복사해 다운로드 버튼 제공
"""
import json
import os
import shutil

from make_excel import event_points, key_points, merge, parse_period, sa_kind, tag

BRAND_INFO = [  # (데이터 속 이름, 화면 이름, 색, 선택 버튼 글자색)
    ("현대프리미엄아울렛", "현대프리미엄", "#1f8a4c", "#fff"),
    ("현대시티아울렛", "현대시티", "#1d5fd6", "#fff"),
    ("커넥트현대", "커넥트현대", "#e6b000", "#191f28"),
    ("신세계사이먼", "신세계사이먼", "#d0312d", "#fff"),
    ("롯데프리미엄아울렛", "롯데프리미엄", "#6b4fa0", "#fff"),
]

TEMPLATE = r"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>아울렛 행사 모아보기</title>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/static/pretendard.min.css">
<style>
  :root { --ink:#191f28; --sub:#6b7684; --faint:#8b95a1; --line:#e5e8eb; --bg:#f2f4f6; --dark:#191f28; --new:#ff6b00; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:Pretendard,-apple-system,"Malgun Gothic",sans-serif; color:var(--ink); background:var(--bg); -webkit-font-smoothing:antialiased; }
  header { background:var(--dark); color:#fff; }
  .top { max-width:960px; margin:0 auto; padding:18px 16px 0; display:flex; flex-wrap:wrap; justify-content:space-between; align-items:flex-start; gap:12px; }
  .top h1 { margin:0; font-size:19px; font-weight:700; letter-spacing:-.3px; }
  .top p { margin:4px 0 0; font-size:12.5px; color:#b0b8c1; }
  .hd-right { flex:none; display:flex; gap:6px; align-items:center; }
  .hd-right select { background:#2b3340; color:#fff; border:1px solid #4e5968; border-radius:8px; padding:6px 8px; font:inherit; font-size:12.5px; }
  .run { background:var(--new); border-color:var(--new); cursor:pointer; font:inherit; font-size:12.5px; }
  .run:disabled { opacity:.6; cursor:default; }
  .runbox { display:none; background:#fff; border:1px solid var(--line); border-radius:12px; padding:14px 16px; font-size:13.5px; line-height:1.6; margin-bottom:12px; }
  .runbox input { width:100%; border:1px solid var(--line); border-radius:8px; padding:8px 10px; font:inherit; font-size:13px; margin:8px 0; }
  .runbox .btns { display:flex; gap:6px; flex-wrap:wrap; }
  .runbox button { border:1px solid var(--line); background:#fff; border-radius:8px; padding:6px 12px; font:inherit; font-size:13px; cursor:pointer; }
  .runbox button.main { background:var(--ink); color:#fff; border-color:var(--ink); }
  .runbox .muted { color:var(--sub); font-size:12.5px; }
  .past { display:none; background:#fff4e5; color:#8a4b00; border-radius:10px; padding:10px 14px; font-size:13.5px; margin-bottom:12px; }
  .past button { margin-left:8px; border:0; background:#8a4b00; color:#fff; border-radius:6px; padding:4px 10px; font:inherit; font-size:12.5px; cursor:pointer; }
  .dl { flex:none; color:#fff; border:1px solid #4e5968; padding:6px 11px; border-radius:8px; text-decoration:none; font-size:12.5px; }
  .tabs { max-width:960px; margin:12px auto 0; padding:0 16px; display:flex; gap:22px; }
  .tabs button { background:none; border:0; color:#8b95a1; font:inherit; font-size:16px; font-weight:600; padding:10px 0 12px; border-bottom:3px solid transparent; cursor:pointer; }
  .tabs button.on { color:#fff; border-bottom-color:var(--new); }
  .tabs .n { font-size:12px; margin-left:4px; color:inherit; opacity:.8; }
  main { max-width:960px; margin:0 auto; padding:14px 16px 40px; }
  .row { display:flex; gap:6px; overflow-x:auto; padding-bottom:2px; margin-bottom:8px; scrollbar-width:none; }
  .row::-webkit-scrollbar { display:none; }
  .chip { flex:none; border:1px solid var(--line); background:#fff; color:var(--ink); border-radius:999px; padding:7px 13px; font:inherit; font-size:14px; cursor:pointer; white-space:nowrap; }
  .chip .c { color:var(--faint); font-size:12px; margin-left:3px; }
  .chip.on { background:var(--ink); color:#fff; border-color:var(--ink); }
  .chip.on .c { color:#d1d6db; }
  .chip.brand:not([data-v=""])::before { content:""; display:inline-block; width:8px; height:8px; border-radius:50%; background:var(--bc); margin-right:6px; vertical-align:1px; }
  .chip.brand.on::before { background:var(--fg) !important; }
  .chip.brand.on { background:var(--bc); border-color:var(--bc); color:var(--fg, #fff); }
  .chip.brand.on .c { color:inherit; opacity:.75; }
  .chip.small { padding:5px 11px; font-size:13px; }
  .dates { align-items:center; }
  .dates input[type=date] { flex:none; border:1px solid var(--line); border-radius:8px; padding:5px 8px; font:inherit; font-size:13px; background:#fff; color:var(--ink); }
  .dates .lbl { flex:none; font-size:13px; color:var(--sub); margin-right:2px; }
  .tools { display:flex; gap:8px; align-items:center; margin:4px 0 12px; }
  .tools input[type=search] { flex:1; border:1px solid var(--line); border-radius:10px; padding:9px 12px; font:inherit; font-size:14px; background:#fff; }
  .toggle { flex:none; font-size:13.5px; display:flex; align-items:center; gap:5px; color:var(--sub); }
  .count { font-size:13px; color:var(--sub); margin:0 2px 8px; }
  .card { position:relative; background:#fff; border-radius:12px; padding:14px 16px 14px 18px; margin-bottom:8px; overflow:hidden; }
  .card::before { content:""; position:absolute; left:0; top:0; bottom:0; width:4px; background:var(--bc); }
  .meta { display:flex; flex-wrap:wrap; gap:6px; align-items:center; font-size:12.5px; color:var(--sub); margin-bottom:5px; }
  .badge { font-size:11.5px; font-weight:600; padding:2px 7px; border-radius:5px; background:#f2f4f6; color:var(--sub); }
  .badge.b { background:color-mix(in srgb, var(--bc) 14%, white); color:color-mix(in srgb, var(--bc) 75%, black); }
  .badge.new { background:var(--new); color:#fff; }
  .title { font-size:15.5px; font-weight:600; line-height:1.4; letter-spacing:-.2px; }
  .period { font-size:13px; color:var(--sub); margin-top:3px; }
  .points { margin:8px 0 0; padding:0; list-style:none; font-size:13.5px; line-height:1.5; }
  .points li { padding-left:12px; position:relative; }
  .points li::before { content:""; position:absolute; left:2px; top:.62em; width:4px; height:4px; border-radius:50%; background:var(--bc); }
  details { margin-top:8px; font-size:12.5px; color:var(--sub); line-height:1.55; }
  summary { cursor:pointer; color:var(--faint); }
  .go { position:absolute; right:14px; top:13px; font-size:12.5px; color:#3182f6; text-decoration:none; }
  .card .title { padding-right:40px; }
  .empty { text-align:center; color:var(--sub); padding:40px 0; }
  .note { font-size:12px; color:var(--faint); margin-top:18px; line-height:1.6; }
</style>
</head>
<body>
<header>
  <div class="top">
    <div>
      <h1>아울렛 사은행사 · 행사 모아보기</h1>
      <p><span id="dateText">__DATE__</span> 수집 · 각 사 공식 홈페이지 기준 · 매주 금·월 오전 8시 30분 업데이트</p>
    </div>
    <div class="hd-right">
      <select id="datePick" title="수집일 선택"></select>
      <a class="dl" id="dl" href="latest.xlsx">엑셀 받기</a>
      <button class="dl run" id="runBtn" type="button">지금 수집</button>
    </div>
  </div>
  <div class="tabs" id="tabs"></div>
</header>
<main>
  <div class="runbox" id="runbox"></div>
  <div class="past" id="past"></div>
  <div class="row" id="brands"></div>
  <div class="row" id="stores"></div>
  <div class="row" id="subs"></div>
  <div class="row dates" id="dates"></div>
  <div class="tools">
    <input type="search" id="q" placeholder="행사명 · 브랜드 검색">
    <label class="toggle"><input type="checkbox" id="onlyNew"> 새 행사만</label>
  </div>
  <div class="count" id="count"></div>
  <div id="list"></div>
  <p class="note">※ 여러 점포에 똑같이 올라온 행사는 한 장으로 합쳤어요. · 신세계는 상세가 대부분 이미지로만 게시되어 '원문'에서 확인해야 해요. · 기간 검색은 행사 기간이 고른 날짜와 겹치는 행사를 보여줘요(끝나는 날이 정해지지 않은 행사는 항상 포함). · 지난 수집 기록은 저장소에 날짜별로 계속 보관돼요(같은 날 여러 번 수집하면 마지막 것만 남고 수집 시각이 표시돼요). · '지금 수집'은 열쇠를 입력한 기기에서만 작동해요(버튼을 오른쪽 클릭하면 열쇠 삭제). · 분류와 핵심 조건은 자동으로 뽑은 것이라 틀릴 수 있어요.</p>
</main>
<script>
let D = __DATA__;
const DATES = D.dates, LATEST = D.date;
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"]/g, c => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const color = Object.fromEntries(D.brands.map(b => [b.key, b.color]));
const label = Object.fromEntries(D.brands.map(b => [b.key, b.label]));
const WD = "일월화수목금토";
const dLabel = d => { const x = new Date(d + "T00:00:00"); return `${d.slice(5).replace("-", "/")}(${WD[x.getDay()]})`; };
$("datePick").innerHTML = DATES.map((x, i) => `<option value="${x.date}">${dLabel(x.date)}${x.time ? " " + x.time : ""}${i === 0 ? " 최신" : ""}</option>`).join("");
async function loadDate(d) {
  if (d !== D.date) D = d === LATEST && window.__latest ? window.__latest : await (await fetch(`data/${d}.json`)).json();
  $("datePick").value = d;
  $("dateText").textContent = (D.date + " " + (D.time || "")).trim();
  const info = DATES.find(x => x.date === d);
  $("dl").href = d === LATEST ? "latest.xlsx" : `xlsx/${d}.xlsx`;
  $("dl").style.display = info && info.xlsx ? "" : "none";
  $("past").style.display = d === LATEST ? "none" : "block";
  $("past").innerHTML = d === LATEST ? "" : `${dLabel(d)}${D.time ? " " + D.time : ""}에 수집한 지난 기록을 보고 있어요. 원문 링크는 이미 사라졌을 수 있지만, 아래 내용은 수집 당시 그대로예요.<button id="toLatest">최신으로</button>`;
  if (d !== LATEST) $("toLatest").onclick = () => loadDate(LATEST);
  S.brand = S.store = S.sub = ""; render();
}
window.__latest = D;
$("datePick").onchange = e => loadDate(e.target.value);

/* ── 지금 수집: 열쇠(토큰)는 이 브라우저에만 저장. 페이지 안에는 들어 있지 않음 ── */
const REPO = "Heenbini/outlet-event-collector", WF = "collect.yml", TK = "oec_token";
const store = { get: () => { try { return localStorage.getItem(TK) || ""; } catch (e) { return ""; } },
                set: v => { try { localStorage.setItem(TK, v); } catch (e) {} },
                del: () => { try { localStorage.removeItem(TK); } catch (e) {} } };
const gh = (path, opt = {}) => fetch(`https://api.github.com/repos/${REPO}${path}`, { ...opt,
  headers: { "Accept": "application/vnd.github+json", "Authorization": `Bearer ${store.get()}`, ...(opt.headers || {}) } });
const box = html => { $("runbox").style.display = html ? "block" : "none"; $("runbox").innerHTML = html; };
let polling = null;

function askToken(msg = "") {
  box(`<b>지금 수집 설정</b> (이 기기에서 처음 한 번만)<br>
    <span class="muted">${msg || "GitHub에서 만든 열쇠(토큰)를 붙여넣어 주세요. 열쇠는 이 브라우저에만 저장되고 다른 사람에게는 보이지 않아요."}</span>
    <input id="tkIn" type="password" placeholder="github_pat_ 로 시작하는 열쇠" autocomplete="off">
    <div class="btns"><button class="main" id="tkSave">저장하고 수집 시작</button><button id="tkCancel">닫기</button></div>`);
  $("tkSave").onclick = () => { const v = $("tkIn").value.trim(); if (!v) return; store.set(v); startRun(); };
  $("tkCancel").onclick = () => box("");
}

async function latestRun() {
  const r = await gh(`/actions/workflows/${WF}/runs?per_page=1`);
  if (!r.ok) return null;
  return (await r.json()).workflow_runs[0] || null;
}

async function startRun() {
  if (!store.get()) return askToken();
  $("runBtn").disabled = true;
  box("수집을 요청하는 중…");
  const cur = await latestRun().catch(() => null);
  if (cur && cur.status !== "completed") { box("이미 수집이 진행 중이에요. 끝날 때까지 기다릴게요."); return watch(cur.id); }
  const r = await gh(`/actions/workflows/${WF}/dispatches`, { method: "POST", body: JSON.stringify({ ref: "main" }) }).catch(() => null);
  if (!r || !r.ok) {
    $("runBtn").disabled = false;
    return askToken(r ? "열쇠가 맞지 않거나 기한이 지났어요. 새 열쇠를 붙여넣어 주세요." : "GitHub에 연결하지 못했어요. 인터넷 연결을 확인해 주세요.");
  }
  box("수집을 시작했어요. 보통 7분쯤 걸려요. 이 창을 닫아도 수집은 계속돼요.");
  setTimeout(async () => { const run = await latestRun().catch(() => null); watch(run && run.id); }, 6000);
}

function watch(id) {
  const started = Date.now();
  clearInterval(polling);
  polling = setInterval(async () => {
    const run = id ? await gh(`/actions/runs/${id}`).then(r => r.json()).catch(() => null) : await latestRun().catch(() => null);
    const min = Math.floor((Date.now() - started) / 60000);
    if (!run || !run.status) return;
    if (run.status !== "completed") return box(`수집 중… (${min}분 지남, 보통 7분)`);
    clearInterval(polling);
    $("runBtn").disabled = false;
    if (run.conclusion === "success") {
      box(`수집이 끝났어요. 웹페이지에 반영되는 데 1~2분 더 걸려요.<div class="btns" style="margin-top:8px"><button class="main" onclick="location.reload()">새로고침</button></div>`);
    } else {
      box(`수집이 실패했어요 (${esc(run.conclusion)}). <a href="${esc(run.html_url)}" target="_blank" rel="noopener">GitHub에서 원인 보기</a>`);
    }
  }, 20000);
}

$("runBtn").onclick = startRun;
$("runBtn").oncontextmenu = e => { e.preventDefault(); if (confirm("이 기기에 저장된 열쇠를 지울까요?")) { store.del(); box(""); } };
const S = { tab:"사은", brand:"", store:"", sub:"", q:"", onlyNew:false, from:"", to:"", range:"" };
const iso = d => new Date(d.getTime() - d.getTimezoneOffset() * 60000).toISOString().slice(0, 10);
const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
function presetRange(k) {
  const t = new Date(); t.setHours(0, 0, 0, 0); const dow = t.getDay();
  if (k === "today") return [iso(t), iso(t)];
  if (k === "weekend") { const sat = addDays(t, (6 - dow + 7) % 7); return [iso(dow === 0 ? t : sat), iso(dow === 0 ? t : addDays(sat, 1))]; }
  if (k === "thisweek") return [iso(t), iso(addDays(t, (7 - dow) % 7))];
  if (k === "nextweek") { const mon = addDays(t, ((8 - dow) % 7) || 7); return [iso(mon), iso(addDays(mon, 6))]; }
  return ["", ""];
}
const inRange = r => (!S.from || !r.ed || r.ed >= S.from) && (!S.to || !r.sd || r.sd <= S.to);

const inTab = r => r.k === S.tab;
const pass = (r, skip) => inTab(r)
  && (skip === "brand" || !S.brand || r.b === S.brand)
  && (skip === "store" || !S.store || r.sl.includes(S.store) || (r.s === "전점" && r.b === S.brand))
  && (skip === "sub" || !S.sub || (S.sub === "공통" ? r.c >= 3 : r.t === S.sub))
  && (!S.onlyNew || r.n) && inRange(r)
  && (!S.q || (r.title + " " + r.d + " " + r.s).toLowerCase().includes(S.q));
const n = f => D.rows.filter(f).length;

function chips(el, items, cur, key, cls = "") {
  $(el).innerHTML = items.map(([v, txt, c, bc, fg]) =>
    `<button class="chip ${cls} ${cur === v ? "on" : ""}" data-v="${esc(v)}" style="--bc:${bc || "#191f28"};--fg:${fg || "#fff"}">${esc(txt)}${c !== null ? `<span class="c">${c}</span>` : ""}</button>`).join("");
  $(el).onclick = e => { const b = e.target.closest("button"); if (!b) return; S[key] = b.dataset.v; if (key === "brand") S.store = ""; render(); };
}

function render() {
  $("tabs").innerHTML = [["사은","사은행사"],["행사","행사"]].map(([k, t]) =>
    `<button data-k="${k}" class="${S.tab === k ? "on" : ""}">${t}<span class="n">${n(r => r.k === k)}</span></button>`).join("");
  $("tabs").onclick = e => { const b = e.target.closest("button"); if (!b) return; S.tab = b.dataset.k; S.sub = ""; render(); };

  chips("brands", [["", "전체", n(r => pass(r, "brand")), null],
    ...D.brands.map(b => [b.key, b.label, n(r => r.b === b.key && pass(r, "brand")), b.color, b.fg])], S.brand, "brand", "brand");

  if (S.brand) {
    const stores = D.brands.find(b => b.key === S.brand).stores;
    chips("stores", [["", "전 점포", null, null], ...stores.map(s => [s, s, null, null])], S.store, "store", "small");
  } else $("stores").innerHTML = "";

  const subs = S.tab === "사은" ? ["사은", "카드혜택", "안내"] : ["공통", "대형행사", "팝업", "시즌오프", "아우터·방한", "할인·특가", "F&B", "체험·이벤트", "기타"];
  chips("subs", [["", "전체 분류", null, null], ...subs.map(s => [s, s === "공통" ? "여러 점포 공통" : s, n(r => pass(r, "sub") && (s === "공통" ? r.c >= 3 : r.t === s)), null])
    .filter(x => x[2] > 0 || S.sub === x[0])], S.sub, "sub", "small");

  const presets = [["", "전체 기간"], ["today", "오늘 진행 중"], ["thisweek", "이번 주"], ["weekend", "이번 주말"], ["nextweek", "다음 주"]];
  $("dates").innerHTML = '<span class="lbl">기간</span>' + presets.map(([k, t]) => `<button class="chip small ${S.range === k ? "on" : ""}" data-r="${k}">${t}</button>`).join("")
    + `<input type="date" id="from" value="${S.from}"><span class="lbl">~</span><input type="date" id="to" value="${S.to}">`;
  $("dates").querySelectorAll("button").forEach(b => b.onclick = () => { S.range = b.dataset.r; [S.from, S.to] = presetRange(S.range); render(); });
  $("from").onchange = e => { S.from = e.target.value; S.range = "custom"; render(); };
  $("to").onchange = e => { S.to = e.target.value; S.range = "custom"; render(); };

  const rows = D.rows.filter(r => pass(r));
  $("count").textContent = `${rows.length}건`;
  $("list").innerHTML = rows.map(r => {
    const bc = color[r.b];
    const pts = (r.pts || "").split(" / ").filter(Boolean);
    return `<div class="card" style="--bc:${bc}">
      <div class="meta">${r.n ? '<span class="badge new">NEW</span>' : ""}<span class="badge b">${esc(label[r.b])}</span><span>${esc(r.s)}</span><span class="badge">${esc(r.t)}</span></div>
      <div class="title">${esc(r.title)}</div>
      <div class="period">${esc(r.p)}${r.pl ? " · " + esc(r.pl) : ""}</div>
      ${pts.length ? `<ul class="points">${pts.map(p => `<li>${esc(p)}</li>`).join("")}</ul>` : ""}
      ${r.d && r.d !== "상세 내용은 이미지로 게시됨" ? `<details><summary>상세 내용</summary>${esc(r.d)}</details>` : (r.d ? `<div class="period">상세는 이미지로 게시됨 · 원문에서 확인</div>` : "")}
      ${r.l ? `<a class="go" href="${esc(r.l)}" target="_blank" rel="noopener">원문 ›</a>` : ""}
    </div>`;
  }).join("") || `<div class="empty">조건에 맞는 행사가 없어요.</div>`;
}
$("q").addEventListener("input", e => { S.q = e.target.value.trim().toLowerCase(); render(); });
$("onlyNew").addEventListener("change", e => { S.onlyNew = e.target.checked; render(); });
render();
</script>
</body>
</html>
"""


PREMIUM = {"김포점", "송도점", "대전점", "SPACE1"}


def normalize(r):
    """예전 기록의 유통사 이름을 지금 이름으로 맞춘다."""
    b = r["유통사"]
    if b == "현대아울렛":
        r["유통사"] = "현대프리미엄아울렛" if r["점포"] in PREMIUM else "현대시티아울렛"
    elif b == "신세계아울렛":
        r["유통사"] = "신세계사이먼"
    elif b == "롯데아울렛":
        r["유통사"] = "롯데프리미엄아울렛"
    return r


def key(r):
    return (r["유통사"][:2], r["점포"], r["구분"], r["행사명"])


def build_payload(data, prev):
    """한 번의 수집 결과를 웹페이지용 데이터로 만든다. prev(직전 수집)에 없던 행사는 NEW."""
    events = [normalize(dict(r)) for r in data["행사"]]
    old_keys = {key(normalize(dict(r))) for r in prev["행사"]} if prev else set()
    new_keys = {key(r) for r in events if old_keys and key(r) not in old_keys}

    rows, stores = [], {b[0]: [] for b in BRAND_INFO}
    for r in events:
        if r["점포"] != "전점" and r["점포"] not in stores.setdefault(r["유통사"], []):
            stores[r["유통사"]].append(r["점포"])
    for r in merge(events):
        is_new = any((r["유통사"][:2], s, r["구분"], r["행사명"]) in new_keys for s in r["점포목록"])
        sa = r["구분"] == "사은"
        sd, ed = parse_period(r["기간"], data["수집일"])
        rows.append({"sd": sd, "ed": ed, "b": r["유통사"], "s": r["점포"], "sl": r["점포목록"], "c": r["점포수"], "k": r["구분"],
                     "title": r["행사명"], "p": r["기간"], "pl": r["장소"] if not sa else "",
                     "d": r["상세"], "pts": key_points(r["상세"]) if sa else (event_points(r["상세"]) or key_points(r["상세"])),
                     "l": r["링크"], "t": sa_kind(r["행사명"]) if sa else tag(r["행사명"]), "n": is_new})
    brands = [{"key": k, "label": lb, "color": c, "fg": fg, "stores": stores.get(k, [])} for k, lb, c, fg in BRAND_INFO]
    return {"date": data["수집일"], "time": data.get("수집시각", ""), "brands": brands, "rows": rows, "new": len(new_keys)}


if __name__ == "__main__":
    # 날짜별 기록(output/history)을 모두 읽어 날짜마다 웹용 데이터를 만든다
    history = {}
    if os.path.isdir("output/history"):
        for name in sorted(os.listdir("output/history")):
            if name.endswith(".json"):
                with open(f"output/history/{name}", encoding="utf-8") as f:
                    history[name[:-5]] = json.load(f)
    with open("output/events.json", encoding="utf-8") as f:
        latest = json.load(f)
    history[latest["수집일"]] = latest

    os.makedirs("docs/data", exist_ok=True)
    os.makedirs("docs/xlsx", exist_ok=True)
    dates, prev, payloads = [], None, {}
    for d in sorted(history):
        payloads[d] = build_payload(history[d], prev)
        prev = history[d]
        with open(f"docs/data/{d}.json", "w", encoding="utf-8") as f:
            json.dump(payloads[d], f, ensure_ascii=False)
        xlsx = f"reports/아울렛행사_{d}.xlsx"
        has_xlsx = os.path.exists(xlsx)
        if has_xlsx:
            shutil.copy(xlsx, f"docs/xlsx/{d}.xlsx")
        dates.append({"date": d, "time": history[d].get("수집시각", ""), "xlsx": has_xlsx})
    dates.reverse()  # 최신이 위로

    cur = payloads[latest["수집일"]]
    payload = json.dumps(dict(cur, dates=dates), ensure_ascii=False).replace("</", "<\\/")
    html = TEMPLATE.replace("__DATA__", payload).replace("__DATE__", (cur["date"] + " " + cur["time"]).strip())
    with open("docs/index.html", "w", encoding="utf-8") as f:
        f.write(html)
    if os.path.exists(f"docs/xlsx/{cur['date']}.xlsx"):
        shutil.copy(f"docs/xlsx/{cur['date']}.xlsx", "docs/latest.xlsx")
    print("페이지 저장: docs/index.html", f"(기록 {len(dates)}회, 최신 NEW {cur['new']}건)")
