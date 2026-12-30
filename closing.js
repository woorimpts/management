"use strict";
/*  결산·주총 일정 (재무팀 전용 화면)
 *  - 업무 달력과 완전히 분리: 상단 「📊 결산·주총 일정」 버튼을 눌렀을 때만 보임
 *  - Firestore items : { kind: "note", months: ["closing"], iv, ct, at }  (내용은 사이트 비밀번호로 암호화)
 *    · 보안 규칙이 허용하는 kind 를 빌려 쓰고, months 가 "closing" 이라 업무 달력(달별 조회)에는 절대 섞이지 않음
 *    · 암호화된 내용 안의 cl: 1 로 결산 일정임을 구분
 *    내용 = { cl: 1, owner(담당자), title, start, end, dateNote, cat, org, memo, detail, ms, ord, sheet, src, by, done, doneBy, doneAt }
 *  - app.js 의 전역(db, S, seal, readDocs, esc, $, $$, openModal …)을 그대로 사용 (index.html 에서 app.js 보다 먼저 로드)
 */

const CL_CATS = ["결산", "감사", "세무", "이사회", "공시", "주총", "배당"];
const CL_KEY = new Set(["공시", "이사회", "주총"]); // 달력에서 진하게
// app.js 보다 먼저 읽히므로 app.js 값(store, TODAY)은 wireClosing()에서 채움
const CL = { items: [], loaded: false, view: "list", month: "", sel: "", cats: new Set(), undone: false, lateOnly: false, picked: new Set(), lastPick: "", q: "" }; // picked = 목록에서 선택한 일정 id, q = 검색어

// ───────── 저장 ─────────
function subscribeClosing() {
  db.collection("items").where("months", "array-contains", "closing").onSnapshot(async (snap) => {
    CL.items = (await readDocs(snap.docs)).filter((x) => x.cl === 1)
      .sort((a, b) => (a.ord ?? 1e9) - (b.ord ?? 1e9) || (a.start || "9").localeCompare(b.start || "9"));
    CL.loaded = true;
    if (S.mode === "closing") render();
  }, (e) => { console.error(e); CL.loaded = true; if (S.mode === "closing") render(); });
}
async function clPayload(data) {
  const { id: _i, kind: _k, months: _m, ...plain } = data;
  const { iv, ct } = await seal({ ...plain, cl: 1 });
  return { kind: "note", months: ["closing"], iv, ct, at: serverTime() };
}
async function clSave(data, id) {
  const p = await clPayload(data);
  if (id) await db.collection("items").doc(id).set(p); else await db.collection("items").add(p);
}

// ───────── 날짜·상태 도우미 ─────────
const clDays = (a, b) => Math.round((new Date(b + "T00:00") - new Date(a + "T00:00")) / 864e5);
const clPer = (e) => (!e.start ? e.dateNote || "미정" : period(e.start, e.end));
const clLate = (e) => !e.done && e.start && (e.end || e.start) < TODAY;
const clHit = (e) => !CL.q || [e.title, e.owner, e.org, e.memo, e.detail, e.cat, e.dateNote].some((v) => v && String(v).toLowerCase().includes(CL.q.toLowerCase()));
const clVis = (e) => (!CL.cats.size || CL.cats.has(e.cat)) && !(CL.undone && e.done) && !(CL.lateOnly && !clLate(e)) && clHit(e);
function clHl(v) { // 검색어 노란 표시
  v = String(v ?? ""); const q = CL.q.toLowerCase(); if (!q) return esc(v);
  const lo = v.toLowerCase(); let out = "", i = 0, j;
  while ((j = lo.indexOf(q, i)) >= 0) { out += esc(v.slice(i, j)) + `<mark>${esc(v.slice(j, j + q.length))}</mark>`; i = j + q.length; }
  return out + esc(v.slice(i));
}
const clOnDay = (d) => CL.items.filter((e) => e.start && e.start <= d && d <= (e.end || e.start) && clVis(e));
const clMonths = () => [...new Set(CL.items.filter((e) => e.start).map((e) => e.start.slice(0, 7)))].sort();
const clColor = (c) => `var(--cl-${CL_CATS.includes(c) ? CL_CATS.indexOf(c) : 0})`;
function clBadge(e) {
  if (e.done) return `<span class="ok">✓ 완료${e.doneBy ? " · " + esc(e.doneBy) : ""}</span>`;
  if (!e.start) return "";
  if ((e.end || e.start) < TODAY) return `<span class="late">기한 지남 ${clDays(e.end || e.start, TODAY)}일</span>`;
  const n = clDays(TODAY, e.start);
  if (n <= 0) return '<span class="late">오늘 · 진행 중</span>';
  return n <= 7 ? `<span class="soon">D-${n}</span>` : `<span>D-${n}</span>`;
}

// ───────── 화면 ─────────
function renderClosing() {
  const root = $("#closingView");
  const months = clMonths();
  if (!CL.month || !months.includes(CL.month)) {
    const now = TODAY.slice(0, 7);
    CL.month = months.includes(now) ? now : months.find((m) => m > now) || months[months.length - 1] || now;
    if (!CL.sel.startsWith(CL.month)) CL.sel = CL.month === now ? TODAY : CL.month + "-01";
  }
  const all = CL.items, done = all.filter((e) => e.done).length, late = all.filter(clLate).length;
  const week = all.filter((e) => !e.done && e.start && e.start >= TODAY && clDays(TODAY, e.start) <= 7).length;
  const agm = all.find((e) => e.ms === "정기주주총회" && e.start);
  const sheet = (all.find((e) => e.sheet) || {}).sheet || "결산 및 정기주주총회 일정";
  const ms = all.filter((e) => e.ms && e.start).sort((a, b) => a.start.localeCompare(b.start));
  const nextMs = ms.find((e) => !e.done && e.start >= TODAY);

  const head = `<div class="cl-bar">
      <button class="btn closing-btn on" data-cl-toggle title="다시 누르면 업무 달력으로 돌아갑니다">📊 결산·주총 일정 <span class="x">✕</span></button>
      <button class="btn primary" data-cl-add>+ 결산 일정 추가</button>
      <button class="btn" data-cl-upload>📤 결산 엑셀 업로드</button>
      <button class="btn" data-cl-download title="지금 목록에 보이는 일정을 엑셀 양식 그대로 내려받기">📥 결산 엑셀 다운로드</button>
      <div class="search-box cl-search ${CL.q ? "has" : ""}"><span class="s-ic" aria-hidden="true">🔍</span><input id="clSearch" type="search" value="${esc(CL.q)}" placeholder="결산 일정 검색 (내용·담당자·기관·비고)" autocomplete="off" aria-label="결산 일정 검색"><button class="s-x" type="button" data-cl-qclear aria-label="검색 지우기">✕</button></div>
        <label class="switch"><input type="checkbox" data-cl-undone ${CL.undone ? "checked" : ""}><span>미완료만 보기</span></label>
      <div class="cl-pills">
        ${agm ? `<span class="pill agm" title="${esc(agm.title)}">주총 ${agm.start >= TODAY ? "D-" + clDays(TODAY, agm.start) : "완료"} <small>${mdw(agm.start)}</small></span>` : ""}
        <span class="pill">완료 <b>${done}</b>/${all.length}<i class="pbar"><i style="width:${all.length ? (done / all.length) * 100 : 0}%"></i></i></span>
        ${late || CL.lateOnly ? `<button class="pill warn ${CL.lateOnly ? "on" : ""}" data-cl-late title="누르면 기한 지난 미완료 일정만 보기 / 다시 누르면 전체">기한 지남 <b>${late}</b>${CL.lateOnly ? " ✕" : ""}</button>` : ""}
        <span class="pill">7일 내 <b>${week}</b></span>
      </div>
      <div class="seg cl-seg"><button data-cl-view="list" class="${CL.view === "list" ? "on" : ""}">목록</button><button data-cl-view="cal" class="${CL.view === "cal" ? "on" : ""}">달력</button></div>
    </div>
    ${CL.q ? `<div class="cl-qinfo">🔍 ‘${esc(CL.q)}’ 검색 결과 <b>${all.filter(clVis).length}건</b> <small>(전체 기간)</small></div>` : ""}`;

  if (!CL.loaded) { root.innerHTML = head + '<div class="empty big">불러오는 중…</div>'; return; }
  if (!all.length) {
    root.innerHTML = head + `<section class="group"><div class="empty big">아직 등록된 결산 일정이 없습니다.<br><b>📤 결산 엑셀 업로드</b>로 「결산 및 주총일정」 엑셀을 올리거나 <b>+ 결산 일정 추가</b>로 시작하세요.</div></section>`;
    return;
  }
  const ae = document.activeElement, keep = ae && ae.id === "clSearch" ? [ae.selectionStart, ae.selectionEnd] : null;
  root.innerHTML = head + (CL.view === "list" ? clList() : clCalendar());
  if (keep) { const si = $("#clSearch"); si.focus(); si.setSelectionRange(keep[0], keep[1]); }
}

function clCalendar() {
  const months = clMonths();
  const pills = months.map((m) => {
    const n = CL.items.filter((e) => e.start && e.start.slice(0, 7) === m).length;
    const late = CL.items.some((e) => clLate(e) && e.start.slice(0, 7) === m);
    return `<button class="mp ${m === CL.month ? "on" : ""} ${late ? "late" : ""}" data-cl-month="${m}">${m.slice(2, 4)}년 ${+m.slice(5)}월<em>${n}</em></button>`;
  }).join("");
  const [y, mo] = CL.month.split("-").map(Number);
  const first = new Date(y, mo - 1, 1), cells = Math.ceil((first.getDay() + new Date(y, mo, 0).getDate()) / 7) * 7;
  let grid = WEEK.map((w) => `<div class="h">${w}</div>`).join("");
  for (let i = 0; i < cells; i++) {
    const d = new Date(y, mo - 1, 1 - first.getDay() + i), ds = iso(d);
    if (d.getMonth() !== mo - 1) { grid += `<div class="ccell out"><span class="dn">${d.getDate()}</span></div>`; continue; }
    const ev = clOnDay(ds).sort((a, b) => CL_KEY.has(b.cat) - CL_KEY.has(a.cat));
    const dn = ev.filter((e) => e.done).length;
    grid += `<div class="ccell ${ds === TODAY ? "today" : ""} ${ds === CL.sel ? "sel" : ""} ${d.getDay() === 0 ? "sun" : d.getDay() === 6 ? "sat" : ""} ${HOLIDAYS[ds] ? "holi" : ""}" data-cl-day="${ds}">
      <div class="dh"><span class="dn">${d.getDate()}</span>${holiTag(ds)}${ev.length ? `<span class="cnt ${ev.some(clLate) ? "late" : dn === ev.length ? "all" : ""}">${dn}/${ev.length}</span>` : ""}</div>
      ${ev.slice(0, 4).map((e) => `<div class="ev ${e.done ? "done" : ""} ${clLate(e) ? "late" : ""} ${CL_KEY.has(e.cat) ? "key" : ""}" style="--c:${clColor(e.cat)}" title="${esc(e.cat + " · " + e.title)}">${e.start !== ds ? "↳ " : ""}${esc(e.title)}</div>`).join("")}
      ${ev.length > 4 ? `<div class="more">+${ev.length - 4}건 더보기</div>` : ""}</div>`;
  }
  const und = CL.items.filter((e) => !e.start && clVis(e));
  return `<div class="layout cl-layout">
    <section class="cal">
      <div class="cl-months">${pills}</div>
      <div class="cl-grid">${grid}</div>
      ${und.length ? `<div class="cl-undated"><b>일정 미정 ${und.length}건</b>${und.map((e) => `<button data-cl-edit="${esc(e.id)}" title="${esc([e.dateNote, e.memo].filter(Boolean).join(" · "))}">${esc(e.title)}</button>`).join("")}</div>` : ""}
    </section>
    <aside class="side-card cl-side">${clSide()}</aside></div>`;
}

function clCard(e) {
  return `<div class="task cl-card ${e.done ? "done" : ""} ${clLate(e) ? "urgent" : ""}" style="--c:${clColor(e.cat)}">
    <button class="edit-btn" data-cl-edit="${esc(e.id)}" title="수정/삭제" aria-label="수정">✎</button>
    <label class="task-row"><input type="checkbox" data-cl-check="${esc(e.id)}" ${e.done ? "checked" : ""}>
      <div><div class="task-title">${clHl(e.title)}</div>
      <div class="meta"><span class="dept">${esc(e.cat)}</span><span>📅 ${clPer(e)}</span>${e.owner ? `<span>👤 ${clHl(e.owner)}</span>` : ""}${e.org ? `<span>🏢 ${clHl(e.org)}</span>` : ""}${clBadge(e)}</div>
      ${e.memo ? `<div class="meta"><span class="memo">비고: ${clHl(e.memo)}</span></div>` : ""}</div></label>
    ${e.detail ? `<div class="cl-detail">${clHl(e.detail)}</div>` : ""}</div>`;
}
function clSide() {
  const d = CL.sel, ev = clOnDay(d);
  const next = CL.items.filter((e) => !e.done && e.start && e.start > d && clVis(e)).sort((a, b) => a.start.localeCompare(b.start)).slice(0, 4);
  const [, m, day] = d.split("-");
  return `<div class="panel-head"><div><h2>${+m}월 ${+day}일 (${WEEK[dow(d)]})${d === TODAY ? " · 오늘" : ""}</h2>
      <p>${ev.length ? `결산 일정 ${ev.length}건 · 완료 ${ev.filter((e) => e.done).length}건` : "이 날 결산 일정 없음"}</p></div>
      <div class="panel-actions"><button class="small-btn" data-cl-add="${d}">+ 일정</button></div></div>
    <div class="panel-body">${ev.length ? ev.map(clCard).join("") : '<div class="empty">이 날 결산 일정이 없습니다.</div>'}
      ${next.length ? `<div class="sec-title">다음 일정</div>${next.map(clCard).join("")}` : ""}</div>`;
}

const clNames = () => [...new Set([...people().map((p) => p.name), ...CL.items.map((e) => e.owner)].filter(Boolean))].sort((a, b) => a.localeCompare(b, "ko"));
const clNameList = (id) => `<datalist id="${id}">${clNames().map((x) => `<option value="${esc(x)}">`).join("")}</datalist>`;
// 목록 = 올린 엑셀과 같은 모양 (연·월·같은 날짜 칸 합치기, 엑셀 열 순서). 사이트용 칸: 선택 · 담당자 · 수정
const clYM = (e) => e.month || (e.start ? e.start.slice(0, 7) : "");
const clDD = (s) => `${+s.slice(8)}일(${WEEK[dow(s)]})`;
function clDateText(e) {
  if (!e.start) return e.dateNote || "미정";
  if (!e.end || e.end === e.start) return clDD(e.start);
  return `${clDD(e.start)}\n~\n${e.end.slice(0, 7) === e.start.slice(0, 7) ? clDD(e.end) : mdw(e.end)}`;
}
// 엑셀 행 순서 유지 + 직접 추가한 일정은 같은 달의 날짜 위치에 끼워 넣기
function clSheetOrder(list) {
  const base = list.filter((e) => e.src === "excel").sort((a, b) => (a.ord ?? 0) - (b.ord ?? 0));
  const extra = list.filter((e) => e.src !== "excel").sort((a, b) => clYM(a).localeCompare(clYM(b)) || (a.start || "9").localeCompare(b.start || "9"));
  for (const e of extra) {
    const ym = clYM(e);
    let at = -1;
    base.forEach((x, k) => { const xm = clYM(x); if (xm < ym || (xm === ym && (!e.start || (x.start && x.start <= e.start)))) at = k; });
    base.splice(at + 1, 0, e);
  }
  return base;
}
const clDetailHtml = (v) => String(v || "").split("\n").map((l) => (/^\*\s*기한/.test(l.trim()) ? `<span class="dl">${clHl(l)}</span>` : clHl(l))).join("\n");
function clList() {
  const rows = clSheetOrder(CL.items.filter(clVis));
  const ids = new Set(CL.items.map((e) => e.id));
  [...CL.picked].forEach((id) => { if (!ids.has(id)) CL.picked.delete(id); }); // 지워진 일정은 선택에서 뺌
  const n = CL.picked.size, allOn = rows.length > 0 && rows.every((e) => CL.picked.has(e.id));
  const bar = `<div class="cl-bulk ${n ? "on" : ""}">${n ? `<b>${n}건 선택</b>
      <input id="clOwner" list="clOwnerList" placeholder="담당자 이름" maxlength="30" autocomplete="off">${clNameList("clOwnerList")}
      <button class="btn primary" data-cl-assign>담당자 지정</button>
      <button class="btn" data-cl-unassign>담당자 지우기</button>
      <button class="btn" data-cl-unpick>선택 해제</button>`
    : `<span class="muted">맨 왼쪽 <b>선택</b> 칸에서 여러 일정을 고르면 담당자를 한 번에 지정할 수 있습니다. (Shift+클릭: 범위 선택) · 수정은 ✎ 또는 줄을 더블클릭</span>`}</div>`;
  const sheet = (CL.items.find((e) => e.sheet) || {}).sheet || "결산 및 정기주주총회 일정";
  const ymOf = clYM, dk = (e) => clYM(e) + "|" + clDateText(e);
  const span = (k, key) => { let m = k; while (m < rows.length && key(rows[m]) === key(rows[k])) m++; return m - k; };
  let h = "";
  rows.forEach((e, k) => {
    const firstYM = k === 0 || ymOf(rows[k - 1]) !== ymOf(e), firstD = k === 0 || dk(rows[k - 1]) !== dk(e);
    const ym = ymOf(e), today = e.start && e.start <= TODAY && TODAY <= (e.end || e.start);
    h += `<tr class="${e.done ? "done" : ""} ${clLate(e) ? "late" : ""} ${e.start && agmDate() === e.start ? "agm" : ""} ${today ? "today" : ""} ${CL.picked.has(e.id) ? "picked" : ""}" data-cl-row="${esc(e.id)}">
      <td class="pk ex"><input type="checkbox" data-cl-pick="${esc(e.id)}" ${CL.picked.has(e.id) ? "checked" : ""} aria-label="선택"></td>
      ${firstYM ? `<td class="y" rowspan="${span(k, ymOf)}">${ym ? ym.slice(0, 4) + "년" : ""}</td><td class="m" rowspan="${span(k, ymOf)}">${ym ? +ym.slice(5) + "월" : "미정"}</td>` : ""}
      ${firstD ? `<td class="d" rowspan="${span(k, dk)}">${esc(clDateText(e))}</td>` : ""}
      <td class="t">${clHl(e.title)}</td><td class="org">${clHl(e.org)}</td><td class="memo">${clHl(e.memo)}</td><td class="g">${clDetailHtml(e.detail)}</td>
      <td class="ok"><input type="checkbox" data-cl-check="${esc(e.id)}" ${e.done ? "checked" : ""} aria-label="완료">${e.done ? '<span class="okt">ok</span>' : ""}${e.done && e.doneBy ? `<small>${esc(e.doneBy)}</small>` : ""}</td>
      <td class="ow ex">${e.owner ? clHl(e.owner) : '<span class="none">-</span>'}</td>
      <td class="ed ex"><button class="edit-btn" data-cl-edit="${esc(e.id)}" title="수정/삭제" aria-label="수정">✎</button></td></tr>`;
  });
  const W = clColW(), rz = rzHandle;
  return bar + `<div class="cl-sheet"><div class="cl-sheet-head"><h3>${esc(sheet)}</h3><button class="small-btn" data-cl-wreset="clColW" title="조절한 열 너비를 처음대로">↔ 열 너비 초기화</button></div>
    <div class="cl-sheet-scroll"><table class="cl-xl" data-wkey="clColW" style="width:${CL_COLS.reduce((n, [k]) => n + W[k], 0)}px">
    <colgroup>${CL_COLS.map(([k]) => `<col data-col="${k}" style="width:${W[k]}px">`).join("")}</colgroup><thead><tr>
      <th class="pk ex"><input type="checkbox" data-cl-pickall ${allOn ? "checked" : ""} title="보이는 일정 모두 선택" aria-label="모두 선택"></th>
      <th colspan="3">일&nbsp;&nbsp;&nbsp;&nbsp;자${rz("d")}</th><th>내&nbsp;&nbsp;&nbsp;&nbsp;용${rz("t")}</th><th>관련기관${rz("org")}</th><th>비&nbsp;&nbsp;고${rz("memo")}</th><th>기타 유의사항${rz("g")}</th><th>완료여부${rz("ok")}</th><th class="ex">담당자${rz("ow")}</th><th class="ex"></th></tr></thead>
    <tbody>${h || `<tr><td colspan="11" class="empty">해당하는 일정이 없습니다.</td></tr>`}</tbody></table></div>
    <div class="cl-foot">* 일정 미정의 경우 확정시 수정 반영합니다.</div></div>`;
}
// 목록 열 너비 (끌어서 조절, 이 기기에 기억)
const CL_COLS = [["pk", 34], ["y", 54], ["m", 42], ["d", 86], ["t", 300], ["org", 130], ["memo", 120], ["g", 400], ["ok", 70], ["ow", 80], ["ed", 36]];
// 표 열 너비 (끌어서 조절, 표마다 이 기기에 기억) — 결산 목록·업무 목록 공용
// 표: <table data-wkey="저장키">, <col data-col="열">, 머리칸 안 <span class="rz" data-cl-rz="열">
const COL_DEFS = { clColW: CL_COLS };
function colW(key) {
  let saved = {}; try { saved = JSON.parse(store(key) || "{}"); } catch (e) { saved = {}; }
  return Object.fromEntries(COL_DEFS[key].map(([k, w]) => [k, +saved[k] > 0 ? +saved[k] : w]));
}
const clColW = () => colW("clColW");
const rzHandle = (k) => `<span class="rz" data-cl-rz="${k}" title="끌어서 열 너비 조절 · 더블클릭하면 기본 너비"></span>`;
function wireColResize() {
  let drag = null;
  document.addEventListener("mousedown", (ev) => {
    const h = ev.target.closest("[data-cl-rz]"); if (!h) return;
    ev.preventDefault();
    const table = h.closest("table"), key = table.dataset.wkey, k = h.dataset.clRz, col = table.querySelector(`col[data-col="${k}"]`);
    drag = { key, k, col, table, x: ev.clientX, w: col.getBoundingClientRect().width || colW(key)[k], tw: table.getBoundingClientRect().width };
    document.body.classList.add("col-resizing");
  });
  document.addEventListener("mousemove", (ev) => {
    if (!drag) return;
    const w = Math.max(30, Math.round(drag.w + ev.clientX - drag.x));
    drag.col.style.width = w + "px"; drag.table.style.width = drag.tw + (w - drag.w) + "px"; drag.now = w;
  });
  document.addEventListener("mouseup", () => {
    if (!drag) return;
    if (drag.now) { const W = colW(drag.key); W[drag.k] = drag.now; store(drag.key, JSON.stringify(W)); }
    drag = null; document.body.classList.remove("col-resizing");
  });
  document.addEventListener("dblclick", (ev) => {
    const h = ev.target.closest("[data-cl-rz]"); if (!h) return;
    const key = h.closest("table").dataset.wkey, W = colW(key);
    W[h.dataset.clRz] = COL_DEFS[key].find(([k]) => k === h.dataset.clRz)[1]; store(key, JSON.stringify(W)); render();
  });
  document.addEventListener("click", (ev) => {
    const b = ev.target.closest("[data-cl-wreset]"); if (!b) return;
    store(b.dataset.clWreset || "clColW", null); render();
  });
}
const agmDate = () => { const a = CL.items.find((e) => e.ms === "정기주주총회" && e.start); return a ? a.start : ""; };

// ───────── 입력 창 ─────────
function clForm(item, date) {
  if (!requireName()) return;
  const e = item || { title: "", start: date || "", end: "", dateNote: "", cat: "결산", org: "", memo: "", detail: "" };
  openModal(`<form class="form" id="clForm">
    <h2>${item ? "결산 일정 수정" : "결산 일정 추가"}</h2>
    <label>내용 *<textarea name="title" rows="2" required maxlength="300">${esc(e.title)}</textarea></label>
    <div class="row2">
      <label>날짜(시작) <small>(비우면 일정 미정)</small><input type="date" name="start" value="${esc(e.start || "")}"></label>
      <label>종료일 <small>(하루면 비워두기)</small><input type="date" name="end" value="${esc(e.end && e.end !== e.start ? e.end : "")}"></label>
    </div>
    <div class="row2">
      <label>구분<select name="cat">${CL_CATS.map((c) => `<option ${c === e.cat ? "selected" : ""}>${c}</option>`).join("")}</select></label>
      <label>관련기관<input name="org" value="${esc(e.org || "")}" maxlength="60"></label>
    </div>
    <div class="row2">
      <label>담당자<input name="owner" list="clOwnerList2" value="${esc(e.owner || "")}" maxlength="30" autocomplete="off">${clNameList("clOwnerList2")}</label>
      <label>비고<input name="memo" value="${esc(e.memo || "")}" maxlength="100" placeholder="예: D-2주간전"></label>
    </div>
    <label>기타 유의사항<textarea name="detail" rows="3" maxlength="1000">${esc(e.detail || "")}</textarea></label>
    <div class="form-actions"><button type="button" class="btn" data-close>취소</button><button class="btn primary" type="submit">저장</button></div>
    ${item ? deleteRow("일정") : ""}
  </form>`, (card) => {
    const f = $("#clForm", card);
    f.onsubmit = async (ev) => {
      ev.preventDefault();
      const v = Object.fromEntries(new FormData(f));
      const title = v.title.trim(); if (!title) return;
      if (v.end && v.start && v.end < v.start) { toast("종료일이 시작일보다 빠릅니다."); return; }
      const dated = !!v.start;
      const data = { ...(item || { src: "manual", by: userName(), ord: 1e6 + Date.now() % 1e6 }), title, cat: v.cat, org: v.org.trim(), owner: v.owner.trim(), memo: v.memo.trim(), detail: v.detail.trim(),
        start: dated ? v.start : null, end: dated ? v.end || v.start : null, dateNote: dated ? "" : (item && item.dateNote) || "미정",
        month: dated ? v.start.slice(0, 7) : (item && item.month) || "" };
      busy(f, true);
      try { await clSave(data, item && item.id); closeModal(); toast("저장했습니다."); if (dated) { CL.month = data.start.slice(0, 7); CL.sel = data.start; } }
      catch (e2) { console.error(e2); toast("저장하지 못했습니다."); busy(f, false); }
    };
    if (item) wireDelete(card, async () => {
      try { await deleteItem(item.id); closeModal(); toast("삭제했습니다."); } catch (e2) { console.error(e2); toast("삭제하지 못했습니다."); }
    });
  });
}

// ───────── 엑셀 업로드 (「결산 및 주총일정」 양식) ─────────
// A:연도(2026년) B:월(12월) C:일자(4일(금), 9일(수)~10일(목), 21일(목)~2/10(수), 미정) D:내용 E:관련기관 F:비고 G:기타 유의사항 H:완료여부
const CL_MS = [["배당기준일 결정", "배당기준일 결정"], ["재고.금융실사", "재고·금융실사"], ["감사전재무제표 제출", "감사전 재무제표"], ["현금배당결의", "현금배당 결의"],
  ["주주총회소집결의)", "주총 소집결의"], ["사업보고서 제출", "사업보고서"], ["정기주주총회 개최", "정기주주총회"], ["배당금 지급 완료", "배당금 지급"]];
function clCategory(t, org) {
  if (t.startsWith("(공시)") || /선임에 관한 신고|DART/.test(t)) return "공시";
  if (/이사회|감사위원회결의/.test(t)) return "이사회";
  if (t.startsWith("배당금")) return "배당";
  if (/주주총회|주총|전자투표|정관 변경/.test(t)) return "주총";
  if (/감사|실사|PA/.test(t) || /선일|삼원/.test(org)) return "감사";
  if (/세무|부가세|법인세|지급조서|연말정산/.test(t + org)) return "세무";
  return "결산";
}
function clParseDate(txt, y, m) {
  const t = String(txt).replace(/\s+/g, "");
  if (/미정/.test(t)) return { note: "미정" };
  if (/해당/.test(t)) return { note: "해당없음" };
  const one = (p) => { const r = p.match(/(?:(\d{1,2})\/)?(\d{1,2})/); if (!r) return null; return `${y}-${pad(r[1] ? +r[1] : m)}-${pad(+r[2])}`; };
  const parts = t.split("~"), s = one(parts[0]);
  if (!s) return { note: t };
  let e = parts[1] ? one(parts[1]) : s;
  if (e && e < s) e = `${y + 1}${e.slice(4)}`; // 12/28~1/3 처럼 해를 넘기는 경우
  return { start: s, end: e || s };
}
function clParseSheet(rows) {
  const cell = (r, i) => { const v = r[i]; return v == null ? "" : String(v).trim(); };
  const sheet = cell(rows[0] || [], 0);
  const hi = rows.findIndex((r) => r && /내\s*용/.test(cell(r, 3)));
  if (hi < 0) throw new Error("'내용' 열(D열)을 찾지 못했습니다. 「결산 및 주총일정」 양식인지 확인해 주세요.");
  let y = null, m = null, cur = null, real = null;
  const out = [];
  for (let i = hi + 1; i < rows.length; i++) {
    const r = rows[i] || [];
    const a = cell(r, 0), b = cell(r, 1), c = cell(r, 2), title = cell(r, 3).replace(/\s*\n\s*/g, " ");
    if (/^\*/.test(a) || /^</.test(a)) break; // 표 아래 안내문
    if (/(\d{4})/.test(a)) y = +a.match(/(\d{4})/)[1];
    if (/(\d{1,2})/.test(b)) m = +b.match(/(\d{1,2})/)[1];
    if (!title || !y || !m) continue;
    if (c) { const p = clParseDate(c, y, m); if (p.note === "해당없음") { cur = p; } else { cur = p; if (p.start) real = p; } }
    else if (cur && cur.note === "해당없음") cur = real; // '해당Ⅹ' 다음 줄은 앞의 실제 날짜를 따름
    const p = cur || { note: "미정" };
    const org = cell(r, 4), done = /^(ok|o|y|완료|v|✓)$/i.test(cell(r, 7));
    const ms = (CL_MS.find(([k]) => title.replace(/\s/g, "").includes(k.replace(/\s/g, ""))) || [])[1] || "";
    out.push({ title, start: p.start || null, end: p.end || null, dateNote: p.start ? "" : p.note || "미정", month: `${y}-${pad(m)}`,
      cat: clCategory(title, org), org, memo: cell(r, 5).replace(/\s*\n\s*/g, " "), detail: cell(r, 6), ms, done, ord: out.length, sheet, src: "excel" });
  }
  return { sheet, items: out };
}
function clUploadForm() {
  if (!requireName()) return;
  openModal(`<div class="form" id="clUp">
    <h2>📤 결산·주총 일정 엑셀 업로드</h2>
    <p class="hint">「결산 및 주총일정」 엑셀 양식을 그대로 올리면 됩니다.<br>(연도 · 월 · 일자 · 내용 · 관련기관 · 비고 · 기타 유의사항 · 완료여부)</p>
    <div class="up-actions"><label class="btn primary file-btn">엑셀 파일 선택<input type="file" id="clFile" accept=".xlsx,.xls" hidden></label></div>
    <div id="clPv"></div>
    <div class="form-actions"><button type="button" class="btn" data-close>닫기</button></div></div>`, (card) => {
    $("#clFile", card).onchange = async (ev) => {
      const file = ev.target.files[0]; if (!file) return;
      const pv = $("#clPv", card);
      pv.innerHTML = '<div class="empty">파일을 읽는 중…</div>';
      try {
        await ensureXLSX();
        const wb = XLSX.read(await file.arrayBuffer(), { type: "array" });
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: false, defval: null });
        const res = clParseSheet(rows);
        if (!res.items.length) throw new Error("읽을 수 있는 일정이 없습니다.");
        const oldExcel = CL.items.filter((e) => e.src === "excel"), manual = CL.items.length - oldExcel.length;
        const und = res.items.filter((e) => !e.start).length, dn = res.items.filter((e) => e.done).length;
        pv.innerHTML = `<div class="up-summary">
          <p><b>${esc(res.sheet || file.name)}</b></p>
          <p>일정 <b>${res.items.length}건</b>${und ? ` (일정 미정 ${und}건)` : ""} · 완료 표시 ${dn}건</p>
          ${oldExcel.length ? `<p class="hint">이전에 올린 엑셀 일정 ${oldExcel.length}건은 이 파일로 <b>교체</b>됩니다. 같은 내용의 일정은 사이트에서 체크한 완료 표시와 담당자가 유지됩니다.${manual ? ` 직접 추가한 ${manual}건은 그대로 둡니다.` : ""}</p>` : ""}
          </div>
          <div class="form-actions"><button type="button" class="btn primary" id="clGo">등록하기</button></div>`;
        $("#clGo", card).onclick = async (e2) => {
          const btn = e2.target; btn.disabled = true; btn.textContent = "등록 중…";
          try {
            const prev = new Map(oldExcel.filter((e) => e.done || e.owner).map((e) => [e.title.replace(/\s/g, ""), e]));
            const ops = [];
            for (const e of oldExcel) ops.push(["del", e.id]);
            for (const it of res.items) {
              const p = prev.get(it.title.replace(/\s/g, ""));
              if (p && p.done && !it.done) Object.assign(it, { done: true, doneBy: p.doneBy || "", doneAt: p.doneAt || 0 });
              if (p && p.owner) it.owner = p.owner;
              ops.push(["add", await clPayload({ ...it, by: userName() })]);
            }
            for (let i = 0; i < ops.length; i += 400) {
              const b = db.batch();
              ops.slice(i, i + 400).forEach(([k, v]) => (k === "del" ? b.delete(db.collection("items").doc(v)) : b.set(db.collection("items").doc(), v)));
              await b.commit();
            }
            closeModal(); toast(`결산 일정 ${res.items.length}건을 등록했습니다.`);
            CL.month = ""; render();
          } catch (err) { console.error(err); toast("등록하지 못했습니다. 인터넷 연결을 확인해 주세요."); btn.disabled = false; btn.textContent = "등록하기"; }
        };
      } catch (err) { console.error(err); pv.innerHTML = `<div class="error-box">${esc(err.message || "파일을 읽지 못했습니다.")}</div>`; }
      ev.target.value = "";
    };
  });
}

// ───────── 엑셀 다운로드 (화면의 목록과 같은 구성·양식) ─────────
const EXCELJS_URL = "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js";
async function clDownload(btn) {
  const rows = clSheetOrder(CL.items.filter(clVis));
  if (!rows.length) { toast("내려받을 일정이 없습니다."); return; }
  const label = btn.textContent; btn.disabled = true; btn.textContent = "만드는 중…";
  try {
    if (!window.ExcelJS) await loadScript(EXCELJS_URL);
    const sheet = (CL.items.find((e) => e.sheet) || {}).sheet || "결산 및 정기주주총회 일정";
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet(sheet.slice(0, 31).replace(/[\\/?*[\]:]/g, " "), { views: [{ state: "frozen", ySplit: 3 }] });
    const font = { name: "맑은 고딕", size: 9 };
    const thin = { style: "thin", color: { argb: "FF9AA0A8" } }, med = { style: "medium", color: { argb: "FF59606B" } };
    const box = { top: thin, left: thin, bottom: thin, right: thin };
    // 열: 연 · 월 · 일 · 내용 · 관련기관 · 비고 · 기타 유의사항 · 완료여부 · 담당자  (원본 엑셀 열 너비)
    [6, 4.8, 9, 39.8, 20, 20.4, 59, 7.5, 10].forEach((w, i) => (ws.getColumn(i + 1).width = w));
    ws.getCell("A1").value = sheet;
    ws.getCell("A1").font = { ...font, size: 14, bold: true };
    ws.getRow(1).height = 24;
    const head = ["일       자", "", "", "내             용", "관련기관", "비  고", "기타 유의사항", "완료여부", "담당자"];
    const hr = ws.getRow(3); hr.values = head; hr.height = 20;
    ws.mergeCells("A3:C3");
    head.forEach((_, i) => {
      const c = hr.getCell(i + 1);
      c.font = { ...font, bold: true }; c.alignment = { horizontal: "center", vertical: "middle" };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: i === 8 ? "FFF3E6CC" : "FFDDE4EE" } };
      c.border = { top: med, bottom: med, left: thin, right: thin };
    });
    const agm = agmDate();
    let r = 4;
    const ymOf = clYM, dk = (e) => clYM(e) + "|" + clDateText(e);
    const spans = []; // [열, 시작행, 끝행]
    rows.forEach((e, k) => {
      const row = ws.getRow(r);
      const ym = ymOf(e);
      const firstYM = k === 0 || ymOf(rows[k - 1]) !== ym, firstD = k === 0 || dk(rows[k - 1]) !== dk(e);
      if (firstYM) { let m = k; while (m < rows.length && ymOf(rows[m]) === ym) m++; spans.push([1, r, r + m - k - 1], [2, r, r + m - k - 1]);
        row.getCell(1).value = ym ? ym.slice(0, 4) + "년" : ""; row.getCell(2).value = ym ? +ym.slice(5) + "월" : "미정"; }
      if (firstD) { let m = k; while (m < rows.length && dk(rows[m]) === dk(e)) m++; spans.push([3, r, r + m - k - 1]); row.getCell(3).value = clDateText(e); }
      row.getCell(4).value = e.title || "";
      row.getCell(5).value = e.org || "";
      row.getCell(6).value = e.memo || "";
      const lines = String(e.detail || "").split("\n");
      row.getCell(7).value = lines.some((l) => /^\*\s*기한/.test(l.trim()))
        ? { richText: lines.map((l, i) => ({ text: l + (i < lines.length - 1 ? "\n" : ""), font: /^\*\s*기한/.test(l.trim()) ? { ...font, bold: true, color: { argb: "FFFF0000" } } : { ...font, bold: true } })) }
        : e.detail || "";
      row.getCell(8).value = e.done ? "ok" : "";
      row.getCell(9).value = e.owner || "";
      for (let c = 1; c <= 9; c++) {
        const cell = row.getCell(c);
        cell.border = box;
        cell.font = { ...font, bold: c >= 3 && c <= 7, ...(c === 8 ? { color: { argb: "FF0000CC" } } : {}) };
        cell.alignment = { vertical: "middle", wrapText: true, horizontal: [1, 2, 3, 5, 6, 8, 9].includes(c) ? "center" : "left" };
        if (c === 9) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFBF6EC" } };
        else if (agm && e.start === agm) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFDEEF4" } };
      }
      r++;
    });
    spans.forEach(([c, a, b]) => { if (b > a) ws.mergeCells(a, c, b, c); });
    ws.getCell(r + 1, 1).value = "* 일정 미정의 경우 확정시 수정 반영합니다.";
    ws.getCell(r + 1, 1).font = font;
    ws.pageSetup = { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9, printTitlesRow: "3:3" };
    const buf = await wb.xlsx.writeBuffer();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }));
    a.download = `${sheet}_${TODAY}.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    toast(`${rows.length}건을 엑셀로 내려받았습니다.`);
  } catch (err) { console.error(err); toast("엑셀 파일을 만들지 못했습니다. 인터넷 연결을 확인해 주세요."); }
  btn.disabled = false; btn.textContent = label;
}

// ───────── 이벤트 ─────────
function setMode(mode) {
  S.mode = mode;
  if (mode === "closing") CL.view = "list"; // 결산 화면은 항상 목록(엑셀 형식)부터, 달력은 골라서 보기
  render(); window.scrollTo({ top: 0 });
}
// 목록에서 선택한 일정들의 담당자를 한 번에 지정 (빈 값 = 지우기)
async function clAssign(owner) {
  if (!requireName()) return;
  const list = CL.items.filter((e) => CL.picked.has(e.id));
  if (!list.length) return;
  if (owner === null) { toast("담당자 이름을 입력해 주세요."); $("#clOwner") && $("#clOwner").focus(); return; }
  const before = list.map((e) => [e, e.owner]);
  list.forEach((e) => (e.owner = owner));
  render();
  try {
    for (let i = 0; i < list.length; i += 400) {
      const b = db.batch();
      for (const e of list.slice(i, i + 400)) b.set(db.collection("items").doc(e.id), await clPayload(e));
      await b.commit();
    }
    CL.picked.clear(); render();
    toast(owner ? `${list.length}건의 담당자를 ${owner}(으)로 지정했습니다.` : `${list.length}건의 담당자를 지웠습니다.`);
  } catch (err) {
    console.error(err); before.forEach(([e, o]) => (e.owner = o)); render();
    toast("저장하지 못했습니다. 인터넷 연결을 확인해 주세요.");
  }
}
function wireClosing() {
  CL.sel = TODAY;
  wireColResize();
  document.addEventListener("click", (ev) => {
    const t = ev.target; let el;
    if (t.closest("#modal")) return;
    if (t.closest("[data-cl-toggle]")) { setMode(S.mode === "closing" ? "main" : "closing"); return; }
    if (S.mode !== "closing") return;
    if ((el = t.closest("[data-cl-add]"))) { clForm(null, el.dataset.clAdd || ""); return; }
    if (t.closest("[data-cl-upload]")) { clUploadForm(); return; }
    if ((el = t.closest("[data-cl-download]"))) { clDownload(el); return; }
    if ((el = t.closest("[data-cl-edit]"))) { ev.preventDefault(); clForm(CL.items.find((x) => x.id === el.dataset.clEdit)); return; }
    if (t.closest("[data-cl-assign]")) { const v = $("#clOwner").value.trim(); clAssign(v || null); return; }
    if (t.closest("[data-cl-unassign]")) { clAssign(""); return; }
    if (t.closest("[data-cl-unpick]")) { CL.picked.clear(); render(); return; }
    if (t.closest("[data-cl-qclear]")) { CL.q = ""; render(); $("#clSearch").focus(); return; }
    if ((el = t.closest("[data-cl-view]"))) { CL.view = el.dataset.clView; render(); return; }
    if ((el = t.closest("[data-cl-month]"))) {
      CL.month = el.dataset.clMonth;
      CL.sel = CL.month === TODAY.slice(0, 7) ? TODAY : (CL.items.filter((e) => e.start && e.start.startsWith(CL.month)).map((e) => e.start).sort()[0] || CL.month + "-01");
      render(); return;
    }
    if ((el = t.closest("[data-cl-go]"))) { const d = el.dataset.clGo; CL.view = "cal"; CL.month = d.slice(0, 7); CL.sel = d; render(); return; }
    if (t.closest("[data-cl-late]")) { CL.lateOnly = !CL.lateOnly; if (CL.lateOnly) CL.view = "list"; render(); return; }
    if ((el = t.closest("[data-cl-cat]"))) { const c = el.dataset.clCat; if (!c) CL.cats.clear(); else if (CL.cats.has(c)) CL.cats.delete(c); else CL.cats.add(c); render(); return; }
    if ((el = t.closest("[data-cl-day]")) && !t.matches("input")) {
      CL.sel = el.dataset.clDay; render();
      if (window.innerWidth <= 1100) $(".cl-side").scrollIntoView({ behavior: "smooth", block: "start" });
    }
  });
  let shiftDown = false;
  document.addEventListener("click", (ev) => { if (ev.target.matches && ev.target.matches("[data-cl-pick]")) shiftDown = ev.shiftKey; }, true);
  document.addEventListener("dblclick", (ev) => {
    if (S.mode !== "closing" || ev.target.closest("input,button,a")) return;
    const row = ev.target.closest("[data-cl-row]");
    if (row) { window.getSelection && window.getSelection().removeAllRanges(); clForm(CL.items.find((x) => x.id === row.dataset.clRow)); }
  });
  document.addEventListener("input", (ev) => { if (ev.target.id === "clSearch") { CL.q = ev.target.value.trim(); render(); } });
  document.addEventListener("keydown", (ev) => {
    if (ev.target.id === "clSearch" && ev.key === "Escape") { CL.q = ""; render(); $("#clSearch").focus(); }
    if (ev.target.id === "clOwner" && ev.key === "Enter") { ev.preventDefault(); const v = ev.target.value.trim(); clAssign(v || null); }
  });
  document.addEventListener("change", async (ev) => {
    const t = ev.target;
    if (t.matches("[data-cl-undone]")) { CL.undone = t.checked; render(); return; }
    if (t.matches("[data-cl-pick]")) {
      const id = t.dataset.clPick, ids = $$("[data-cl-pick]").map((x) => x.dataset.clPick);
      let range = [id];
      if (shiftDown && CL.lastPick && ids.includes(CL.lastPick)) { const a = ids.indexOf(CL.lastPick), b = ids.indexOf(id); range = ids.slice(Math.min(a, b), Math.max(a, b) + 1); }
      shiftDown = false;
      range.forEach((x) => (t.checked ? CL.picked.add(x) : CL.picked.delete(x)));
      CL.lastPick = id; render(); return;
    }
    if (t.matches("[data-cl-pickall]")) { $$("[data-cl-pick]").forEach((x) => (t.checked ? CL.picked.add(x.dataset.clPick) : CL.picked.delete(x.dataset.clPick))); render(); return; }
    if (!t.matches("[data-cl-check]")) return;
    if (!requireName()) { t.checked = !t.checked; return; }
    const it = CL.items.find((x) => x.id === t.dataset.clCheck); if (!it) return;
    const before = { done: it.done, doneBy: it.doneBy, doneAt: it.doneAt };
    Object.assign(it, t.checked ? { done: true, doneBy: userName(), doneAt: Date.now() } : { done: false, doneBy: "", doneAt: 0 });
    render();
    try { await clSave(it, it.id); }
    catch (e) { console.error(e); Object.assign(it, before); render(); toast("저장하지 못했습니다. 인터넷 연결을 확인해 주세요."); }
  });
}
