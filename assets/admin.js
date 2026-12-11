/* 사내 내선표 — 관리자 페이지 */
(() => {
  "use strict";
  const N = window.Naeseon;
  const { $, el, clean, normExt, uid } = N;
  const enc = encodeURIComponent;
  const EXCELJS_URL = "https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js";
  const RANKS = ["회장", "부회장", "사장", "부사장", "전무", "상무", "이사", "본부장", "소장", "센터장", "지사장",
    "실장", "부장", "차장", "팀장", "수석", "PM", "책임", "과장", "대리", "선임", "주임", "매니저", "매니져", "사원"];
  const rankOf = (p) => { const i = RANKS.indexOf(clean(p)); return i < 0 ? 999 : i; };

  let data = N.emptyData();
  let conn = null;      // { owner, repo, branch, token }
  let sha = null;       // data.json 의 현재 버전
  let busy = false;
  let editingId = null;
  let lastChanged = null;

  // ---------- 브라우저 저장 ----------
  // session : 이 탭에서 PIN을 통과한 상태 (탭을 닫으면 사라짐)
  // lock    : 이 PC에 PIN으로 암호화해 둔 GitHub 토큰 (저장소에는 아무것도 올라가지 않음)
  const SS_KEY = "naeseon-admin-session";
  const LOCK_KEY = "naeseon-admin-lock";
  const session = {
    get() { try { return JSON.parse(sessionStorage.getItem(SS_KEY) || "null"); } catch { return null; } },
    set(v) { try { sessionStorage.setItem(SS_KEY, JSON.stringify(v)); } catch { /* 탭 저장 불가 */ } },
    clear() { try { sessionStorage.removeItem(SS_KEY); } catch { /* noop */ } },
  };
  const lockStore = {
    get() { try { const j = JSON.parse(localStorage.getItem(LOCK_KEY) || "null"); return j && j.ct ? j : null; } catch { return null; } },
    set(v) {
      try { localStorage.setItem(LOCK_KEY, JSON.stringify(v)); }
      catch { throw new Error("이 브라우저에는 등록 정보를 저장할 수 없습니다. 시크릿(InPrivate) 창이 아닌 일반 창에서 열어 주세요."); }
    },
    clear() { try { localStorage.removeItem(LOCK_KEY); } catch { /* noop */ } },
  };

  function guessRepo() {
    const h = location.hostname;
    if (!h.endsWith(".github.io")) return { owner: "", repo: "" };
    const owner = h.replace(/\.github\.io$/, "");
    const seg = location.pathname.split("/").filter(Boolean)[0];
    return { owner, repo: seg && !/\.html?$/.test(seg) ? seg : h };
  }

  // ---------- 알림 ----------
  let toastTimer;
  function toast(msg, kind = "") {
    const t = $("#toast");
    t.textContent = msg;
    t.className = `show ${kind}`;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { t.className = kind; }, kind === "err" ? 7000 : 3800);
  }

  // ---------- GitHub API ----------
  function b64encode(str) {
    const bytes = new TextEncoder().encode(str);
    let bin = "";
    for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
    return btoa(bin);
  }
  function b64decode(b64) {
    const bin = atob(String(b64).replace(/\s/g, ""));
    return new TextDecoder().decode(Uint8Array.from(bin, (c) => c.charCodeAt(0)));
  }
  function api(path, opts = {}, token) {
    const headers = {
      Accept: "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28",
      Authorization: `Bearer ${token || conn.token}`,
    };
    if (opts.body) headers["Content-Type"] = "application/json";
    return fetch(`https://api.github.com${path}`, {
      method: opts.method || "GET", cache: "no-store", headers,
      body: opts.body ? JSON.stringify(opts.body) : undefined,
    });
  }
  async function apiError(res) {
    let m = "";
    try { m = (await res.json()).message || ""; } catch { /* noop */ }
    switch (res.status) {
      case 401: return "GitHub 토큰이 올바르지 않거나 만료되었습니다. 로그아웃 후 '토큰 교체 · 다시 등록'에서 새 토큰을 넣어 주세요.";
      case 403: return /rate limit/i.test(m) ? "GitHub 요청 한도를 넘었습니다. 잠시 후 다시 시도해 주세요."
        : "이 토큰에는 저장소 쓰기 권한이 없습니다. (Contents: Read and write 권한 필요)";
      case 404: return "저장소를 찾을 수 없습니다. 계정·저장소 이름과 토큰의 저장소 권한을 확인해 주세요.";
      case 409: return "다른 곳에서 먼저 수정되었습니다. 다시 한 번 시도해 주세요.";
      case 422: return `저장이 거부되었습니다. ${m}`;
      default: return `GitHub 오류 (${res.status}) ${m}`;
    }
  }
  const filePath = () => `/repos/${enc(conn.owner)}/${enc(conn.repo)}/contents/${N.DATA_PATH}`;

  async function pull() {
    const res = await api(`${filePath()}?ref=${enc(conn.branch)}`);
    if (res.status === 404) { sha = null; return null; }
    if (!res.ok) throw new Error(await apiError(res));
    const j = await res.json();
    sha = j.sha;
    return N.normalize(JSON.parse(b64decode(j.content || "")));
  }
  async function push(d, message) {
    const body = { message, content: b64encode(JSON.stringify(d, null, 1) + "\n"), branch: conn.branch };
    if (sha) body.sha = sha;
    const res = await api(filePath(), { method: "PUT", body });
    if (!res.ok) throw new Error(await apiError(res));
    const j = await res.json();
    sha = j.content && j.content.sha;
  }

  /**
   * 최신 data.json 을 받아 mutate(draft) 를 적용하고 커밋한다.
   * mutate 는 {type, text, focus} 를 돌려주거나, 취소면 null, 입력 오류면 throw.
   */
  async function commit(label, mutate) {
    if (!conn) { toast("먼저 관리자 로그인을 해 주세요.", "err"); return false; }
    if (busy) { toast("저장 중입니다. 잠시만 기다려 주세요."); return false; }
    setBusy(true);
    try {
      const latest = (await pull()) || N.emptyData();
      data = latest;
      const draft = JSON.parse(JSON.stringify(latest));
      const r = mutate(draft);
      if (!r) { refresh(); return false; }
      draft.updated = new Date().toISOString();
      draft.history.push({ type: r.type, at: draft.updated, text: r.text });
      draft.history = draft.history.slice(-500);
      await push(draft, `${r.type}: ${r.text}`);
      data = draft;
      lastChanged = r.focus || null;
      refresh();
      if (lastChanged) scrollToMember(lastChanged);
      toast(`${label} 완료\n열람 페이지에는 1~2분 뒤 반영됩니다.`, "ok");
      return true;
    } catch (e) {
      toast(e.message || String(e), "err");
      refresh();
      return false;
    } finally {
      setBusy(false);
    }
  }

  // ---------- 변경 작업 ----------
  const fail = (msg) => { throw new Error(msg); };
  const needPart = (d, id) => N.findPart(d, id) || fail("선택한 부서를 찾을 수 없습니다. 새로고침 후 다시 시도해 주세요.");
  const needMember = (d, id) => N.findMember(d, id) || fail("이미 삭제되었거나 찾을 수 없는 인원입니다.");

  function insertIndex(list, position, place) {
    if (place !== "rank" || !position) return list.length;
    const r = rankOf(position);
    if (r === 999) return list.length;
    let at = 0;
    list.forEach((x, i) => { if (rankOf(x.position) <= r) at = i + 1; });
    return at;
  }

  /** place: "rank" | "top" | "end" | "keep" | "after:<id>" */
  function placeIndex(list, place, position) {
    if (place === "top") return 0;
    if (place === "end" || !place) return list.length;
    if (place.startsWith("after:")) {
      const i = list.findIndex((m) => m.id === place.slice(6));
      if (i < 0) fail("위치 기준으로 고른 사람이 그 사이 바뀌었습니다. 위치를 다시 골라 주세요.");
      return i + 1;
    }
    return insertIndex(list, position, "rank");
  }
  const placeText = (list, at) => (at === 0 ? "맨 위" : `${list[at - 1].name} 다음`);
  const sameSet = (a, b) => a.length === b.length && [...a].sort().join() === [...b].sort().join();

  function confirmExt(d, ext, selfId) {
    if (!ext) return true;
    const dup = N.listMembers(d).filter((x) => x.member.id !== selfId && normExt(x.member.ext) === normExt(ext));
    if (!dup.length) return true;
    return confirm(`내선 ${ext}번은 이미 ${dup.map((x) => `${x.member.name}(${x.path})`).join(", ")}이(가) 쓰고 있습니다.\n그래도 저장할까요?`);
  }

  function doHire(d, partId, v, place) {
    const info = needPart(d, partId);
    if (!confirmExt(d, v.ext)) return null;
    const same = N.listMembers(d).filter((x) => x.member.name === v.name);
    if (same.length && !confirm(`같은 이름 '${v.name}'이(가) 이미 있습니다 (${same.map((x) => x.path).join(", ")}).\n동명이인으로 등록할까요?`)) return null;
    const m = { id: uid(), name: v.name, position: v.position, ext: v.ext };
    const list = info.part.members;
    const at = placeIndex(list, place, v.position);
    list.splice(at, 0, m);
    return { type: "입사", text: `${v.name} (${info.path} ${placeText(list, at)}, ${v.position || "직급 없음"}, 내선 ${v.ext || "없음"})`, focus: m.id };
  }

  function doResign(d, partId, name, ext) {
    const info = needPart(d, partId);
    const i = info.part.members.findIndex((m) => m.name === name && normExt(m.ext) === normExt(ext));
    if (i < 0) {
      const same = N.listMembers(d).filter((x) => x.member.name === name);
      fail(same.length
        ? `선택한 부서·내선과 일치하는 '${name}'이(가) 없습니다.\n등록된 정보: ${same.map((x) => `${x.path} / 내선 ${x.member.ext || "없음"}`).join(", ")}`
        : `'${name}' 이름으로 등록된 사람이 없습니다.`);
    }
    const [m] = info.part.members.splice(i, 1);
    return { type: "퇴사", text: `${m.name} (${info.path}, 내선 ${m.ext || "없음"})` };
  }

  function doResignId(d, id) {
    const x = needMember(d, id);
    x.part.members.splice(x.index, 1);
    return { type: "퇴사", text: `${x.member.name} (${x.path}, 내선 ${x.member.ext || "없음"})` };
  }

  function doUpdate(d, id, v, partId, place) {
    const x = needMember(d, id);
    const m = x.member;
    const changes = [];
    if (m.name !== v.name) changes.push(`이름 ${m.name}→${v.name}`);
    if (m.position !== v.position) changes.push(`직급 ${m.position || "없음"}→${v.position || "없음"}`);
    if (normExt(m.ext) !== normExt(v.ext)) {
      if (!confirmExt(d, v.ext, id)) return null;
      changes.push(`내선 ${m.ext || "없음"}→${v.ext || "없음"}`);
    }
    Object.assign(m, v);
    const samePart = !partId || partId === x.part.id;
    if (!samePart || (place && place !== "keep")) {
      const to = samePart ? x : needPart(d, partId);
      x.part.members.splice(x.index, 1);
      const list = to.part.members;
      const at = placeIndex(list, place === "keep" ? "rank" : place, m.position);
      list.splice(at, 0, m);
      if (!samePart) changes.push(`${x.path} → ${to.path} (${placeText(list, at)})`);
      else if (at !== x.index) changes.push(`위치 → ${placeText(list, at)}`);
    }
    if (!changes.length) return null;
    return { type: samePart ? "수정" : "이동", text: `${v.name}: ${changes.join(", ")}`, focus: id };
  }

  function doReorder(d, partId, ids) {
    const info = needPart(d, partId);
    const cur = info.part.members.map((m) => m.id);
    if (!sameSet(cur, ids)) fail("그 사이 이 부서 인원이 바뀌어 최신 명단을 다시 불러왔습니다. 순서를 다시 정리해 주세요.");
    if (cur.join() === ids.join()) return null;
    const byId = new Map(info.part.members.map((m) => [m.id, m]));
    info.part.members = ids.map((id) => byId.get(id));
    return { type: "순서", text: `${info.path}: ${info.part.members.map((m) => m.name).join(", ")}` };
  }

  // ---------- 화면 갱신 ----------
  function refresh() {
    const n = N.countMembers(data);
    const meta = [`총 ${n}명`];
    if (data.updated) meta.push(`최종 수정 ${N.fmtDateTime(data.updated)}`);
    $("#meta").textContent = meta.join(" · ");
    drawBoard();
    fillPartSelects();
    fillPlaceSelect($("#hireForm").elements.place, $("#hireForm").elements.part.value, { preserve: true });
    loadOrder(true);
    fillDatalists();
    fillBlockSelect();
    fillOrg();
    drawHistory();
  }

  function drawBoard() {
    const term = $("#q").value.trim();
    const board = $("#board"), results = $("#results");
    if (term) {
      board.hidden = true; results.hidden = false;
      N.renderResults(results, N.search(data, term), { onMember: openDlg });
    } else {
      results.hidden = true; board.hidden = false;
      N.renderBoard(board, data, { onMember: openDlg, highlight: lastChanged });
    }
  }

  function scrollToMember(id) {
    const row = document.querySelector(`tr[data-id="${CSS.escape(id)}"]`);
    if (row) row.scrollIntoView({ block: "center", behavior: "smooth" });
  }

  function fillPartSelects() {
    const parts = N.listParts(data);
    document.querySelectorAll(".part-select").forEach((sel) => {
      const keep = sel.value;
      sel.textContent = "";
      if (sel.required || sel.dataset.placeholder) sel.append(el("option", { value: "", text: "부서를 선택하세요" }));
      let group = null, groupCol = -1;
      for (const p of parts) {
        if (p.col !== groupCol) {
          const top = N.topForColumn(data, p.col);
          group = el("optgroup", { label: `${p.col + 1}열 · ${top ? top.name : ""}` });
          sel.append(group);
          groupCol = p.col;
        }
        group.append(el("option", { value: p.part.id, text: p.path + (p.part.sub ? ` (${p.part.sub})` : "") }));
      }
      if ([...sel.options].some((o) => o.value === keep)) sel.value = keep;
    });
  }

  function fillPlaceSelect(sel, partId, { keep = false, excludeId = null, preserve = false } = {}) {
    const prev = sel.value;
    sel.textContent = "";
    if (keep) sel.append(el("option", { value: "keep", text: "지금 위치 그대로" }));
    sel.append(el("option", { value: "rank", text: "직급 순서에 맞춰 (자동)" }));
    sel.append(el("option", { value: "top", text: "맨 위" }));
    const info = partId ? N.findPart(data, partId) : null;
    if (info) {
      const ms = info.part.members.filter((m) => m.id !== excludeId);
      ms.slice(0, -1).forEach((m) => sel.append(el("option", {
        value: `after:${m.id}`, text: `${m.name}${m.position ? ` ${m.position}` : ""} 다음`,
      })));
    }
    sel.append(el("option", { value: "end", text: "맨 아래" }));
    if (preserve && [...sel.options].some((o) => o.value === prev)) sel.value = prev;
  }

  function fillDatalists() {
    const ranks = new Set(RANKS.filter((r) => r !== "매니저"));
    N.listMembers(data).forEach((x) => x.member.position && ranks.add(x.member.position));
    const rl = $("#rankList"); rl.textContent = "";
    [...ranks].forEach((r) => rl.append(el("option", { value: r })));
    const nl = $("#nameList"); nl.textContent = "";
    const names = [...new Set(N.listMembers(data).map((x) => x.member.name))].sort((a, b) => a.localeCompare(b, "ko"));
    names.forEach((nm) => nl.append(el("option", { value: nm })));
  }

  function drawHistory() {
    const ol = $("#history");
    ol.textContent = "";
    const items = data.history.slice(-40).reverse();
    if (!items.length) { ol.append(el("li", null, el("span", { class: "empty", text: "아직 변경 이력이 없습니다." }))); return; }
    for (const h of items) {
      ol.append(el("li", null,
        el("span", { class: `h-type t-${h.type}`, text: h.type || "" }),
        el("span", { class: "h-text", text: h.text || "" }),
        el("span", { class: "h-at", text: N.fmtDateTime(h.at) })));
    }
  }

  function setBusy(b) {
    busy = b;
    updateEnabled();
  }
  function updateEnabled() {
    const en = !!conn && !busy;
    document.querySelectorAll("fieldset.needs-conn").forEach((f) => { f.disabled = !en; });
    document.querySelectorAll("#dlg button:not(#dlgClose)").forEach((b) => { b.disabled = !en; });
    const chip = $("#connChip");
    chip.className = `chip ${busy ? "on busy" : conn ? "on" : "off"}`;
    chip.textContent = busy ? "저장 중…" : conn ? "로그인됨" : "로그인 안 됨";
    syncOrderButtons();
  }

  // ---------- 입사 / 퇴사 폼 ----------
  $("#hireForm").elements.part.addEventListener("change", (e) => {
    fillPlaceSelect($("#hireForm").elements.place, e.currentTarget.value);
  });

  $("#hireForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const f = e.currentTarget.elements;
    const v = { name: clean(f.pname.value), position: clean(f.position.value), ext: clean(f.ext.value) };
    const partId = f.part.value;
    if (!partId || !v.name) return toast("부서와 이름을 입력해 주세요.", "err");
    if (!v.ext && !confirm("내선번호 없이 등록할까요?")) return;
    const ok = await commit("입사 등록", (d) => doHire(d, partId, v, f.place.value));
    if (ok) { f.pname.value = ""; f.position.value = ""; f.ext.value = ""; f.place.value = "rank"; f.pname.focus(); }
  });

  $("#resignForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const f = e.currentTarget.elements;
    const partId = f.part.value, name = clean(f.pname.value), ext = clean(f.ext.value);
    if (!partId || !name) return toast("부서와 이름을 입력해 주세요.", "err");
    const ok = await commit("퇴사 처리", (d) => doResign(d, partId, name, ext));
    if (ok) { f.pname.value = ""; f.ext.value = ""; }
  });

  // ---------- 인원 수정 창 ----------
  const dlg = $("#dlg");
  let dlgPartId = null;
  function fillDlgPlace() {
    const f = $("#dlgForm").elements;
    const same = f.part.value === dlgPartId;
    fillPlaceSelect(f.place, f.part.value, { keep: same, excludeId: editingId });
    f.place.value = same ? "keep" : "rank";
  }
  $("#dlgForm").elements.part.addEventListener("change", fillDlgPlace);
  function openDlg(id) {
    const x = N.findMember(data, id);
    if (!x) return;
    editingId = id;
    const f = $("#dlgForm").elements;
    $("#dlgTitle").textContent = `${x.member.name} · ${x.path}`;
    f.pname.value = x.member.name;
    f.position.value = x.member.position;
    f.ext.value = x.member.ext;
    f.part.value = x.part.id;
    dlgPartId = x.part.id;
    fillDlgPlace();
    updateEnabled();
    if (typeof dlg.showModal === "function") dlg.showModal(); else dlg.setAttribute("open", "");
  }
  function closeDlg() { if (dlg.open) dlg.close(); editingId = null; }
  $("#dlgClose").addEventListener("click", closeDlg);
  $("#dlgForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    const f = e.currentTarget.elements;
    const v = { name: clean(f.pname.value), position: clean(f.position.value), ext: clean(f.ext.value) };
    if (!v.name) return toast("이름을 입력해 주세요.", "err");
    const id = editingId, partId = f.part.value, place = f.place.value;
    const ok = await commit(partId === dlgPartId ? "수정" : "인사이동", (d) => doUpdate(d, id, v, partId, place));
    if (ok) closeDlg();
  });
  $("#dlgResign").addEventListener("click", async () => {
    const x = N.findMember(data, editingId);
    if (!x || !confirm(`${x.member.name} (${x.path}, 내선 ${x.member.ext || "없음"})\n퇴사 처리할까요?`)) return;
    const id = editingId;
    const ok = await commit("퇴사 처리", (d) => doResignId(d, id));
    if (ok) closeDlg();
  });
  $("#dlgOrder").addEventListener("click", () => {
    const partId = dlgPartId;
    closeDlg();
    if (orderDirty() && !confirm("정리 중인 순서를 버리고 이 부서를 불러올까요?")) return;
    $("#orderPart").value = partId;
    loadOrder(false);
    const panel = $("#orderPanel");
    panel.scrollIntoView({ block: "start", behavior: "smooth" });
    panel.classList.add("flash");
    setTimeout(() => panel.classList.remove("flash"), 1200);
  });

  // ---------- 부서원 순서 정리 ----------
  let orderIds = null;   // 화면에서 정리 중인 순서
  let orderOrig = null;  // 불러온(저장된) 순서
  const orderDirty = () => !!(orderIds && orderOrig && orderIds.join() !== orderOrig.join());

  function loadOrder(keepLocal) {
    const info = N.findPart(data, $("#orderPart").value);
    if (!info) { orderIds = orderOrig = null; drawOrder(); return; }
    const ids = info.part.members.map((m) => m.id);
    if (!(keepLocal && orderIds && sameSet(orderIds, ids))) orderIds = ids.slice();
    orderOrig = ids;
    drawOrder();
  }
  function syncOrderButtons() {
    const dirty = orderDirty();
    $("#orderSave").disabled = !dirty || !conn || busy;
    $("#orderReset").disabled = !dirty || busy;
  }
  function moveOrder(from, to) {
    if (from === to || to < 0 || to >= orderIds.length) return;
    const [id] = orderIds.splice(from, 1);
    orderIds.splice(to, 0, id);
    drawOrder();
  }
  function drawOrder() {
    const ol = $("#orderList");
    ol.textContent = "";
    const info = N.findPart(data, $("#orderPart").value);
    const hint = $("#orderHint");
    if (!info) {
      hint.textContent = "부서를 고르면 부서원이 나옵니다. 끌어서 옮기거나 버튼으로 옮기세요.";
    } else if (!orderIds.length) {
      hint.textContent = "이 부서에는 아직 인원이 없습니다.";
    } else {
      hint.textContent = orderDirty() ? "노란 줄이 옮긴 사람입니다. '순서 저장'을 눌러야 반영됩니다." : `${orderIds.length}명 · 끌어서 옮기거나 버튼으로 옮기세요.`;
    }
    if (info) {
      const byId = new Map(info.part.members.map((m) => [m.id, m]));
      const last = orderIds.length - 1;
      orderIds.forEach((id, i) => {
        const m = byId.get(id);
        if (!m) return;
        ol.append(el("li", { draggable: "true", dataset: { id }, class: orderOrig[i] !== id ? "moved" : null },
          el("span", { class: "grip", text: "⋮⋮", title: "끌어서 옮기기", "aria-hidden": "true" }),
          el("span", null,
            el("span", { class: "o-no", text: String(i + 1) }),
            el("span", { class: "o-name", text: m.name }),
            m.position ? el("span", { class: "o-pos", text: m.position }) : null),
          el("span", { class: "o-ext", text: m.ext || "-" }),
          el("span", { class: "o-btns" },
            el("button", { type: "button", title: "맨 위로", "aria-label": `${m.name} 맨 위로`, text: "⤒", disabled: i === 0, onclick: () => moveOrder(i, 0) }),
            el("button", { type: "button", title: "한 칸 위로", "aria-label": `${m.name} 위로`, text: "↑", disabled: i === 0, onclick: () => moveOrder(i, i - 1) }),
            el("button", { type: "button", title: "한 칸 아래로", "aria-label": `${m.name} 아래로`, text: "↓", disabled: i === last, onclick: () => moveOrder(i, i + 1) }))));
      });
    }
    syncOrderButtons();
  }

  (() => {
    const ol = $("#orderList");
    let dragFrom = null;
    const clearMarks = () => ol.querySelectorAll(".drop-before, .drop-after, .dragging")
      .forEach((n) => n.classList.remove("drop-before", "drop-after", "dragging"));
    ol.addEventListener("dragstart", (e) => {
      const li = e.target.closest("li");
      if (!li) return;
      dragFrom = orderIds.indexOf(li.dataset.id);
      li.classList.add("dragging");
      e.dataTransfer.effectAllowed = "move";
      e.dataTransfer.setData("text/plain", li.dataset.id);
    });
    ol.addEventListener("dragover", (e) => {
      const li = e.target.closest("li");
      if (!li || dragFrom === null) return;
      e.preventDefault();
      ol.querySelectorAll(".drop-before, .drop-after").forEach((n) => n.classList.remove("drop-before", "drop-after"));
      const r = li.getBoundingClientRect();
      li.classList.add(e.clientY < r.top + r.height / 2 ? "drop-before" : "drop-after");
    });
    ol.addEventListener("drop", (e) => {
      e.preventDefault();
      const li = e.target.closest("li");
      if (!li || dragFrom === null) return;
      let to = orderIds.indexOf(li.dataset.id) + (li.classList.contains("drop-after") ? 1 : 0);
      if (dragFrom < to) to -= 1;
      const from = dragFrom;
      dragFrom = null;
      clearMarks();
      moveOrder(from, to);
    });
    ol.addEventListener("dragend", () => { dragFrom = null; clearMarks(); });
  })();

  let orderPartPrev = "";
  $("#orderPart").addEventListener("focus", (e) => { orderPartPrev = e.currentTarget.value; });
  $("#orderPart").addEventListener("change", (e) => {
    if (orderDirty() && !confirm("저장하지 않은 순서 변경을 버릴까요?")) { e.currentTarget.value = orderPartPrev; return; }
    orderPartPrev = e.currentTarget.value;
    loadOrder(false);
  });
  $("#orderReset").addEventListener("click", () => { orderIds = orderOrig ? orderOrig.slice() : null; drawOrder(); });
  $("#orderSave").addEventListener("click", async () => {
    const partId = $("#orderPart").value, ids = orderIds.slice();
    const ok = await commit("순서 저장", (d) => doReorder(d, partId, ids));
    if (ok) loadOrder(false);
  });
  window.addEventListener("beforeunload", (e) => { if (orderDirty()) { e.preventDefault(); e.returnValue = ""; } });

  // ---------- 조직 편집 ----------
  function fillOrg() {
    const info = N.findPart(data, $("#orgPart").value);
    $("#orgTeam").value = info ? info.team.name : "";
    $("#orgLabel").value = info ? info.part.label : "";
    $("#orgSub").value = info ? info.part.sub : "";
  }
  $("#orgPart").addEventListener("change", fillOrg);

  function orgTarget(d) {
    const id = $("#orgPart").value;
    if (!id) fail("편집할 부서를 먼저 선택해 주세요.");
    const info = needPart(d, id);
    const blk = N.findBlock(d, info.team.id);
    return { ...info, blk };
  }

  $("#orgSave").addEventListener("click", () => {
    const team = clean($("#orgTeam").value), label = clean($("#orgLabel").value), sub = clean($("#orgSub").value);
    commit("이름 저장", (d) => {
      const t = orgTarget(d);
      const before = t.path;
      if (t.team.name === team && t.part.label === label && t.part.sub === sub) return null;
      t.team.name = team; t.part.label = label; t.part.sub = sub;
      const after = N.findPart(d, t.part.id).path;
      return { type: "조직", text: `${before} → ${after}${sub ? ` (${sub})` : ""}` };
    });
  });

  function moveTeam(dir) {
    commit("팀 이동", (d) => {
      const t = orgTarget(d);
      const arr = d.columns[t.blk.col];
      const j = t.blk.index + dir;
      if (j < 0 || j >= arr.length) return null;
      [arr[t.blk.index], arr[j]] = [arr[j], arr[t.blk.index]];
      return { type: "조직", text: `${t.team.name || t.path} ${dir < 0 ? "위로" : "아래로"} 이동` };
    });
  }
  $("#orgUp").addEventListener("click", () => moveTeam(-1));
  $("#orgDown").addEventListener("click", () => moveTeam(1));

  $("#orgDelPart").addEventListener("click", () => {
    commit("파트 삭제", (d) => {
      const t = orgTarget(d);
      if (t.part.members.length) fail("인원이 있는 파트는 삭제할 수 없습니다. 먼저 인원을 다른 부서로 옮기거나 퇴사 처리해 주세요.");
      if (!confirm(`'${t.path}' 을(를) 삭제할까요?`)) return null;
      t.team.parts = t.team.parts.filter((p) => p.id !== t.part.id);
      if (!t.team.parts.length) d.columns[t.blk.col].splice(t.blk.index, 1);
      return { type: "조직", text: `${t.path} 삭제` };
    });
  });

  $("#addBtn").addEventListener("click", async () => {
    const type = $("#addType").value, name = clean($("#addName").value);
    if (type !== "part" && !name) return toast("추가할 이름을 입력해 주세요.", "err");
    let newPart = null;
    const ok = await commit("추가", (d) => {
      const t = orgTarget(d);
      const after = t.blk.index + 1;
      if (type === "part") {
        newPart = { id: uid(), label: name, sub: "", members: [] };
        const pi = t.team.parts.findIndex((p) => p.id === t.part.id);
        t.team.parts.splice(pi + 1, 0, newPart);
        return { type: "조직", text: `${t.team.name || t.context}에 파트 '${name || "(이름 없음)"}' 추가` };
      }
      if (type === "team") {
        newPart = { id: uid(), label: "", sub: "", members: [] };
        d.columns[t.blk.col].splice(after, 0, { id: uid(), type: "team", name, parts: [newPart] });
        return { type: "조직", text: `새 팀 '${name}' 추가 (${t.blk.col + 1}열)` };
      }
      if (type === "division") {
        d.columns[t.blk.col].splice(after, 0, { id: uid(), type: "division", name, style: "blue" });
        return { type: "조직", text: `제목줄 '${name}' 추가 (${t.blk.col + 1}열)` };
      }
      d.columns[t.blk.col].splice(after, 0, { id: uid(), type: "note", text: name });
      return { type: "조직", text: `안내 문구 '${name}' 추가 (${t.blk.col + 1}열)` };
    });
    if (ok) {
      $("#addName").value = "";
      if (newPart) { $("#orgPart").value = newPart.id; fillOrg(); }
    }
  });

  // 제목줄 · 안내 문구
  function fillBlockSelect() {
    const sel = $("#blkSel");
    const keep = sel.value;
    sel.textContent = "";
    sel.append(el("option", { value: "", text: "항목을 선택하세요" }));
    data.top.forEach((t, i) => sel.append(el("option", { value: `top:${i}`, text: `[맨 위] ${t.name}` })));
    data.columns.forEach((blocks, ci) => blocks.forEach((b) => {
      if (b.type === "division") sel.append(el("option", { value: b.id, text: `[${ci + 1}열 제목줄] ${b.name}` }));
      if (b.type === "note") sel.append(el("option", { value: b.id, text: `[${ci + 1}열 안내] ${b.text.split("\n")[0].slice(0, 24)}` }));
    }));
    if ([...sel.options].some((o) => o.value === keep)) sel.value = keep;
    fillBlockFields();
  }
  function getBlockRef(d, key) {
    if (!key) return null;
    if (key.startsWith("top:")) { const t = d.top[Number(key.slice(4))]; return t ? { kind: "top", obj: t } : null; }
    const f = N.findBlock(d, key);
    return f ? { kind: f.block.type, obj: f.block, col: f.col, index: f.index } : null;
  }
  function fillBlockFields() {
    const ref = getBlockRef(data, $("#blkSel").value);
    $("#blkText").value = ref ? (ref.kind === "note" ? ref.obj.text : ref.obj.name) : "";
    $("#blkStyle").hidden = !ref || ref.kind === "note";
    if (ref && ref.kind !== "note") $("#blkStyle").value = ref.obj.style;
    $("#blkDel").hidden = !ref || ref.kind === "top";
  }
  $("#blkSel").addEventListener("change", fillBlockFields);
  $("#blkSave").addEventListener("click", () => {
    const key = $("#blkSel").value, style = $("#blkStyle").value;
    const raw = $("#blkText").value;
    if (!key) return toast("편집할 항목을 선택해 주세요.", "err");
    commit("저장", (d) => {
      const ref = getBlockRef(d, key) || fail("항목을 찾을 수 없습니다.");
      if (ref.kind === "note") {
        const text = N.cleanMultiline(raw);
        if (text === ref.obj.text) return null;
        ref.obj.text = text;
        return { type: "조직", text: `안내 문구 수정` };
      }
      const name = clean(raw);
      if (!name) fail("이름을 입력해 주세요.");
      if (name === ref.obj.name && style === ref.obj.style) return null;
      const before = ref.obj.name;
      ref.obj.name = name; ref.obj.style = style;
      return { type: "조직", text: `제목줄 ${before} → ${name}` };
    });
  });
  $("#blkDel").addEventListener("click", () => {
    const key = $("#blkSel").value;
    if (!key) return;
    commit("삭제", (d) => {
      const ref = getBlockRef(d, key) || fail("항목을 찾을 수 없습니다.");
      if (ref.kind === "top") fail("맨 위 제목은 삭제할 수 없습니다.");
      if (!confirm("선택한 항목을 삭제할까요?")) return null;
      d.columns[ref.col].splice(ref.index, 1);
      return { type: "조직", text: `${ref.kind === "note" ? "안내 문구" : `제목줄 '${ref.obj.name}'`} 삭제` };
    });
  });

  // ---------- 엑셀 ----------
  function loadScript(src) {
    return new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = src; s.onload = resolve; s.onerror = () => reject(new Error("엑셀 도구를 불러오지 못했습니다. 인터넷 연결을 확인해 주세요."));
      document.head.append(s);
    });
  }
  $("#btnExcel").addEventListener("click", async () => {
    const btn = $("#btnExcel");
    btn.disabled = true;
    try {
      if (!window.ExcelJS) await loadScript(EXCELJS_URL);
      const wb = window.NaeseonExcel.build(window.ExcelJS, data);
      const buf = await wb.xlsx.writeBuffer();
      const blob = new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
      const a = el("a", { href: URL.createObjectURL(blob), download: window.NaeseonExcel.fileName(data) });
      document.body.append(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    } catch (e) {
      toast(e.message || String(e), "err");
    } finally {
      btn.disabled = false;
    }
  });

  // ---------- 관리자 PIN ----------
  const KDF_ITER = 300000;
  const MAX_FAILS = 5;
  const PIN_RE = /^\d{4}$/;

  const toB64 = (u8) => { let b = ""; u8.forEach((x) => { b += String.fromCharCode(x); }); return btoa(b); };
  const fromB64 = (s64) => Uint8Array.from(atob(s64), (ch) => ch.charCodeAt(0));

  async function deriveKey(pin, salt, iter) {
    const base = await crypto.subtle.importKey("raw", new TextEncoder().encode(pin), "PBKDF2", false, ["deriveKey"]);
    return crypto.subtle.deriveKey({ name: "PBKDF2", hash: "SHA-256", salt, iterations: iter }, base,
      { name: "AES-GCM", length: 256 }, false, ["encrypt", "decrypt"]);
  }
  async function sealLock(c, pin) {
    const salt = crypto.getRandomValues(new Uint8Array(16));
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const key = await deriveKey(pin, salt, KDF_ITER);
    const plain = new TextEncoder().encode(JSON.stringify({ owner: c.owner, repo: c.repo, branch: c.branch, token: c.token }));
    const ct = new Uint8Array(await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, plain));
    return { v: 1, iter: KDF_ITER, salt: toB64(salt), iv: toB64(iv), ct: toB64(ct), fails: 0, created: new Date().toISOString() };
  }
  async function openLock(lock, pin) {
    const key = await deriveKey(pin, fromB64(lock.salt), Number(lock.iter) || KDF_ITER);
    const plain = await crypto.subtle.decrypt({ name: "AES-GCM", iv: fromB64(lock.iv) }, key, fromB64(lock.ct));
    const c = JSON.parse(new TextDecoder().decode(plain));
    return { owner: c.owner, repo: c.repo, branch: c.branch || "main", token: c.token };
  }
  function checkPin(pin, pin2) {
    if (!PIN_RE.test(pin)) throw new Error("PIN은 숫자 4자리로 입력해 주세요.");
    if (pin !== pin2) throw new Error("PIN 확인이 일치하지 않습니다.");
    if (/^(\d)\1{3}$/.test(pin) || "0123456789".includes(pin) || "9876543210".includes(pin)) {
      throw new Error("0000, 1234처럼 쉬운 PIN은 쓸 수 없습니다.");
    }
  }

  // ---------- 들어가기 ----------
  /** 토큰이 저장소에 쓸 수 있는지 확인. 토큰 문제면 err.code = "token" */
  async function checkRepo(c) {
    let res = await api(`/repos/${enc(c.owner)}/${enc(c.repo)}`, {}, c.token);
    if (!res.ok) {
      const e = new Error(await apiError(res));
      if (res.status === 401) e.code = "token";
      throw e;
    }
    const repo = await res.json();
    if (repo.permissions && repo.permissions.push === false) throw new Error("이 토큰의 계정에는 저장소 쓰기 권한이 없습니다.");
    res = await api(`/repos/${enc(c.owner)}/${enc(c.repo)}/branches/${enc(c.branch)}`, {}, c.token);
    if (!res.ok) throw new Error(res.status === 404 ? `'${c.branch}' 브랜치를 찾을 수 없습니다.` : await apiError(res));
  }

  /** 확인 → 최신 데이터 → (선택) 추가 작업 → 관리 화면 */
  async function enterApp(c, afterCheck) {
    setBusy(true);
    try {
      await checkRepo(c);
      conn = c;
      const latest = await pull();
      if (latest) data = latest;
      if (afterCheck) await afterCheck();
      session.set(c);
      showApp();
      refresh();
    } catch (e) {
      conn = null; sha = null;
      throw e;
    } finally {
      setBusy(false);
    }
  }

  function showGate(which, msg = "", kind = "") {
    const hasLock = !!lockStore.get();
    $("#app").hidden = true;
    $("#appTools").hidden = true;
    $("#gate").hidden = false;
    $("#gateLoading").hidden = true;
    $("#pinCard").hidden = which !== "pin";
    $("#setupCard").hidden = which !== "setup";
    $("#setupWarn").hidden = !hasLock;
    $("#toPin").hidden = !hasLock;
    gateStatus(which, msg, kind);
    document.title = "내선표 관리자";
    setTimeout(() => (which === "setup" ? ($("#ghOwner").value ? $("#ghToken") : $("#ghOwner")) : $("#pinInput")).focus(), 0);
  }
  function showApp() {
    $("#gate").hidden = true;
    $("#app").hidden = false;
    $("#appTools").hidden = false;
    $("#connInfo").textContent = `저장 위치: ${conn.owner}/${conn.repo} (${conn.branch})`;
    document.title = "내선표 관리";
    updateEnabled();
  }
  function gateStatus(which, msg = "", kind = "") {
    const el2 = $(which === "setup" ? "#setupStatus" : "#pinStatus");
    el2.textContent = msg;
    el2.className = `status ${kind}`;
  }

  // PIN 입력
  $("#pinInput").addEventListener("input", (e) => {
    e.currentTarget.value = e.currentTarget.value.replace(/\D/g, "").slice(0, 4);
    if (e.currentTarget.value.length === 4) $("#pinCard").requestSubmit();
  });
  $("#pinCard").addEventListener("submit", async (e) => {
    e.preventDefault();
    const input = $("#pinInput");
    const pin = input.value;
    const btn = $("#btnPin");
    if (btn.disabled) return;
    const lock = lockStore.get();
    if (!lock) { showGate("setup", "이 PC에는 등록 정보가 없습니다."); return; }
    if (!PIN_RE.test(pin)) { gateStatus("pin", "숫자 4자리를 입력해 주세요.", "err"); return; }
    btn.disabled = true;
    gateStatus("pin", "확인 중…");
    try {
      let c;
      try {
        c = await openLock(lock, pin);
      } catch {
        lock.fails = (lock.fails || 0) + 1;
        input.value = "";
        if (lock.fails >= MAX_FAILS) {
          lockStore.clear();
          showGate("setup", `PIN을 ${MAX_FAILS}번 틀려 이 PC의 관리자 등록을 지웠습니다. GitHub 토큰으로 다시 등록해 주세요.`, "err");
          return;
        }
        lockStore.set(lock);
        gateStatus("pin", `PIN이 틀렸습니다. (남은 횟수 ${MAX_FAILS - lock.fails}번)`, "err");
        input.focus();
        return;
      }
      if (lock.fails) { lock.fails = 0; lockStore.set(lock); }
      try {
        await enterApp(c);
        input.value = "";
        gateStatus("pin");
      } catch (err) {
        if (err.code !== "token") throw err;
        $("#ghOwner").value = c.owner; $("#ghRepo").value = c.repo; $("#ghBranch").value = c.branch;
        showGate("setup", "GitHub 토큰이 만료되었거나 삭제되었습니다 (3개월 교체 시기일 수 있어요). 새 토큰과 새 PIN으로 다시 등록해 주세요.", "err");
      }
    } catch (err) {
      gateStatus("pin", err.message || String(err), "err");
      input.value = "";
    } finally {
      btn.disabled = false;
    }
  });

  // 이 PC 등록
  ["#setupPin", "#setupPin2", "#pinNew", "#pinNew2"].forEach((sel) => $(sel).addEventListener("input", (e) => {
    e.currentTarget.value = e.currentTarget.value.replace(/\D/g, "").slice(0, 4);
  }));
  $("#setupCard").addEventListener("submit", async (e) => {
    e.preventDefault();
    const c = {
      owner: clean($("#ghOwner").value), repo: clean($("#ghRepo").value),
      branch: clean($("#ghBranch").value) || "main", token: $("#ghToken").value.trim(),
    };
    const pin = $("#setupPin").value, pin2 = $("#setupPin2").value;
    const btn = $("#btnSetup");
    try {
      if (!c.owner || !c.repo || !c.token) throw new Error("계정, 저장소, 토큰을 모두 입력해 주세요.");
      checkPin(pin, pin2);
      if (lockStore.get() && !confirm("이 PC에 등록된 기존 PIN과 토큰을 지우고 새로 등록할까요?")) return;
      btn.disabled = true;
      gateStatus("setup", "토큰을 확인하는 중…");
      await enterApp(c, async () => { lockStore.set(await sealLock(c, pin)); });
      ["#ghToken", "#setupPin", "#setupPin2"].forEach((sel) => { $(sel).value = ""; });
      gateStatus("setup");
      toast("이 PC를 관리자 PC로 등록했습니다.\n다음부터는 '수정' → PIN 4자리로 들어갑니다.", "ok");
    } catch (err) {
      gateStatus("setup", err.code === "token" ? "GitHub 토큰이 올바르지 않거나 만료되었습니다. 토큰을 다시 확인해 주세요." : (err.message || String(err)), "err");
    } finally {
      btn.disabled = false;
    }
  });

  $("#toSetup").addEventListener("click", () => showGate("setup"));
  $("#toPin").addEventListener("click", () => showGate("pin"));

  function leaveApp(which, msg) {
    orderIds = orderOrig = null;
    conn = null; sha = null;
    session.clear();
    closeDlg();
    showGate(which, msg);
  }
  $("#btnLogout").addEventListener("click", () => {
    if (orderDirty() && !confirm("저장하지 않은 순서 변경이 있습니다. 로그아웃할까요?")) return;
    leaveApp(lockStore.get() ? "pin" : "setup", "로그아웃했습니다.");
  });

  // 관리자 설정: 이 PC의 PIN / 토큰 변경, 등록 해제
  $("#btnAuthSave").addEventListener("click", async () => {
    const pin = $("#pinNew").value, pin2 = $("#pinNew2").value, tok = $("#tokNew").value.trim();
    if (busy) return;
    try {
      if (!pin && tok) throw new Error("토큰만 바꿀 때도 PIN을 함께 입력해 주세요. 지금 PIN을 그대로 넣어도 됩니다.");
      checkPin(pin, pin2);
      setBusy(true);
      const next = { ...conn, token: tok || conn.token };
      if (tok) await checkRepo(next);
      lockStore.set(await sealLock(next, pin));
      conn = next;
      session.set(conn);
      ["#pinNew", "#pinNew2", "#tokNew"].forEach((sel) => { $(sel).value = ""; });
      toast(tok ? "이 PC의 PIN과 토큰을 바꿨습니다." : "이 PC의 PIN을 바꿨습니다.", "ok");
    } catch (err) {
      toast(err.code === "token" ? "새 토큰이 올바르지 않거나 만료되었습니다." : (err.message || String(err)), "err");
    } finally {
      setBusy(false);
    }
  });
  $("#btnUnregister").addEventListener("click", () => {
    if (!confirm("이 PC의 관리자 등록을 해제할까요?\n저장된 토큰이 지워지고, 다시 쓰려면 GitHub 토큰이 필요합니다.")) return;
    lockStore.clear();
    leaveApp("setup", "이 PC의 관리자 등록을 해제했습니다.");
  });

  // 검색
  let qt;
  $("#q").addEventListener("input", () => { clearTimeout(qt); qt = setTimeout(drawBoard, 120); });
  $("#q").addEventListener("keydown", (e) => { if (e.key === "Escape") { e.currentTarget.value = ""; drawBoard(); } });

  // ---------- 시작 ----------
  (async () => {
    // 예전 방식(평문 저장)의 흔적 정리
    try { localStorage.removeItem("naeseon-admin-conn"); sessionStorage.removeItem("naeseon-admin-conn"); } catch { /* noop */ }
    updateEnabled();
    const s0 = session.get();
    if (s0 && s0.token) {
      try { await enterApp(s0); return; } catch { session.clear(); }
    }
    const g = guessRepo();
    $("#ghOwner").value = g.owner;
    $("#ghRepo").value = g.repo;
    showGate(lockStore.get() ? "pin" : "setup");
  })();
})();
