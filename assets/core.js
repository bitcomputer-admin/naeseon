/* 사내 내선표 — 공용 코드 (열람/관리 페이지 공통) */
(function (global) {
  "use strict";

  const DATA_PATH = "data.json";
  /** 강조할 책임자 직급 */
  const HEAD_RANKS = new Set(["회장", "부회장", "사장", "부사장", "전무", "상무", "이사", "본부장",
    "소장", "센터장", "지사장", "실장", "부장", "팀장"]);
  const COLS = 5;

  // ---------- 작은 도구들 ----------
  const $ = (s, root = document) => root.querySelector(s);

  function el(tag, props, ...kids) {
    const n = document.createElement(tag);
    if (props) {
      for (const [k, v] of Object.entries(props)) {
        if (v === undefined || v === null || v === false) continue;
        if (k === "class") n.className = v;
        else if (k === "text") n.textContent = v;
        else if (k === "dataset") Object.assign(n.dataset, v);
        else if (k.startsWith("on")) n.addEventListener(k.slice(2), v);
        else n.setAttribute(k, v === true ? "" : String(v));
      }
    }
    for (const c of kids.flat()) if (c !== null && c !== undefined && c !== false) n.append(c);
    return n;
  }

  const clean = (v) => String(v ?? "").replace(/[ \t ]+/g, " ").trim();
  const cleanMultiline = (v) => String(v ?? "").split("\n").map((l) => l.replace(/[ \t ]+/g, " ").trimEnd()).join("\n").trim();
  const normExt = (v) => clean(v).replace(/[\s-]/g, "");
  const normText = (v) => clean(v).toLowerCase().replace(/\s/g, "");
  const uid = () => Math.random().toString(16).slice(2, 10);

  function fmtDateTime(iso) {
    if (!iso) return "";
    const d = new Date(iso);
    if (isNaN(d)) return "";
    const p = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}.${p(d.getMonth() + 1)}.${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`;
  }
  function yearMonth(iso) {
    const d = iso ? new Date(iso) : new Date();
    const v = isNaN(d) ? new Date() : d;
    return `${v.getFullYear()}.${String(v.getMonth() + 1).padStart(2, "0")}`;
  }

  // ---------- 데이터 ----------
  function emptyData() {
    return {
      version: 1,
      title: "조직도 및 내선표",
      updated: null,
      top: [{ name: "", style: "blue", span: COLS }],
      columns: Array.from({ length: COLS }, () => []),
      history: [],
    };
  }

  const STYLES = ["blue", "black", "green", "gray"];

  function normalize(raw) {
    const d = raw && typeof raw === "object" ? raw : {};
    const out = emptyData();
    if (typeof d.title === "string" && d.title.trim()) out.title = d.title.trim();
    out.updated = typeof d.updated === "string" ? d.updated : null;
    if (Array.isArray(d.top) && d.top.length) {
      out.top = d.top.map((t) => ({
        name: clean(t && t.name),
        style: STYLES.includes(t && t.style) ? t.style : "blue",
        span: Math.max(1, Math.min(COLS, parseInt(t && t.span, 10) || 1)),
      }));
    }
    const cols = Array.isArray(d.columns) ? d.columns : [];
    out.columns = Array.from({ length: COLS }, (_, i) => (Array.isArray(cols[i]) ? cols[i] : []).map(normBlock).filter(Boolean));
    out.history = Array.isArray(d.history) ? d.history.filter((h) => h && typeof h === "object").slice(-500) : [];
    return out;
  }

  function normBlock(b) {
    if (!b || typeof b !== "object") return null;
    const id = clean(b.id) || uid();
    if (b.type === "division") return { id, type: "division", name: clean(b.name), style: STYLES.includes(b.style) ? b.style : "blue" };
    if (b.type === "note") return { id, type: "note", text: cleanMultiline(b.text) };
    if (b.type === "team") {
      return {
        id, type: "team", name: clean(b.name),
        parts: (Array.isArray(b.parts) ? b.parts : []).filter((p) => p && typeof p === "object").map((p) => ({
          id: clean(p.id) || uid(),
          label: clean(p.label),
          sub: clean(p.sub),
          members: (Array.isArray(p.members) ? p.members : []).filter((m) => m && clean(m.name)).map((m) => ({
            id: clean(m.id) || uid(),
            name: clean(m.name),
            position: clean(m.position),
            ext: clean(m.ext),
          })),
        })),
      };
    }
    return null;
  }

  async function loadData() {
    const res = await fetch(`${DATA_PATH}?t=${Date.now()}`, { cache: "no-store" });
    if (res.status === 404) return emptyData();
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return normalize(await res.json());
  }

  /** 각 열이 속한 상단 본부 이름 (예: 2·3열 → 의료정보 사업본부) */
  function topForColumn(data, ci) {
    let c = 0;
    for (const t of data.top) {
      if (ci < c + t.span) return t;
      c += t.span;
    }
    return null;
  }

  /** 모든 파트를 순서대로: [{col, team, part, context, path}] */
  function listParts(data) {
    const out = [];
    data.columns.forEach((blocks, ci) => {
      const top = topForColumn(data, ci);
      let context = top ? top.name : "";
      for (const b of blocks) {
        if (b.type === "division") context = b.name;
        if (b.type !== "team") continue;
        for (const p of b.parts) {
          const pieces = [context, b.name, p.label].filter(Boolean);
          out.push({ col: ci, team: b, part: p, context, path: pieces.join(" › ") || `${ci + 1}열` });
        }
      }
    });
    return out;
  }

  function listMembers(data) {
    const out = [];
    for (const info of listParts(data)) {
      info.part.members.forEach((m, i) => out.push({ ...info, member: m, index: i }));
    }
    return out;
  }

  function findMember(data, id) {
    return listMembers(data).find((x) => x.member.id === id) || null;
  }
  function findPart(data, id) {
    return listParts(data).find((x) => x.part.id === id) || null;
  }
  function findBlock(data, id) {
    for (let ci = 0; ci < data.columns.length; ci++) {
      const i = data.columns[ci].findIndex((b) => b.id === id);
      if (i >= 0) return { col: ci, index: i, block: data.columns[ci][i] };
    }
    return null;
  }

  // ---------- 화면 그리기 ----------
  /**
   * opts.onMember(id)  : 관리자 페이지에서 사람 클릭 시
   * opts.highlight     : 강조할 member id
   */
  function renderBoard(root, data, opts = {}) {
    root.textContent = "";
    const topRow = el("div", { class: "top-row" });
    for (const t of data.top) {
      topRow.append(el("div", { class: `div-bar s-${t.style}`, style: `grid-column: span ${t.span}`, text: t.name }));
    }
    root.append(topRow);

    const grid = el("div", { class: "cols" });
    data.columns.forEach((blocks, ci) => {
      const col = el("div", { class: "col" });
      const top = topForColumn(data, ci);
      if (top) col.append(el("div", { class: `div-bar col-top s-${top.style}`, text: top.name }));
      for (const b of blocks) col.append(renderBlock(b, opts));
      grid.append(col);
    });
    root.append(grid);
  }

  function renderBlock(b, opts) {
    if (b.type === "division") return el("div", { class: `div-bar s-${b.style}`, text: b.name });
    if (b.type === "note") return el("div", { class: "note", text: b.text });
    const team = el("section", { class: "team" });
    if (b.name) team.append(el("h3", { class: "team-h", text: b.name }));
    const tbody = el("tbody");
    for (const p of b.parts) {
      const rows = Math.max(1, p.members.length);
      const lab = el("td", { class: "lab", rowspan: rows },
        p.label ? el("span", { class: "lab-t", text: p.label }) : null,
        p.sub ? el("span", { class: "lab-s", text: p.sub.replace(/\s*\/\s*/g, "\n") }) : null);
      if (!p.members.length) {
        tbody.append(el("tr", { class: "empty-row" }, lab, el("td", { class: "nm" }), el("td", { class: "ps" }), el("td", { class: "ex" })));
        continue;
      }
      p.members.forEach((m, i) => {
        const tr = el("tr", { dataset: { id: m.id } });
        if (opts.onMember) {
          tr.classList.add("clickable");
          tr.tabIndex = 0;
          tr.title = "클릭해서 수정·퇴사 처리";
          tr.addEventListener("click", () => opts.onMember(m.id));
          tr.addEventListener("keydown", (e) => { if (e.key === "Enter") opts.onMember(m.id); });
        }
        if (opts.highlight && opts.highlight === m.id) tr.classList.add("hl");
        if (HEAD_RANKS.has(m.position)) tr.classList.add("head");
        if (i === 0) tr.append(lab);
        tr.append(el("td", { class: "nm", text: m.name }), el("td", { class: "ps", text: m.position }), el("td", { class: "ex", text: m.ext }));
        tbody.append(tr);
      });
    }
    team.append(el("table", { class: "tbl" }, tbody));
    return team;
  }

  /** 검색: 이름·직급·내선·부서 */
  function search(data, q) {
    const nq = normText(q);
    if (!nq) return [];
    const digits = normExt(q);
    return listMembers(data).filter(({ member: m, path, team, part }) => {
      if (normText(m.name).includes(nq)) return true;
      if (/^\d+$/.test(digits) && normExt(m.ext).includes(digits)) return true;
      if (normText(m.position) === nq) return true;
      return normText(path).includes(nq) || normText(part.sub).includes(nq) || normText(team.name).includes(nq);
    });
  }

  function renderResults(root, results, opts = {}) {
    root.textContent = "";
    if (!results.length) {
      root.append(el("p", { class: "no-result", text: "검색 결과가 없습니다." }));
      return;
    }
    root.append(el("p", { class: "result-count", text: `검색 결과 ${results.length}명` }));
    const list = el("div", { class: "results" });
    for (const r of results) {
      const card = el("div", { class: "result" + (opts.onMember ? " clickable" : "") },
        el("div", { class: "r-main" },
          el("span", { class: "r-name", text: r.member.name }),
          r.member.position ? el("span", { class: "r-pos", text: r.member.position }) : null),
        el("div", { class: "r-path", text: r.path + (r.part.sub ? ` (${r.part.sub})` : "") }),
        el("div", { class: "r-ext", text: r.member.ext || "—" }));
      if (opts.onMember) card.addEventListener("click", () => opts.onMember(r.member.id));
      list.append(card);
    }
    root.append(list);
  }

  function countMembers(data) {
    return listMembers(data).length;
  }

  global.Naeseon = {
    $, el, clean, cleanMultiline, normExt, normText, uid, fmtDateTime, yearMonth,
    emptyData, normalize, loadData, topForColumn, listParts, listMembers,
    findMember, findPart, findBlock, renderBoard, search, renderResults, countMembers,
    DATA_PATH, COLS, STYLES,
  };
})(window);
