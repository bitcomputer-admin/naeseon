/* 내선표 → 엑셀(기존 양식과 같은 5열 조직도 배치) */
(function (g) {
  "use strict";

  const FILL = {
    blue: "FF0070C0",
    black: "FF000000",
    green: "FF375623",
    gray: "FF808080",
    team: "FFF2F2F2",
  };
  const FONT = "돋움";
  const thin = { style: "thin", color: { argb: "FF000000" } };
  const BORDER = { top: thin, left: thin, bottom: thin, right: thin };
  const CENTER = { horizontal: "center", vertical: "middle", wrapText: true };

  function yearMonth(iso) {
    const d = iso ? new Date(iso) : new Date();
    const v = isNaN(d) ? new Date() : d;
    return `${v.getFullYear()}.${String(v.getMonth() + 1).padStart(2, "0")}`;
  }

  function estimateRows(text, charsPerLine) {
    return String(text || "").split("\n").reduce((n, line) => n + Math.max(1, Math.ceil(line.length / charsPerLine)), 0);
  }

  function build(ExcelJS, data) {
    const wb = new ExcelJS.Workbook();
    wb.creator = "사내 내선표";
    const ws = wb.addWorksheet("내선표", { views: [{ showGridLines: false }] });

    const widths = [0.63];
    for (let i = 0; i < 5; i++) widths.push(5.63, 7.5, 4.63, 4.38);
    widths.push(1);
    ws.columns = widths.map((w) => ({ width: w }));

    const style = (cell, o = {}) => {
      cell.font = { name: o.fontName || FONT, size: o.size || 8, bold: !!o.bold, color: { argb: o.color || "FF000000" } };
      cell.alignment = CENTER;
      if (o.fill) cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: o.fill } };
    };
    const merge = (r1, c1, r2, c2) => { if (r1 !== r2 || c1 !== c2) ws.mergeCells(r1, c1, r2, c2); };

    // 1행: 제목
    merge(1, 2, 1, 21);
    ws.getCell(1, 2).value = `${data.title || "조직도 및 내선표"} (${yearMonth(data.updated)})`;
    style(ws.getCell(1, 2), { bold: true, size: 11, fontName: "맑은 고딕" });
    ws.getRow(1).height = 15.75;

    // 2행: 상단 본부
    let c = 2;
    for (const t of data.top) {
      const c2 = c + t.span * 4 - 1;
      merge(2, c, 2, c2);
      ws.getCell(2, c).value = t.name;
      style(ws.getCell(2, c), { bold: true, fill: FILL[t.style] || FILL.blue, color: "FFFFFFFF" });
      c = c2 + 1;
    }

    let maxRow = 2;
    data.columns.forEach((blocks, gi) => {
      const L = 2 + gi * 4, NM = L + 1, PS = L + 2, EX = L + 3;
      let r = 3;
      for (const b of blocks) {
        if (b.type === "division") {
          merge(r, L, r, EX);
          ws.getCell(r, L).value = b.name;
          style(ws.getCell(r, L), { bold: true, fill: FILL[b.style] || FILL.blue, color: "FFFFFFFF" });
          r += 1;
        } else if (b.type === "note") {
          const rows = estimateRows(b.text, 24);
          merge(r, L, r + rows - 1, EX);
          ws.getCell(r, L).value = b.text;
          style(ws.getCell(r, L));
          r += rows;
        } else if (b.type === "team") {
          if (b.name) {
            merge(r, L, r, EX);
            ws.getCell(r, L).value = b.name;
            style(ws.getCell(r, L), { bold: true, fill: FILL.team });
            r += 1;
          }
          for (const p of b.parts) {
            const subText = p.sub ? String(p.sub).split(" / ").map((x) => x.replace(/(\d)-/g, "$1\n-")).join("\n\n") : "";
            const label = [String(p.label || "").replace(/ /g, "\n"), subText].filter(Boolean).join("\n\n");
            const lines = label ? label.split("\n").length : 0;
            const n = Math.max(1, p.members.length, Math.ceil(lines * 0.75));
            merge(r, L, r + n - 1, L);
            ws.getCell(r, L).value = label || null;
            style(ws.getCell(r, L));
            p.members.forEach((m, i) => {
              const row = r + i;
              ws.getCell(row, NM).value = m.name;
              ws.getCell(row, PS).value = m.position || null;
              ws.getCell(row, EX).value = /^\d{1,9}$/.test(m.ext) ? Number(m.ext) : (m.ext || null);
              [NM, PS, EX].forEach((col) => style(ws.getCell(row, col)));
            });
            for (let i = p.members.length; i < n; i++) [NM, PS, EX].forEach((col) => style(ws.getCell(r + i, col)));
            r += n;
          }
        }
      }
      maxRow = Math.max(maxRow, r - 1);
    });

    for (let r = 2; r <= maxRow; r++) {
      ws.getRow(r).height = 15;
      for (let col = 2; col <= 21; col++) {
        const cell = ws.getCell(r, col);
        cell.border = BORDER;
        if (!cell.font || !cell.font.name) style(cell);
      }
    }

    ws.pageSetup = {
      paperSize: 9, orientation: "portrait",
      fitToPage: true, fitToWidth: 1, fitToHeight: 1,
      horizontalCentered: true,
      margins: { left: 0.12, right: 0.12, top: 0.12, bottom: 0.12, header: 0, footer: 0 },
      printArea: `A1:V${maxRow}`,
    };
    return wb;
  }

  function fileName(data) {
    return `${yearMonth(data.updated)}월_사내내선표.xlsx`;
  }

  g.NaeseonExcel = { build, fileName };
})(typeof window !== "undefined" ? window : globalThis);
