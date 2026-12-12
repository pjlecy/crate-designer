/**
 * Zero-dependency inline SVG generators for lumber stick cutting & sheet nesting diagrams.
 */
const SVG_NS = "http://www.w3.org/2000/svg";

function fmt(n) {
  const num = Number(n);
  if (!Number.isFinite(num)) return "0";
  const r = Math.round(num * 10000) / 10000;
  return String(r);
}

function el(tag, attrs = {}, text = "") {
  const node = document.createElementNS(SVG_NS, tag);
  for (const [k, v] of Object.entries(attrs)) {
    node.setAttribute(k, String(v));
  }
  if (text) node.textContent = text;
  return node;
}

export function groupLumberBoards(boards) {
  const groups = [];
  const byKey = new Map();
  (boards || []).forEach((brd, idx) => {
    const cuts = Array.isArray(brd.cuts) ? brd.cuts : [];
    const sig = `${fmt(brd.stock_len_in)}|${cuts.map(fmt).join(",")}`;
    let grp = byKey.get(sig);
    if (!grp) {
      grp = { count: 0, startIdx: idx + 1, endIdx: idx + 1, brd };
      byKey.set(sig, grp);
      groups.push(grp);
    }
    grp.count += 1;
    grp.endIdx = idx + 1;
  });
  return groups;
}

export function renderLumberDiagrams(container, lumberNest, kerfIn = 0.125, opts = {}) {
  container.innerHTML = "";
  if (opts.failed) {
    const p = document.createElement("p");
    p.className = "diag-empty";
    p.textContent = "Fix design or validation errors to generate the lumber cutting plan.";
    container.appendChild(p);
    return;
  }

  const entries = Object.entries(lumberNest || {});
  if (!entries.length) {
    const p = document.createElement("p");
    p.className = "diag-empty";
    p.textContent = "No lumber cuts required.";
    container.appendChild(p);
    return;
  }

  const rawKerf = Number(kerfIn);
  const kerf = Number.isFinite(rawKerf) ? Math.max(0, rawKerf) : 0.125;
  const groupIdentical = opts.groupIdentical !== false;

  let totalBoards = 0;
  let totalBf = 0;
  let totalStockIn = 0;
  let totalCutIn = 0;
  let totalUnplaced = 0;
  for (const [, res] of entries) {
    totalBoards += Number(res.total_boards || 0);
    totalBf += Number(res.board_feet || 0);
    for (const brd of res.boards || []) {
      totalStockIn += Number(brd.stock_len_in || 0);
      for (const c of brd.cuts || []) {
        totalCutIn += Number(c || 0);
      }
    }
    for (const exc of res.exceeds_cuts || []) {
      totalUnplaced += Number(exc[2] || 0);
    }
  }

  const overallYield = totalStockIn > 0 ? (totalCutIn / totalStockIn) * 100 : 0;
  const summary = document.createElement("div");
  summary.className = "diag-summary";
  let sumTxt = `Total: ${totalBoards} stock board${totalBoards === 1 ? "" : "s"} · ${totalBf.toFixed(1)} BF · Cut yield: ${totalStockIn > 0 ? overallYield.toFixed(1) + "%" : "—"} · Kerf: ${fmt(kerf)}"`;
  if (totalUnplaced > 0) {
    sumTxt += ` · ${totalUnplaced} unplaced cut${totalUnplaced === 1 ? "" : "s"} exceed active stock`;
  }
  summary.textContent = sumTxt;
  container.appendChild(summary);

  for (const [profile, res] of entries) {
    const boards = res.boards || [];
    const exceeds = res.exceeds_cuts || [];
    const card = document.createElement("div");
    card.className = exceeds.length ? "diag-card diag-card-warn" : "diag-card";

    const profWastePct = Number(res.waste_pct || 0) * 100;
    const hdrRow = document.createElement("div");
    hdrRow.className = "diag-hdr-row";
    const hdr = document.createElement("h4");
    hdr.textContent = `${profile} — ${res.total_boards} board${res.total_boards === 1 ? "" : "s"} · ${Number(res.board_feet || 0).toFixed(1)} BF · ${profWastePct.toFixed(1)}% waste`;
    hdrRow.appendChild(hdr);

    const badges = document.createElement("span");
    badges.className = "diag-badges";
    if (res.method) {
      const mb = document.createElement("span");
      mb.className = "diag-badge";
      mb.textContent = res.method;
      badges.appendChild(mb);
    }
    if (exceeds.length) {
      const wb = document.createElement("span");
      wb.className = "diag-badge-warn";
      wb.textContent = `${exceeds.reduce((s, e) => s + Number(e[2] || 0), 0)} unplaced`;
      badges.appendChild(wb);
    }
    hdrRow.appendChild(badges);
    card.appendChild(hdrRow);

    if (exceeds.length) {
      const warn = document.createElement("div");
      warn.className = "diag-warn";
      const title = document.createElement("strong");
      title.textContent = "Cuts exceeding active stock length (not nested):";
      warn.appendChild(title);
      const ul = document.createElement("ul");
      for (const [desc, cutLen, qty] of exceeds) {
        const li = document.createElement("li");
        li.textContent = `${qty}× ${desc} (${fmt(cutLen)}")`;
        ul.appendChild(li);
      }
      warn.appendChild(ul);
      card.appendChild(warn);
    }

    if (!boards.length) {
      container.appendChild(card);
      continue;
    }

    const displayRows = groupIdentical
      ? groupLumberBoards(boards)
      : boards.map((brd, idx) => ({ count: 1, startIdx: idx + 1, endIdx: idx + 1, brd }));

    const maxLen = Math.max(96, ...displayRows.map((row) => Number(row.brd.stock_len_in || 96)));
    const rowH = 26;
    const gap = 8;
    const padL = 96;
    const padR = 132;
    const drawW = 600;
    const totalW = padL + drawW + padR;
    const totalH = Math.max(40, displayRows.length * (rowH + gap) + 10);
    const scale = drawW / maxLen;

    const svg = el("svg", {
      viewBox: `0 0 ${totalW} ${totalH}`,
      class: "diag-svg",
      role: "img",
      "aria-label": `${profile} lumber cutting plan`,
    });

    displayRows.forEach((row, rIdx) => {
      const brd = row.brd;
      const y = 6 + rIdx * (rowH + gap);
      const stockLen = Number(brd.stock_len_in || 0);
      const stockPx = stockLen * scale;
      const rowLabel = row.count > 1
        ? `${row.count}× (${fmt(stockLen)}")`
        : `#${row.startIdx} (${fmt(stockLen)}")`;

      svg.appendChild(el("text", { x: 4, y: y + 17, "font-size": 11, fill: "currentColor", "font-weight": 700 }, rowLabel));
      svg.appendChild(el("rect", {
        x: padL, y, width: stockPx, height: rowH, rx: 3,
        fill: "#efeade", stroke: "#8c7d65", "stroke-width": 1,
      }));

      let cursor = 0;
      const cuts = brd.cuts || [];
      cuts.forEach((cutLen, cIdx) => {
        const cx = padL + cursor * scale;
        const cw = Math.max(0.5, Number(cutLen) * scale);
        const hasTrailingKerf = kerf > 0 && (cIdx < cuts.length - 1 || Number(brd.remnant_in || 0) > 0.0001);
        const kerfSuffix = hasTrailingKerf ? ` (+ ${fmt(kerf)}" kerf)` : "";
        const rect = el("rect", {
          x: cx, y: y + 1, width: cw, height: rowH - 2,
          fill: cIdx % 2 === 0 ? "#c77d24" : "#a35f14", stroke: "#fff", "stroke-width": 0.7,
        });
        const boardRef = row.count > 1 ? `Boards #${row.startIdx}–#${row.endIdx}` : `Board #${row.startIdx}`;
        rect.appendChild(el("title", {}, `${profile} ${boardRef}: Cut ${fmt(cutLen)}"${kerfSuffix}`));
        svg.appendChild(rect);

        if (kerf > 0 && cIdx < cuts.length - 1) {
          const kx = padL + (cursor + Number(cutLen)) * scale;
          const kw = Math.max(0.8, kerf * scale);
          svg.appendChild(el("rect", {
            x: kx, y: y + 1, width: kw, height: rowH - 2,
            fill: "#3b2f2f", "fill-opacity": 0.65, "pointer-events": "none",
          }));
        }

        const cutLbl = `${fmt(cutLen)}"`;
        if (cw >= cutLbl.length * 6.2 + 8) {
          svg.appendChild(el("text", {
            x: cx + cw / 2, y: y + 17, "font-size": 10, "text-anchor": "middle",
            fill: "#ffffff", "font-weight": 700, "pointer-events": "none",
          }, cutLbl));
        }
        cursor += Number(cutLen) + kerf;
      });

      const wastePct = stockLen > 0 ? (Number(brd.remnant_in || 0) / stockLen) * 100 : 0;
      svg.appendChild(el("text", {
        x: padL + stockPx + 8, y: y + 17, "font-size": 11, fill: "currentColor",
      }, `rem ${fmt(brd.remnant_in)}" (${wastePct.toFixed(0)}%)`));
    });

    card.appendChild(svg);
    container.appendChild(card);
  }
}

export function renderSheetDiagrams(container, panelNest, opts = {}) {
  container.innerHTML = "";
  if (opts.failed) {
    const p = document.createElement("p");
    p.className = "diag-empty";
    p.textContent = "Fix design or validation errors to generate the sheet nesting plan.";
    container.appendChild(p);
    return;
  }

  const entries = Object.entries(panelNest || {});
  if (!entries.length) {
    const p = document.createElement("p");
    p.className = "diag-empty";
    p.textContent = "No sheathing sheets required (open crate / pallet only).";
    container.appendChild(p);
    return;
  }

  const rawKerf = Number(opts.kerfIn);
  const kerf = Number.isFinite(rawKerf) ? Math.max(0, rawKerf) : 0.125;

  let totalSheets = 0;
  let totalArea = 0;
  let totalUsedArea = 0;
  let totalUnplaced = 0;
  for (const [, res] of entries) {
    for (const sh of res.sheets || []) {
      totalSheets += 1;
      totalArea += Number(sh.sheet_w_in || 0) * Number(sh.sheet_h_in || 0);
      totalUsedArea += Number(sh.used_area_in2 || 0);
    }
    for (const unp of res.unplaced_cuts || []) {
      totalUnplaced += Number(unp[3] || 0);
    }
  }

  const sheetYield = totalArea > 0 ? (totalUsedArea / totalArea) * 100 : 0;
  const sheetWaste = totalArea > 0 ? Math.max(0, 100 - sheetYield) : 0;
  const summary = document.createElement("div");
  summary.className = "diag-summary";
  let sumTxt = totalArea > 0
    ? `Total: ${totalSheets} sheet${totalSheets === 1 ? "" : "s"} · Overall yield: ${sheetYield.toFixed(1)}% · Waste: ${sheetWaste.toFixed(1)}% · Kerf: ${fmt(kerf)}"`
    : `Total: 0 sheets · Kerf: ${fmt(kerf)}"`;
  if (totalUnplaced > 0) {
    sumTxt += ` · ${totalUnplaced} unplaced panel${totalUnplaced === 1 ? "" : "s"} fit no active stock sheet`;
  }
  summary.textContent = sumTxt;
  container.appendChild(summary);

  const palette = ["#c77d24", "#a35f14", "#2b6cb0", "#1f7a6d", "#6b5ca5", "#b85028"];

  for (const [mat, res] of entries) {
    const unplaced = res.unplaced_cuts || [];
    if (unplaced.length) {
      const warnCard = document.createElement("div");
      warnCard.className = "diag-card diag-card-warn";
      const hdr = document.createElement("h4");
      hdr.textContent = `${mat} — Unplaced Panels`;
      warnCard.appendChild(hdr);
      const warn = document.createElement("div");
      warn.className = "diag-warn";
      const title = document.createElement("strong");
      title.textContent = "No active stock sheet fits these panel cuts:";
      warn.appendChild(title);
      const ul = document.createElement("ul");
      for (const [desc, wIn, hIn, qty] of unplaced) {
        const li = document.createElement("li");
        li.textContent = `${qty}× ${desc} (${fmt(wIn)}" × ${fmt(hIn)}")`;
        ul.appendChild(li);
      }
      warn.appendChild(ul);
      warnCard.appendChild(warn);
      container.appendChild(warnCard);
    }

    for (const sh of res.sheets || []) {
      const card = document.createElement("div");
      card.className = "diag-card";
      const shW = Math.max(1, Number(sh.sheet_w_in || 0));
      const shH = Math.max(1, Number(sh.sheet_h_in || 0));
      const area = Math.max(1, shW * shH);
      const wastePct = (Number(sh.remnant_in2 || 0) / area) * 100;

      const hdrRow = document.createElement("div");
      hdrRow.className = "diag-hdr-row";
      const hdr = document.createElement("h4");
      hdr.textContent = `${mat} — Sheet #${sh.sheet_no} (${fmt(shW)}" × ${fmt(shH)}") · ${wastePct.toFixed(1)}% waste`;
      hdrRow.appendChild(hdr);

      const badges = document.createElement("span");
      badges.className = "diag-badges";
      if (res.method) {
        const mb = document.createElement("span");
        mb.className = "diag-badge";
        mb.textContent = res.method;
        badges.appendChild(mb);
      }
      if (res.lock_relaxed) {
        const lb = document.createElement("span");
        lb.className = "diag-badge-warn";
        lb.textContent = "Strong-axis lock relaxed";
        lb.title = "Panel did not fit under grain lock; rotated to fit sheet";
        badges.appendChild(lb);
      }
      hdrRow.appendChild(badges);
      card.appendChild(hdrRow);

      const padL = 26;
      const padT = 20;
      const padR = 14;
      const padB = 20;
      const scale = Math.min(340 / shW, 260 / shH);
      const drawW = shW * scale;
      const drawH = shH * scale;
      const svgW = drawW + padL + padR;
      const svgH = drawH + padT + padB;

      const svg = el("svg", {
        viewBox: `0 0 ${svgW} ${svgH}`,
        class: "diag-svg sheet-svg",
        role: "img",
        "aria-label": `${mat} Sheet ${sh.sheet_no}`,
      });

      // Outer sheet + top/left dimension ticks + strong-axis grain hint
      svg.appendChild(el("text", {
        x: padL + drawW / 2, y: 13, "font-size": 10, "text-anchor": "middle",
        fill: "#374151", "font-weight": 700,
      }, `${fmt(shW)}"`));
      svg.appendChild(el("text", {
        x: 12, y: padT + drawH / 2, "font-size": 10, "text-anchor": "middle",
        fill: "#374151", "font-weight": 700,
        transform: `rotate(-90 12 ${padT + drawH / 2})`,
      }, `${fmt(shH)}"`));

      svg.appendChild(el("rect", {
        x: padL, y: padT, width: drawW, height: drawH,
        fill: "#efeade", stroke: "#7f9db9", "stroke-width": 1.5,
      }));

      const axisTxt = shW >= shH ? "Strong axis (sheet length) →" : "↑ Strong axis (sheet length)";
      svg.appendChild(el("text", {
        x: padL + drawW / 2, y: padT + drawH + 13, "font-size": 9, "text-anchor": "middle",
        fill: "#64748b",
      }, axisTxt));

      const cuts = sh.cuts || [];
      cuts.forEach((cut, idx) => {
        const cx = padL + Number(cut.x_in || 0) * scale;
        const cy = padT + Number(cut.y_in || 0) * scale;
        const cw = Math.max(1, Number(cut.w_in || 0) * scale);
        const ch = Math.max(1, Number(cut.h_in || 0) * scale);
        const color = palette[idx % palette.length];
        const rect = el("rect", {
          x: cx, y: cy, width: cw, height: ch,
          fill: color, "fill-opacity": 0.85, stroke: "#1f2937", "stroke-width": 0.9,
        });
        rect.appendChild(el("title", {}, `#${idx + 1} ${cut.desc} · ${fmt(cut.w_in)}" × ${fmt(cut.h_in)}" @ (${fmt(cut.x_in)}, ${fmt(cut.y_in)})`));
        svg.appendChild(rect);

        const dimTxt = `${fmt(cut.w_in)}×${fmt(cut.h_in)}`;
        const maxDescChars = Math.max(4, Math.floor((cw - 10) / 5.6));
        const rawLabel = `#${idx + 1} ${cut.desc}`;
        const descTxt = rawLabel.length > maxDescChars ? `${rawLabel.slice(0, Math.max(3, maxDescChars - 1))}…` : rawLabel;

        if (cw >= 64 && ch >= 28 && cw >= dimTxt.length * 5.6 + 8) {
          svg.appendChild(el("text", {
            x: cx + cw / 2, y: cy + ch / 2 - 2, "font-size": 9.5, "text-anchor": "middle",
            fill: "#ffffff", "font-weight": 700, "pointer-events": "none",
          }, descTxt));
          svg.appendChild(el("text", {
            x: cx + cw / 2, y: cy + ch / 2 + 9, "font-size": 9, "text-anchor": "middle",
            fill: "#ffffff", "pointer-events": "none",
          }, dimTxt));
        } else if (cw >= 22 && ch >= 13) {
          svg.appendChild(el("text", {
            x: cx + cw / 2, y: cy + ch / 2 + 3.5, "font-size": 9, "text-anchor": "middle",
            fill: "#ffffff", "font-weight": 700, "pointer-events": "none",
          }, `#${idx + 1}`));
        }
      });

      card.appendChild(svg);

      if (cuts.length) {
        const list = document.createElement("div");
        list.className = "sheet-cut-list";
        cuts.forEach((cut, idx) => {
          const item = document.createElement("div");
          item.className = "sheet-cut-item";
          const sw = document.createElement("span");
          sw.className = "cut-swatch";
          sw.style.background = palette[idx % palette.length];
          item.appendChild(sw);

          const label = document.createElement("span");
          label.textContent = `#${idx + 1} ${cut.desc}`;
          item.appendChild(label);

          const dim = document.createElement("span");
          dim.className = "sheet-cut-dim";
          dim.textContent = `${fmt(cut.w_in)}" × ${fmt(cut.h_in)}" @ (${fmt(cut.x_in)}, ${fmt(cut.y_in)})`;
          item.appendChild(dim);
          list.appendChild(item);
        });
        card.appendChild(list);
      }

      container.appendChild(card);
    }
  }
}
