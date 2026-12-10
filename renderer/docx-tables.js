'use strict';
// Word tables in Edit, as in Word and Google Docs: Tab and Shift+Tab move between cells (Tab in the last cell adds a
// row), selecting across cells highlights them, cell colour and border colour, merge and unmerge cells, dragging
// column and row borders to resize, a right-click menu, and pasting tables (from Doc Studio, Word, Excel or a web
// page) as real Word tables. Changes to the table itself are structural edits (applied to the XML, then redrawn);
// the cells involved are found through their paragraphs (data-dd-mark).

(() => {
  const E = DocxEditor.Editor.prototype;
  const { W } = DocxEditor;
  const TCPR_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark', 'headers', 'cellIns', 'cellDel', 'cellMerge', 'tcPrChange'];
  const TRPR_ORDER = ['cnfStyle', 'divId', 'gridBefore', 'gridAfter', 'wBefore', 'wAfter', 'cantSplit', 'trHeight', 'tblHeader', 'tblCellSpacing', 'jc', 'hidden', 'ins', 'del', 'trPrChange'];
  const PX = 15; // twips per CSS pixel

  // ---------------------------------------------------------------- cells on screen

  // (Not the rows the page layout adds: a gap where the table carries on to the next page, and its repeated headings.)
  const ownCells = (table) => [...table.querySelectorAll('td, th')].filter((c) => c.closest('table') === table && !c.closest('.dd-layout'));
  E.cellAt = function (node) {
    const el = node && (node.nodeType === 1 ? node : node.parentElement);
    const td = el && el.closest('td, th');
    return td && this.stage && this.stage.contains(td) && td.closest('article') && !td.closest('.dd-layout') ? td : null;
  };
  // The cells the selection covers (more than one when it runs across cells of one table), else the caret's cell.
  E.selectedCells = function () {
    const sel = getSelection();
    if (!sel.rangeCount) return [];
    const r = sel.getRangeAt(0);
    const a = this.cellAt(r.startContainer), b = this.cellAt(r.endContainer);
    if (!a) return [];
    if (!b || a === b || a.closest('table') !== b.closest('table')) return [a];
    // The rectangle between the two cells, as in Word.
    const table = a.closest('table');
    const pos = (td) => { const tr = td.parentElement; return { row: [...tr.parentElement.children].indexOf(tr), col: [...tr.children].filter((c) => c.closest('table') === table).indexOf(td) }; };
    const pa = pos(a), pb = pos(b);
    const r1 = Math.min(pa.row, pb.row), r2 = Math.max(pa.row, pb.row), c1 = Math.min(pa.col, pb.col), c2 = Math.max(pa.col, pb.col);
    return ownCells(table).filter((td) => { const p = pos(td); return p.row >= r1 && p.row <= r2 && p.col >= c1 && p.col <= c2; });
  };
  // Show selected cells as selected (the browser only highlights the text).
  E.paintCellSelection = function () {
    if (!this.stage) return;
    const cells = this.selectedCells();
    const many = cells.length > 1 ? new Set(cells) : new Set();
    this.stage.querySelectorAll('.dd-cell-sel').forEach((td) => { if (!many.has(td)) td.classList.remove('dd-cell-sel'); });
    for (const td of many) td.classList.add('dd-cell-sel');
  };
  const putCaret = (node, atEnd, selectAll) => {
    const r = document.createRange();
    r.selectNodeContents(node);
    if (!selectAll) r.collapse(!atEnd);
    const area = node.closest('[contenteditable="true"]');
    if (area) area.focus({ preventScroll: true });
    getSelection().removeAllRanges();
    getSelection().addRange(r);
    (node.nodeType === 1 ? node : node.parentElement).scrollIntoView({ block: 'nearest' });
  };

  // Tab / Shift+Tab: the next or previous cell, its text selected (as in Word). Returns false outside tables.
  E.tableTab = function (back) {
    const td = this.cellAt(getSelection().anchorNode);
    if (!td) return false;
    const cells = ownCells(td.closest('table'));
    const next = cells[cells.indexOf(td) + (back ? -1 : 1)];
    if (next) {
      const p = next.querySelector('p') || next;
      putCaret(p.textContent.trim() ? next : p, false, !!p.textContent.trim());
      return true;
    }
    if (back) return true;
    // Tab in the last cell adds a row and moves into its first cell.
    this.tableOp('rowBelow').then(() => {
      const cur = this.cellAt(getSelection().anchorNode);
      const row = cur && cur.parentElement.nextElementSibling;
      const first = row && [...row.children].find((c) => c.matches('td, th'));
      if (first) putCaret(first.querySelector('p') || first, false);
    }).catch((err) => this.opts.onError && this.opts.onError(err));
    return true;
  };

  // Mark the first paragraph of each cell so the structural edit can find the cell (w:tc) in the XML.
  const markCells = (cells) => {
    for (const td of cells) { const p = td.querySelector('p[data-dd-p]'); if (p) p.dataset.ddMark = '1'; }
  };
  const tcOf = (ctx, p) => { let n = p; while (n && !ctx.isW(n, 'tc')) n = n.parentNode; return n; };
  const markedCells = (ctx) => [...new Set(ctx.marked.map((p) => tcOf(ctx, p)).filter(Boolean))];
  const tcPrOf = (ctx, tc) => { let pr = ctx.child(tc, 'tcPr'); if (!pr) { pr = ctx.wEl(tc.ownerDocument, 'tcPr'); tc.insertBefore(pr, tc.firstChild); } return pr; };
  const cellsOfRow = (ctx, tr) => ctx.kids(tr).filter((c) => ctx.isW(c, 'tc'));
  const spanOf = (ctx, tc) => { const g = ctx.child(ctx.child(tc, 'tcPr') || tc, 'gridSpan'); return g ? +g.getAttributeNS(W, 'val') || 1 : 1; };
  const gridBefore = (ctx, tr) => { const pr = ctx.child(tr, 'trPr'); const g = pr && ctx.child(pr, 'gridBefore'); return g ? +g.getAttributeNS(W, 'val') || 0 : 0; };
  const gridStart = (ctx, tc) => { let g = gridBefore(ctx, tc.parentNode); for (const c of cellsOfRow(ctx, tc.parentNode)) { if (c === tc) return g; g += spanOf(ctx, c); } return g; };
  const vMergeOf = (ctx, tc) => { const v = ctx.child(ctx.child(tc, 'tcPr') || tc, 'vMerge'); return v ? (v.getAttributeNS(W, 'val') || 'continue') : null; };
  const rowsOf = (ctx, tbl) => ctx.kids(tbl).filter((c) => ctx.isW(c, 'tr'));
  const gridCols = (ctx, tbl) => { const g = ctx.child(tbl, 'tblGrid'); return g ? ctx.kids(g).filter((c) => ctx.isW(c, 'gridCol')) : []; };
  const colW = (ctx, tbl, from, n) => gridCols(ctx, tbl).slice(from, from + n).reduce((s, c) => s + (+c.getAttributeNS(W, 'w') || 0), 0);
  const setTcW = (ctx, tc, w) => { const pr = tcPrOf(ctx, tc); ctx.child(pr, 'tcW') && pr.removeChild(ctx.child(pr, 'tcW')); if (w > 0) ctx.setOrdered(pr, ctx.wEl(tc.ownerDocument, 'tcW', { w: Math.round(w), type: 'dxa' }), TCPR_ORDER); };
  const hex = (c) => (c || '').replace('#', '').toUpperCase();

  // ---------------------------------------------------------------- cell colour and borders

  E.cellFormat = function (cells, o) {
    if (!cells.length) throw new Error('Click inside a table cell first.');
    markCells(cells);
    return this.structural((ctx) => {
      for (const tc of markedCells(ctx)) {
        const pr = tcPrOf(ctx, tc);
        const d = tc.ownerDocument;
        if ('shade' in o) {
          if (ctx.child(pr, 'shd')) pr.removeChild(ctx.child(pr, 'shd'));
          if (o.shade) ctx.setOrdered(pr, ctx.wEl(d, 'shd', { val: 'clear', color: 'auto', fill: hex(o.shade) }), TCPR_ORDER);
        }
        if ('border' in o) {
          if (ctx.child(pr, 'tcBorders')) pr.removeChild(ctx.child(pr, 'tcBorders'));
          const b = ctx.wEl(d, 'tcBorders');
          for (const side of ['top', 'left', 'bottom', 'right']) b.append(o.border ? ctx.wEl(d, side, { val: 'single', sz: o.size || 8, space: 0, color: hex(o.border) }) : ctx.wEl(d, side, { val: 'nil' }));
          ctx.setOrdered(pr, b, TCPR_ORDER);
        }
      }
    });
  };

  // ---------------------------------------------------------------- borders (styles, widths, sides)

  // o: { style: 'single'|'dashed'|'dashSmallGap'|'dotted'|'double'|'none', size (eighths of a point), color '#rrggbb',
  //      apply: 'all'|'outside'|'inside'|'top'|'bottom'|'left'|'right'|'insideH'|'insideV' }
  // Sides are of the selected cells as a block, as in Word: "outside" is the block's edge, "inside" the lines
  // between its cells.
  const TCB_ORDER = ['top', 'start', 'left', 'bottom', 'end', 'right', 'insideH', 'insideV', 'tl2br', 'tr2bl'];
  E.cellBorders = function (cells, o) {
    if (!cells.length) throw new Error('Click inside a table cell first.');
    markCells(cells);
    return this.structural((ctx) => {
      const tcs = markedCells(ctx);
      const tbl = tcs[0].parentNode.parentNode;
      const rows = rowsOf(ctx, tbl);
      const at = tcs.map((tc) => ({ tc, row: rows.indexOf(tc.parentNode), g: gridStart(ctx, tc), n: spanOf(ctx, tc) }));
      const r1 = Math.min(...at.map((x) => x.row)), r2 = Math.max(...at.map((x) => x.row));
      const g1 = Math.min(...at.map((x) => x.g)), g2 = Math.max(...at.map((x) => x.g + x.n - 1));
      const want = {
        all: ['outside', 'inside'], outside: ['outside'], inside: ['inside'], top: ['top'], bottom: ['bottom'], left: ['left'], right: ['right'], insideH: ['insideH'], insideV: ['insideV'],
      }[o.apply || 'all'];
      const on = (side) => want.includes(side) || (want.includes('outside') && ['top', 'bottom', 'left', 'right'].includes(side)) || (want.includes('inside') && ['insideH', 'insideV'].includes(side));
      const setEdge = (tc, edge) => {
        const d = tc.ownerDocument;
        const pr = tcPrOf(ctx, tc);
        let b = ctx.child(pr, 'tcBorders');
        if (!b) { b = ctx.wEl(d, 'tcBorders'); ctx.setOrdered(pr, b, TCPR_ORDER); }
        for (const old of ctx.kids(b).filter((c) => c.localName === edge || (edge === 'left' && c.localName === 'start') || (edge === 'right' && c.localName === 'end'))) b.removeChild(old);
        const el = o.style === 'none' ? ctx.wEl(d, edge, { val: 'nil' }) : ctx.wEl(d, edge, { val: o.style || 'single', sz: o.size || 4, space: 0, color: hex(o.color) || 'auto' });
        b.insertBefore(el, ctx.kids(b).find((c) => TCB_ORDER.indexOf(c.localName) > TCB_ORDER.indexOf(edge)) || null);
      };
      // The cell on the other side of an edge, so the shared line is the same from both cells (as Word writes it).
      const OPPOSITE = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' };
      const neighbour = (row, g, n, edge) => {
        if (edge === 'top' || edge === 'bottom') {
          const tr = rows[row + (edge === 'top' ? -1 : 1)];
          return tr ? cellsOfRow(ctx, tr).find((c) => gridStart(ctx, c) <= g && gridStart(ctx, c) + spanOf(ctx, c) > g) || null : null;
        }
        const cells = cellsOfRow(ctx, rows[row]);
        return cells.find((c) => (edge === 'left' ? gridStart(ctx, c) + spanOf(ctx, c) === g : gridStart(ctx, c) === g + n)) || null;
      };
      for (const { tc, row, g, n } of at) {
        // Each cell edge is either the block's outside edge on that side, or an inside line.
        const edges = { top: row === r1 ? 'top' : 'insideH', bottom: row === r2 ? 'bottom' : 'insideH', left: g === g1 ? 'left' : 'insideV', right: g + n - 1 === g2 ? 'right' : 'insideV' };
        for (const [edge, kind] of Object.entries(edges)) {
          if (!on(kind)) continue;
          setEdge(tc, edge);
          const other = neighbour(row, g, n, edge);
          if (other && !tcs.includes(other)) setEdge(other, OPPOSITE[edge]);
        }
      }
    });
  };

  // ---------------------------------------------------------------- Table Properties: row height, column width,
  // cell margins and vertical alignment of the selected cells (as Word's Table Layout tab)

  // Current values for the dialog, read from the first selected cell. Lengths in twips.
  E.tablePropsOf = function (td) {
    const p = td.querySelector('p[data-dd-p]');
    let tc = p && this.paraNode(p.dataset.ddP);
    while (tc && !isTc(tc)) tc = tc.parentNode;
    if (!tc) return null;
    const ch = (n, name) => n && [...n.childNodes].find((c) => c.nodeType === 1 && c.namespaceURI === W && c.localName === name);
    const tr = tc.parentNode;
    const ht = ch(ch(tr, 'trPr'), 'trHeight');
    const tcPr = ch(tc, 'tcPr');
    const mar = ch(tcPr, 'tcMar');
    const m = (side) => { const e = ch(mar, side) || (side === 'left' ? ch(mar, 'start') : side === 'right' ? ch(mar, 'end') : null); return e ? +e.getAttributeNS(W, 'w') || 0 : null; };
    const va = ch(tcPr, 'vAlign');
    const tw = ch(tcPr, 'tcW');
    return {
      height: ht ? +ht.getAttributeNS(W, 'val') || 0 : 0, rule: ht && ht.getAttributeNS(W, 'hRule') === 'exact' ? 'exact' : 'atLeast',
      width: tw && tw.getAttributeNS(W, 'type') === 'dxa' ? +tw.getAttributeNS(W, 'w') || 0 : Math.round(td.getBoundingClientRect().width * PX),
      margins: { top: m('top'), bottom: m('bottom'), left: m('left'), right: m('right') },
      vAlign: va ? va.getAttributeNS(W, 'val') : 'top',
    };
  };
  const isTc = (n) => n.nodeType === 1 && n.namespaceURI === W && n.localName === 'tc';
  // o: { height (twips, 0 = automatic), rule 'atLeast'|'exact', width (twips), margins { top, bottom, left, right }
  //      (twips or null = the table's default), vAlign 'top'|'center'|'bottom' }; only the keys given change.
  E.setTableProps = function (cells, o) {
    if (!cells.length) throw new Error('Click inside a table cell first.');
    markCells(cells);
    return this.structural((ctx) => {
      const tcs = markedCells(ctx);
      const d = tcs[0].ownerDocument;
      if ('height' in o) {
        for (const tr of new Set(tcs.map((tc) => tc.parentNode))) {
          let trPr = ctx.child(tr, 'trPr');
          if (!trPr) { trPr = ctx.wEl(d, 'trPr'); tr.insertBefore(trPr, ctx.kids(tr).find((c) => !ctx.isW(c, 'tblPrEx')) || null); }
          if (ctx.child(trPr, 'trHeight')) trPr.removeChild(ctx.child(trPr, 'trHeight'));
          if (o.height > 0) ctx.setOrdered(trPr, ctx.wEl(d, 'trHeight', { val: Math.round(o.height), hRule: o.rule === 'exact' ? 'exact' : 'atLeast' }), TRPR_ORDER);
        }
      }
      if (o.width > 0) {
        // The columns the cells are in take the width; the column to the right gives or takes the difference.
        const tbl = tcs[0].parentNode.parentNode;
        const cols = gridCols(ctx, tbl);
        const done = new Set();
        for (const tc of tcs) {
          const gi = gridStart(ctx, tc) + spanOf(ctx, tc) - 1;
          if (done.has(gi) || !cols[gi]) continue;
          done.add(gi);
          const cur = +cols[gi].getAttributeNS(W, 'w') || 0;
          const want = Math.max(360, Math.round(o.width) - (colW(ctx, tbl, gridStart(ctx, tc), spanOf(ctx, tc)) - cur));
          cols[gi].setAttributeNS(W, 'w:w', String(want));
          if (cols[gi + 1] && !done.has(gi + 1)) cols[gi + 1].setAttributeNS(W, 'w:w', String(Math.max(360, (+cols[gi + 1].getAttributeNS(W, 'w') || 0) - (want - cur))));
        }
        for (const row of rowsOf(ctx, tbl)) for (const c of cellsOfRow(ctx, row)) setTcW(ctx, c, colW(ctx, tbl, gridStart(ctx, c), spanOf(ctx, c)));
      }
      for (const tc of tcs) {
        const pr = tcPrOf(ctx, tc);
        if (o.margins) {
          if (ctx.child(pr, 'tcMar')) pr.removeChild(ctx.child(pr, 'tcMar'));
          const mar = ctx.wEl(d, 'tcMar');
          for (const side of ['top', 'left', 'bottom', 'right']) if (o.margins[side] != null) mar.append(ctx.wEl(d, side, { w: Math.round(o.margins[side]), type: 'dxa' }));
          if (mar.childNodes.length) ctx.setOrdered(pr, mar, TCPR_ORDER);
        }
        if (o.vAlign) {
          if (ctx.child(pr, 'vAlign')) pr.removeChild(ctx.child(pr, 'vAlign'));
          if (o.vAlign !== 'top') ctx.setOrdered(pr, ctx.wEl(d, 'vAlign', { val: o.vAlign }), TCPR_ORDER);
        }
      }
    });
  };

  // ---------------------------------------------------------------- merge and unmerge

  E.mergeCells = function (cells) {
    if (cells.length < 2) throw new Error('Select two or more cells first: drag across them.');
    markCells(cells);
    return this.structural((ctx) => {
      const tcs = markedCells(ctx);
      const tbl = tcs[0].parentNode.parentNode;
      if (tcs.some((tc) => tc.parentNode.parentNode !== tbl)) throw new Error('The cells must be in the same table.');
      const rows = rowsOf(ctx, tbl);
      const info = tcs.map((tc) => ({ tc, row: rows.indexOf(tc.parentNode), g: gridStart(ctx, tc), n: spanOf(ctx, tc) }));
      const r1 = Math.min(...info.map((x) => x.row)), r2 = Math.max(...info.map((x) => x.row));
      const g1 = Math.min(...info.map((x) => x.g)), g2 = Math.max(...info.map((x) => x.g + x.n - 1));
      let keeper = null;
      const moved = [];
      for (let r = r1; r <= r2; r++) {
        const tr = rows[r];
        const inRange = cellsOfRow(ctx, tr).filter((tc) => { const g = gridStart(ctx, tc); return g + spanOf(ctx, tc) - 1 >= g1 && g <= g2; });
        if (!inRange.length) continue;
        const first = inRange[0];
        for (const tc of inRange.slice(1)) {
          for (const p of ctx.kids(tc).filter((c) => !ctx.isW(c, 'tcPr'))) if (p.textContent.trim() || p.getElementsByTagNameNS(W, 'drawing').length) moved.push(p);
          tr.removeChild(tc);
        }
        const pr = tcPrOf(ctx, first);
        for (const name of ['gridSpan', 'vMerge', 'hMerge']) if (ctx.child(pr, name)) pr.removeChild(ctx.child(pr, name));
        if (g2 > g1) ctx.setOrdered(pr, ctx.wEl(tbl.ownerDocument, 'gridSpan', { val: g2 - g1 + 1 }), TCPR_ORDER);
        const w = colW(ctx, tbl, g1, g2 - g1 + 1);
        if (w) setTcW(ctx, first, w);
        if (r2 > r1) ctx.setOrdered(pr, ctx.wEl(tbl.ownerDocument, 'vMerge', r === r1 ? { val: 'restart' } : {}), TCPR_ORDER);
        if (r === r1) keeper = first;
        else {
          for (const p of ctx.kids(first).filter((c) => !ctx.isW(c, 'tcPr'))) { if (p.textContent.trim() || p.getElementsByTagNameNS(W, 'drawing').length) moved.push(p); first.removeChild(p); }
          first.append(ctx.wEl(tbl.ownerDocument, 'p'));
        }
      }
      // Text from the other cells moves into the merged cell, as in Word.
      if (keeper) {
        const empty = ctx.kids(keeper).filter((c) => ctx.isW(c, 'p') && !c.textContent.trim() && !c.getElementsByTagNameNS(W, 'drawing').length);
        if (moved.length && empty.length === ctx.kids(keeper).filter((c) => !ctx.isW(c, 'tcPr')).length) empty.forEach((p) => keeper.removeChild(p));
        for (const p of moved) keeper.append(p);
      }
    });
  };

  E.unmergeCells = function (cells) {
    if (!cells.length) throw new Error('Click inside a merged cell first.');
    markCells(cells);
    return this.structural((ctx) => {
      for (const tc of markedCells(ctx)) {
        const tr = tc.parentNode, tbl = tr.parentNode, d = tc.ownerDocument;
        const g = gridStart(ctx, tc), n = spanOf(ctx, tc);
        const pr = tcPrOf(ctx, tc);
        const restart = vMergeOf(ctx, tc) === 'restart';
        const emptyCell = (gi) => { const c = ctx.wEl(d, 'tc'); const cpr = ctx.wEl(d, 'tcPr'); cpr.append(ctx.wEl(d, 'tcW', { w: colW(ctx, tbl, gi, 1) || 1000, type: 'dxa' })); c.append(cpr, ctx.wEl(d, 'p')); return c; };
        if (n > 1) {
          if (ctx.child(pr, 'gridSpan')) pr.removeChild(ctx.child(pr, 'gridSpan'));
          setTcW(ctx, tc, colW(ctx, tbl, g, 1));
          let at = tc;
          for (let k = 1; k < n; k++) { const c = emptyCell(g + k); tr.insertBefore(c, at.nextSibling); at = c; }
        }
        if (restart) {
          if (ctx.child(pr, 'vMerge')) pr.removeChild(ctx.child(pr, 'vMerge'));
          const rows = rowsOf(ctx, tbl);
          for (const row of rows.slice(rows.indexOf(tr) + 1)) {
            const below = cellsOfRow(ctx, row).find((c) => gridStart(ctx, c) === g);
            if (!below || vMergeOf(ctx, below) !== 'continue') break;
            const bpr = tcPrOf(ctx, below);
            bpr.removeChild(ctx.child(bpr, 'vMerge'));
            if (spanOf(ctx, below) > 1) {
              const bn = spanOf(ctx, below);
              bpr.removeChild(ctx.child(bpr, 'gridSpan'));
              setTcW(ctx, below, colW(ctx, tbl, g, 1));
              let at = below;
              for (let k = 1; k < bn; k++) { const c = emptyCell(g + k); row.insertBefore(c, at.nextSibling); at = c; }
            }
          }
        }
      }
    });
  };

  // ---------------------------------------------------------------- resizing by dragging borders

  // A column's new width (the column to its right gives or takes the difference, so the table keeps its width; the
  // last column changes the table's width), or a row's new height.
  E.resizeTable = function (td, o) {
    markCells([td]);
    return this.structural((ctx) => {
      const tc = markedCells(ctx)[0];
      if (!tc) return;
      const tr = tc.parentNode, tbl = tr.parentNode;
      if (o.height) {
        let trPr = ctx.child(tr, 'trPr');
        if (!trPr) { trPr = ctx.wEl(tr.ownerDocument, 'trPr'); tr.insertBefore(trPr, ctx.kids(tr).find((c) => !ctx.isW(c, 'tblPrEx')) || null); }
        if (ctx.child(trPr, 'trHeight')) trPr.removeChild(ctx.child(trPr, 'trHeight'));
        ctx.setOrdered(trPr, ctx.wEl(tr.ownerDocument, 'trHeight', { val: Math.max(200, Math.round(o.height * PX)), hRule: 'atLeast' }), TRPR_ORDER);
        return;
      }
      const cols = gridCols(ctx, tbl);
      if (!cols.length) return;
      const gi = gridStart(ctx, tc) + spanOf(ctx, tc) - 1;
      const cur = +cols[gi].getAttributeNS(W, 'w') || 0;
      const want = Math.max(360, Math.round(o.width * PX) - (colW(ctx, tbl, gridStart(ctx, tc), spanOf(ctx, tc)) - cur));
      const delta = want - cur;
      cols[gi].setAttributeNS(W, 'w:w', String(want));
      if (cols[gi + 1]) cols[gi + 1].setAttributeNS(W, 'w:w', String(Math.max(360, (+cols[gi + 1].getAttributeNS(W, 'w') || 0) - delta)));
      // Cell widths follow the grid; Word uses a fixed layout once columns are dragged.
      for (const row of rowsOf(ctx, tbl)) for (const c of cellsOfRow(ctx, row)) setTcW(ctx, c, colW(ctx, tbl, gridStart(ctx, c), spanOf(ctx, c)));
      const tblPr = ctx.child(tbl, 'tblPr');
      if (tblPr) {
        const tw = ctx.child(tblPr, 'tblW');
        if (tw && tw.getAttributeNS(W, 'type') === 'dxa' && !cols[gi + 1]) tw.setAttributeNS(W, 'w:w', String((+tw.getAttributeNS(W, 'w') || 0) + delta));
        if (tw && tw.getAttributeNS(W, 'type') === 'pct') { tw.setAttributeNS(W, 'w:type', 'auto'); tw.setAttributeNS(W, 'w:w', '0'); }
      }
    });
  };
  // Mouse handling: near a cell's right or bottom border the pointer changes, and dragging moves a guide line.
  E.wireTableResize = function () {
    const stage = this.stage;
    const EDGE = 4;
    const edgeAt = (e) => {
      const td = e.target.closest && e.target.closest('td, th');
      if (!td || !stage.contains(td) || !td.closest('article') || td.closest('.dd-layout')) return null;
      const r = td.getBoundingClientRect();
      if (Math.abs(e.clientX - r.right) <= EDGE) return { td, kind: 'col' };
      if (Math.abs(e.clientY - r.bottom) <= EDGE) return { td, kind: 'row' };
      if (Math.abs(e.clientX - r.left) <= EDGE) { const prev = td.previousElementSibling; if (prev && prev.matches('td, th')) return { td: prev, kind: 'col' }; }
      return null;
    };
    stage.addEventListener('mousemove', (e) => {
      if (this.dragging) return;
      const hit = edgeAt(e);
      stage.style.cursor = hit ? (hit.kind === 'col' ? 'col-resize' : 'row-resize') : '';
    });
    stage.addEventListener('mousedown', (e) => {
      if (e.button !== 0) return;
      const hit = edgeAt(e);
      if (!hit) return;
      e.preventDefault();
      const r = hit.td.getBoundingClientRect();
      const scale = r.width / (hit.td.offsetWidth || r.width) || 1;
      const guide = h('div', { class: `dd-resize-guide ${hit.kind}` });
      document.body.append(guide);
      const place = (ev) => {
        if (hit.kind === 'col') { const tr = hit.td.closest('table').getBoundingClientRect(); Object.assign(guide.style, { left: `${ev.clientX}px`, top: `${tr.top}px`, height: `${tr.height}px` }); }
        else { const tr = hit.td.closest('table').getBoundingClientRect(); Object.assign(guide.style, { top: `${ev.clientY}px`, left: `${tr.left}px`, width: `${tr.width}px` }); }
      };
      place(e);
      this.dragging = true;
      const move = (ev) => place(ev);
      const up = (ev) => {
        document.removeEventListener('mousemove', move, true);
        document.removeEventListener('mouseup', up, true);
        guide.remove();
        this.dragging = false;
        stage.style.cursor = '';
        const size = hit.kind === 'col' ? (ev.clientX - r.left) / scale : (ev.clientY - r.top) / scale;
        if (Math.abs((hit.kind === 'col' ? ev.clientX - r.right : ev.clientY - r.bottom)) < 2) return;
        this.resizeTable(hit.td, hit.kind === 'col' ? { width: Math.max(20, size) } : { height: Math.max(10, size) }).catch((err) => this.opts.onError && this.opts.onError(err));
      };
      document.addEventListener('mousemove', move, true);
      document.addEventListener('mouseup', up, true);
    });
  };

  // ---------------------------------------------------------------- pasting tables

  // Word run properties from the formatting HTML gives a piece of text (inline styles and b/i/u/s tags).
  function runProps(el, root) {
    const f = {};
    for (let n = el; n && n !== root; n = n.parentElement) {
      const t = n.tagName, st = n.style || {};
      const set = (k, v) => { if (f[k] === undefined && v !== undefined && v !== '') f[k] = v; };
      if (t === 'B' || t === 'STRONG' || t === 'TH') set('b', true);
      if (t === 'I' || t === 'EM') set('i', true);
      if (t === 'U') set('u', true);
      if (t === 'S' || t === 'STRIKE' || t === 'DEL') set('strike', true);
      if (st.fontWeight) set('b', st.fontWeight === 'bold' || +st.fontWeight >= 600);
      if (st.fontStyle) set('i', st.fontStyle === 'italic');
      if (st.textDecorationLine || st.textDecoration) { const d = st.textDecorationLine || st.textDecoration; if (/underline/.test(d)) set('u', true); if (/line-through/.test(d)) set('strike', true); }
      if (st.color) set('color', st.color);
      if (st.fontSize) set('size', st.fontSize);
      if (st.fontFamily) set('font', st.fontFamily.split(',')[0].replace(/["']/g, '').trim());
      if (st.backgroundColor && !/^(TD|TH|TR|TABLE)$/.test(t)) set('bg', st.backgroundColor);
    }
    return f;
  }
  const cssHex = (c) => { if (!c) return null; const m = /rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?/.exec(c); if (m) return m[4] !== undefined && +m[4] === 0 ? null : [m[1], m[2], m[3]].map((x) => (+x).toString(16).padStart(2, '0')).join('').toUpperCase(); return /^#[0-9a-f]{6}$/i.test(c) ? c.slice(1).toUpperCase() : null; };
  const halfPoints = (s) => { const v = parseFloat(s); if (!v) return null; if (/pt$/.test(s)) return Math.round(v * 2); if (/px$/.test(s)) return Math.round(v * 0.75 * 2); return null; };
  function runXml(d, ctx, text, f) {
    const r = ctx.wEl(d, 'r');
    const pr = ctx.wEl(d, 'rPr');
    if (f.font) pr.append(ctx.wEl(d, 'rFonts', { ascii: f.font, hAnsi: f.font, cs: f.font }));
    if (f.b) pr.append(ctx.wEl(d, 'b'));
    if (f.i) pr.append(ctx.wEl(d, 'i'));
    if (f.strike) pr.append(ctx.wEl(d, 'strike'));
    const color = cssHex(f.color); if (color && color !== '000000') pr.append(ctx.wEl(d, 'color', { val: color }));
    const sz = halfPoints(f.size || ''); if (sz) { pr.append(ctx.wEl(d, 'sz', { val: sz }), ctx.wEl(d, 'szCs', { val: sz })); }
    if (f.u) pr.append(ctx.wEl(d, 'u', { val: 'single' }));
    const bg = cssHex(f.bg); if (bg && bg !== 'FFFFFF') pr.append(ctx.wEl(d, 'shd', { val: 'clear', color: 'auto', fill: bg }));
    if (pr.childNodes.length) r.append(pr);
    const t = ctx.wEl(d, 't');
    t.setAttribute('xml:space', 'preserve');
    t.textContent = text;
    r.append(t);
    return r;
  }
  // Paragraphs from a block of HTML: one per line break or block element, keeping text formatting and alignment.
  function paragraphsOf(d, ctx, container) {
    const out = [];
    let cur = null;
    const start = (block) => {
      cur = ctx.wEl(d, 'p');
      const align = block && block.style && block.style.textAlign;
      const jc = { center: 'center', right: 'right', end: 'right', justify: 'both' }[align];
      if (jc) { const pPr = ctx.wEl(d, 'pPr'); pPr.append(ctx.wEl(d, 'jc', { val: jc })); cur.append(pPr); }
      out.push(cur);
    };
    const walk = (node, block) => {
      for (const c of node.childNodes) {
        if (c.nodeType === 3) {
          const text = c.data.replace(/[\r\n]+/g, ' ').replace(/[​-]/g, '');
          if (!text.trim() && !(cur && cur.getElementsByTagNameNS(W, 't').length)) continue;
          if (!cur) start(block);
          cur.append(runXml(d, ctx, text, runProps(c.parentElement, container)));
        } else if (c.nodeType === 1) {
          if (c.tagName === 'BR') { start(block); continue; }
          if (/^(P|DIV|LI|H[1-6]|BLOCKQUOTE|PRE)$/.test(c.tagName)) { start(c); walk(c, c); cur = null; continue; }
          if (c.tagName === 'TABLE') continue;
          walk(c, block);
        }
      }
    };
    walk(container, container);
    const kept = out.filter((p) => p.getElementsByTagNameNS(W, 't').length);
    return kept.length ? kept : [ctx.wEl(d, 'p')];
  }
  // A Word table from an HTML table: cells, spans (colspan/rowspan), cell colours, borders and widths.
  function tableXml(d, ctx, table, textWidth) {
    const rows = [...table.rows];
    const nCols = Math.max(1, ...rows.map((tr) => [...tr.cells].reduce((s, c) => s + (c.colSpan || 1), 0)));
    const widths = new Array(nCols).fill(0);
    const firstRow = rows.find((tr) => [...tr.cells].every((c) => (c.colSpan || 1) === 1));
    if (firstRow) [...firstRow.cells].forEach((c, i) => { const w = parseFloat(c.style.width) || parseFloat(c.getAttribute('width')) || 0; if (w && !/%/.test(c.style.width || '')) widths[i] = w * PX; });
    const known = widths.reduce((s, w) => s + w, 0);
    const scale = known > textWidth ? textWidth / known : 1;
    const each = Math.floor((textWidth - known * scale) / (widths.filter((w) => !w).length || 1));
    const grid = widths.map((w) => Math.max(360, Math.round(w ? w * scale : each)));
    const tbl = ctx.wEl(d, 'tbl');
    const tblPr = ctx.wEl(d, 'tblPr');
    if (ctx.styles.byId.TableGrid) tblPr.append(ctx.wEl(d, 'tblStyle', { val: 'TableGrid' }));
    tblPr.append(ctx.wEl(d, 'tblW', { w: 0, type: 'auto' }));
    const borders = ctx.wEl(d, 'tblBorders');
    for (const side of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) borders.append(ctx.wEl(d, side, { val: 'single', sz: 4, space: 0, color: 'auto' }));
    tblPr.append(borders, ctx.wEl(d, 'tblLook', { val: '04A0', firstRow: 1, lastRow: 0, firstColumn: 1, lastColumn: 0, noHBand: 0, noVBand: 1 }));
    tbl.append(tblPr);
    const tblGrid = ctx.wEl(d, 'tblGrid');
    for (const w of grid) tblGrid.append(ctx.wEl(d, 'gridCol', { w }));
    tbl.append(tblGrid);
    const down = new Array(nCols).fill(0); // rows still covered by a rowspan from above, per column
    const downSpan = new Array(nCols).fill(1);
    for (const tr of rows) {
      const row = ctx.wEl(d, 'tr');
      let g = 0;
      const cells = [...tr.cells];
      const addContinue = () => {
        while (g < nCols && down[g] > 0) {
          const n = downSpan[g];
          const tc = ctx.wEl(d, 'tc');
          const pr = ctx.wEl(d, 'tcPr');
          pr.append(ctx.wEl(d, 'tcW', { w: grid.slice(g, g + n).reduce((s, x) => s + x, 0), type: 'dxa' }));
          if (n > 1) pr.append(ctx.wEl(d, 'gridSpan', { val: n }));
          pr.append(ctx.wEl(d, 'vMerge'));
          tc.append(pr, ctx.wEl(d, 'p'));
          row.append(tc);
          for (let k = 0; k < n; k++) down[g + k]--;
          g += n;
        }
      };
      for (const cell of cells) {
        addContinue();
        if (g >= nCols) break;
        const n = Math.min(cell.colSpan || 1, nCols - g);
        const tc = ctx.wEl(d, 'tc');
        const pr = ctx.wEl(d, 'tcPr');
        pr.append(ctx.wEl(d, 'tcW', { w: grid.slice(g, g + n).reduce((s, x) => s + x, 0), type: 'dxa' }));
        if (n > 1) pr.append(ctx.wEl(d, 'gridSpan', { val: n }));
        if ((cell.rowSpan || 1) > 1) { pr.append(ctx.wEl(d, 'vMerge', { val: 'restart' })); for (let k = 0; k < n; k++) { down[g + k] = cell.rowSpan - 1; downSpan[g] = n; } }
        const fill = cssHex(cell.style.backgroundColor) || cssHex(cell.getAttribute('bgcolor') || '');
        if (fill && fill !== 'FFFFFF') pr.append(ctx.wEl(d, 'shd', { val: 'clear', color: 'auto', fill }));
        tc.append(pr, ...paragraphsOf(d, ctx, cell));
        row.append(tc);
        g += n;
      }
      addContinue();
      // Short rows are filled out, so every row covers the grid.
      while (g < nCols) { const tc = ctx.wEl(d, 'tc'); const pr = ctx.wEl(d, 'tcPr'); pr.append(ctx.wEl(d, 'tcW', { w: grid[g], type: 'dxa' })); tc.append(pr, ctx.wEl(d, 'p')); row.append(tc); g++; }
      tbl.append(row);
    }
    return tbl;
  }
  // Paste HTML that has tables: its paragraphs and tables go in after the caret's paragraph, in order.
  E.pasteTables = function (html) {
    const clean = DOMPurify.sanitize(html, {
      ALLOWED_TAGS: ['b', 'strong', 'i', 'em', 'u', 's', 'strike', 'del', 'sub', 'sup', 'span', 'font', 'p', 'br', 'div', 'li', 'ul', 'ol', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'table', 'thead', 'tbody', 'tfoot', 'tr', 'td', 'th', 'colgroup', 'col', 'blockquote', 'pre'],
      ALLOWED_ATTR: ['style', 'colspan', 'rowspan', 'width', 'bgcolor'],
      RETURN_DOM: true,
    });
    return this.structural((ctx) => {
      const d = ctx.doc;
      const sp = ctx.sectPrs().pop();
      const pgSz = sp && ctx.child(sp, 'pgSz'), pgMar = sp && ctx.child(sp, 'pgMar');
      const textWidth = (pgSz ? +pgSz.getAttributeNS(W, 'w') : 12240) - (pgMar ? (+pgMar.getAttributeNS(W, 'left') || 0) + (+pgMar.getAttributeNS(W, 'right') || 0) : 2880);
      const blocks = [];
      const pending = h('div');
      const flush = () => { if (pending.textContent.trim()) blocks.push(...paragraphsOf(d, ctx, pending)); pending.replaceChildren(); };
      const visit = (node) => {
        for (const c of [...node.childNodes]) {
          if (c.nodeType === 1 && c.tagName === 'TABLE') { flush(); blocks.push(tableXml(d, ctx, c, textWidth)); continue; }
          if (c.nodeType === 1 && c.querySelector && c.querySelector('table')) { visit(c); continue; }
          pending.append(c.cloneNode(true));
        }
      };
      visit(clean);
      flush();
      // In a table cell the pasted table goes in after the table (Word nests it; the cell is rarely wide enough).
      let at = ctx.caretNode;
      for (let n = at; n; n = n.parentNode) if (ctx.isW(n, 'tbl') && n.parentNode && ctx.isW(n.parentNode, 'body')) { at = n; break; }
      for (const b of blocks) { ctx.insertAfterBlock(at, b, d); at = ctx.isW(b, 'tbl') ? b.nextSibling : b; }
    });
  };

  // ---------------------------------------------------------------- right-click menu in a table

  E.tableMenu = function (e, pick) {
    const td = this.cellAt(e.target);
    if (!td) return false;
    e.preventDefault();
    const sel = getSelection();
    // Right-clicking outside the selection moves the caret there, as in Word.
    const inSel = sel.rangeCount && !sel.getRangeAt(0).collapsed && this.selectedCells().includes(td);
    if (!inSel) { const p = td.querySelector('p') || td; const r = document.createRange(); r.selectNodeContents(p); r.collapse(false); getSelection().removeAllRanges(); getSelection().addRange(r); }
    const cells = this.selectedCells();
    const go = (fn) => () => { fn().catch((err) => this.opts.onError && this.opts.onError(err)); };
    const merged = cells.some((c) => c.colSpan > 1 || c.rowSpan > 1);
    SheetView.showMenu(e.clientX, e.clientY, [
      ['Cut', 'Ctrl+X', () => desk.editOp('cut')],
      ['Copy', 'Ctrl+C', () => desk.editOp('copy')],
      ['Paste', 'Ctrl+V', () => desk.editOp('paste')],
      null,
      ['Insert Row Above', '', go(() => this.tableOp('rowAbove'))],
      ['Insert Row Below', '', go(() => this.tableOp('rowBelow'))],
      ['Insert Column Left', '', go(() => this.tableOp('colLeft'))],
      ['Insert Column Right', '', go(() => this.tableOp('colRight'))],
      null,
      ['Delete Row', '', go(() => this.tableOp('deleteRow'))],
      ['Delete Column', '', go(() => this.tableOp('deleteColumn'))],
      ['Delete Table', '', go(() => this.tableOp('deleteTable'))],
      null,
      ...(cells.length > 1 ? [['Merge Cells', '', go(() => this.mergeCells(cells))]] : []),
      ...(merged ? [['Unmerge Cells', '', go(() => this.unmergeCells(cells))]] : []),
      ['Cell Colour…', '', () => pick('shade', cells, e.clientX, e.clientY)],
      ['Border Colour…', '', () => pick('border', cells, e.clientX, e.clientY)],
      ['Borders…', '', () => DocTools.tableBorders(this, cells).catch((err) => this.opts.onError && this.opts.onError(err))],
      null,
      ['Table Properties…', '', () => DocTools.tableProperties(this, cells).catch((err) => this.opts.onError && this.opts.onError(err))],
    ]);
    return true;
  };
})();
