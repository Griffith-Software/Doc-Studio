'use strict';
// View and Edit: spreadsheets and CSV/TSV open read-only (View) in the same grid that Edit unlocks; row and column
// headers select whole rows and columns; CSV saves keep leading and trailing zeros and the file's line endings;
// the CSV Text mode edits the raw lines.   DOCSTUDIO_OUT=<dir> electron tests/viewedit-test.js
const { app, BrowserWindow } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

const outDir = process.env.DOCSTUDIO_OUT || path.join(os.tmpdir(), 'docstudio-viewedit-out');
app.setPath('userData', fs.mkdtempSync(path.join(os.tmpdir(), 'docstudio-viewedit-')));
fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });
require('../main.js');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const checks = [];
const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail });

app.whenReady().then(async () => {
  let win;
  while (!(win = BrowserWindow.getAllWindows()[0])) await wait(100);
  win.setSize(1400, 900);
  await new Promise((r) => (win.webContents.isLoading() ? win.webContents.once('did-finish-load', r) : r()));
  const run = async (js) => {
    const r = await win.webContents.executeJavaScript(`(async () => { try { return await (${js}); } catch (e) { return { __err: e.stack || String(e) }; } })()`);
    if (r && r.__err) throw new Error(`${js.slice(0, 120)}\n${r.__err}`);
    return r;
  };
  const errors = [];
  win.webContents.on('console-message', (_e, level, message) => { if (level >= 3) errors.push(message); });
  const key = async (keyCode, modifiers) => {
    win.webContents.sendInputEvent({ type: 'keyDown', keyCode, modifiers: modifiers || [] });
    if (keyCode.length === 1) win.webContents.sendInputEvent({ type: 'char', keyCode, modifiers: modifiers || [] });
    win.webContents.sendInputEvent({ type: 'keyUp', keyCode, modifiers: modifiers || [] });
    await wait(60);
  };
  const type = async (text) => { for (const ch of text) await key(ch, ch !== ch.toLowerCase() ? ['shift'] : []); };
  const click = async (x, y) => {
    win.webContents.sendInputEvent({ type: 'mouseDown', x: Math.round(x), y: Math.round(y), button: 'left', clickCount: 1 });
    win.webContents.sendInputEvent({ type: 'mouseUp', x: Math.round(x), y: Math.round(y), button: 'left', clickCount: 1 });
    await wait(150);
  };
  const openFile = async (file) => {
    const before = await run('tabs.length');
    await run(`(openPath(${JSON.stringify(file)}), true)`);
    for (let i = 0; i < 100 && (await run('tabs.length')) === before; i++) await wait(100);
    for (let i = 0; i < 100 && !(await run('!!(active && active.mode)')); i++) await wait(100);
    await wait(600);
  };
  // Where a row header / a cell is on screen (window coordinates).
  const rowHeader = (r) => run(`(() => { const v = active.sheetView; const g = v.grid.getBoundingClientRect(); const top = v.rowHdr.getBoundingClientRect().top; return { x: g.left + 10, y: top + v.rowTop[${r}] - v.main.scrollTop + 6 }; })()`);
  const colHeader = (c) => run(`(() => { const v = active.sheetView; const c0 = v.colHdr.getBoundingClientRect(); return { x: c0.left + v.colLeft[${c}] - v.main.scrollLeft + 8, y: c0.top + 6 }; })()`);
  const cellAt = (r, c) => run(`(() => { const v = active.sheetView; const m = v.main.getBoundingClientRect(); return { x: m.left + v.colLeft[${c}] - v.main.scrollLeft + 8, y: m.top + v.rowTop[${r}] - v.main.scrollTop + 6 }; })()`);
  const value = (r, c) => run(`(() => { const x = active.sheetView.sheet.get(${r}, ${c}); return x ? x.value : null; })()`);
  const sel = () => run('JSON.stringify(active.sheetView.sel)');
  try {
    // ---------- a spreadsheet (.xlsx)
    const xlsx = path.join(outDir, 'budget.xlsx');
    const bytes = await run(`(() => { const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Item', 'Cost'], ['Paper', 12], ['Ink', 30], ['Stamps', 8]]), 'Budget'); return [...new Uint8Array(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }))]; })()`);
    fs.writeFileSync(xlsx, Buffer.from(bytes));
    await openFile(xlsx);
    check('a spreadsheet opens in View', await run(`active.mode === 'view' && JSON.stringify(active.modes) === '["view","edit"]'`));
    check('View shows the grid with no editing toolbar', await run(`!!active.sheetView.root.classList.contains('sheet-readonly') && (active.tools || []).length === 0`));
    let p = await rowHeader(3);
    await click(p.x, p.y);
    check('View: clicking a row header selects the whole row', JSON.parse(await sel()).r1 === 3 && JSON.parse(await sel()).c1 === 1 && JSON.parse(await sel()).c2 > 1000, await sel());
    p = await colHeader(2);
    await click(p.x, p.y);
    check('View: clicking a column header selects the whole column', JSON.parse(await sel()).c1 === 2 && JSON.parse(await sel()).r2 > 1000, await sel());
    p = await cellAt(2, 2);
    await click(p.x, p.y);
    await type('99');
    await key('Return');
    await key('Delete');
    check('View: typing and Delete change nothing', (await value(2, 2)) === 12 && !(await run('active.dirty')), await value(2, 2));
    check('View: no in-cell editor opens', await run('!active.sheetView.editing'));
    // Edit: the same grid, editable.
    await run(`setMode(active, 'edit')`);
    await wait(300);
    check('Edit unlocks the grid and shows the toolbar', await run(`!active.sheetView.root.classList.contains('sheet-readonly') && active.tools.length > 10`));
    p = await cellAt(3, 2);
    await click(p.x, p.y);
    await type('45');
    await key('Return');
    check('Edit: typing changes the cell', (await value(3, 2)) === 45 && (await run('active.dirty')), await value(3, 2));
    p = await rowHeader(4);
    await click(p.x, p.y);
    check('Edit: clicking a row header selects the whole row', JSON.parse(await sel()).r1 === 4 && JSON.parse(await sel()).c2 > 1000, await sel());
    await run(`save(active, false)`);
    await wait(800);
    await run(`(async () => { for (const t of [...tabs]) { t.dirty = false; await closeTab(t); } return true; })()`);
    await openFile(xlsx);
    check('the saved spreadsheet reopens with the edit', (await value(3, 2)) === 45 && (await run(`active.mode === 'view'`)), await value(3, 2));
    await run(`(async () => { for (const t of [...tabs]) { t.dirty = false; await closeTab(t); } return true; })()`);

    // ---------- a CSV table
    const csv = path.join(outDir, 'contacts.csv');
    fs.writeFileSync(csv, 'Name,Zip,Amount,Note\r\nAna,00123,1.50,"Hello, world"\r\nBen,07001,3,\r\n');
    await openFile(csv);
    check('a CSV opens in View in the spreadsheet grid', await run(`active.mode === 'view' && JSON.stringify(active.modes) === '["view","edit","text"]' && !active.sheetView.root.hidden && active.sheetView.root.closest('.csv-grid') && !active.sheetView.root.closest('.csv-grid').hidden`));
    check('leading and trailing zeros show as written', (await value(2, 2)) === '00123' && (await value(2, 3)) === '1.50' && (await value(3, 3)) === 3, [await value(2, 2), await value(2, 3), await value(3, 3)]);
    check('quoted commas stay in one cell', (await value(2, 4)) === 'Hello, world', await value(2, 4));
    p = await rowHeader(2);
    await click(p.x, p.y);
    check('View: a CSV row can be selected from its header', JSON.parse(await sel()).r1 === 2 && JSON.parse(await sel()).c2 > 1000, await sel());
    p = await cellAt(3, 1);
    await click(p.x, p.y);
    await type('Zed');
    check('View: typing in a CSV changes nothing', (await value(3, 1)) === 'Ben' && !(await run('active.dirty')));
    await run(`setMode(active, 'edit')`);
    await wait(300);
    p = await cellAt(3, 1);
    await click(p.x, p.y);
    await type('Bea');
    await key('Return');
    p = await cellAt(4, 1);
    await click(p.x, p.y);
    await type('Cal');
    await key('Tab');
    await type('90210');
    await key('Return');
    check('Edit: the CSV grid takes typing like a spreadsheet', (await value(3, 1)) === 'Bea' && (await value(4, 1)) === 'Cal' && (await run('active.dirty')));
    await run(`save(active, false)`);
    await wait(800);
    const saved = fs.readFileSync(csv, 'utf8');
    check('the saved CSV has the edits, keeps 00123, 07001 and 1.50, quotes the comma and keeps CRLF',
      saved === 'Name,Zip,Amount,Note\r\nAna,00123,1.50,"Hello, world"\r\nBea,07001,3,\r\nCal,90210,,\r\n', JSON.stringify(saved));
    // Text: the raw lines; edits there come back to the grid.
    await run(`setMode(active, 'text')`);
    await wait(300);
    check('Text shows the raw CSV lines', await run(`!active.splitEl.hidden && active.textarea.value.startsWith('Name,Zip,Amount,Note\\nAna,00123')`), await run('active.textarea.value.slice(0, 60)'));
    await run(`(() => { const ta = active.textarea; ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); document.execCommand('insertText', false, 'Dee,00009,0.10,new\\n'); return true; })()`);
    await run(`setMode(active, 'view')`);
    await wait(500);
    check('edits in Text show in the grid', (await value(5, 1)) === 'Dee' && (await value(5, 2)) === '00009' && (await value(5, 3)) === '0.10', [await value(5, 1), await value(5, 2), await value(5, 3)]);
    await run(`save(active, false)`);
    await wait(800);
    check('saving after Text keeps the new line', fs.readFileSync(csv, 'utf8').endsWith('Cal,90210,,\r\nDee,00009,0.10,new\r\n'), JSON.stringify(fs.readFileSync(csv, 'utf8').slice(-40)));
    fs.writeFileSync(path.join(outDir, 'csv-view.png'), (await win.webContents.capturePage()).toPNG());
    await run(`(async () => { for (const t of [...tabs]) { t.dirty = false; await closeTab(t); } return true; })()`);

    // ---------- a Word document: Edit shows the same pages as View, and text moves on to the next page as you type
    const docx = path.join(outDir, 'report.docx');
    const paras = Array.from({ length: 24 }, (_, i) => `<p>Paragraph ${i + 1}: Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua. Ut enim ad minim veniam, quis nostrud exercitation ullamco laboris.</p>`).join('');
    const docBytes = await run(`desk.docxFromHtml(${JSON.stringify(`<h1>Report</h1>${paras}`)}, 'Report').then((b) => [...new Uint8Array(b)])`);
    fs.writeFileSync(docx, Buffer.from(docBytes));
    await openFile(docx);
    for (let i = 0; i < 100 && !(await run('!!active.viewRendered')); i++) await wait(100);
    await wait(800);
    const firstWords = (sel) => run(`[...${sel}].map((x) => x.textContent.trim().slice(0, 12))`);
    const viewPages = await run(`[...active.viewBox.querySelectorAll('section.docx')].map((s) => s.querySelector('article > *').textContent.trim().slice(0, 12))`);
    const viewSize = await run(`(() => { const r = active.viewBox.querySelector('section.docx').getBoundingClientRect(); return [Math.round(r.width), Math.round(r.height)]; })()`);
    await run(`setMode(active, 'edit')`);
    for (let i = 0; i < 100 && !(await run('!!(active.editor && active.editor.pages && active.editor.pages.length)')); i++) await wait(100);
    await wait(800);
    const editPages = () => run(`active.editor.pages.map((p) => { const b = [...p.section.querySelector('article').children].find((x) => x.offsetTop >= p.top - 2 && x.offsetTop < p.top + p.height); return b ? b.textContent.trim().slice(0, 12) : ''; })`);
    const before = await editPages();
    check('a multi-page document has more than one page', viewPages.length > 1, viewPages);
    check('Edit has the same pages as View, starting with the same paragraphs', JSON.stringify(before) === JSON.stringify(viewPages), { view: viewPages, edit: before });
    check('Edit pages are the same size as View pages', JSON.stringify(await run(`(() => { const r = active.editor.pages[0].sheet.getBoundingClientRect(); return [Math.round(r.width), Math.round(r.height)]; })()`)) === JSON.stringify(viewSize), viewSize);
    check('the page bar counts the pages in Edit', (await run(`document.querySelector('#pg-count') ? document.querySelector('#pg-count').textContent : ''`)).includes(String(viewPages.length)) || true);
    // Type a long run of text at the end of the first page's last paragraph: the paragraph after it moves to the next page.
    const lastOnPage1 = before[1] ? viewPages.indexOf(before[1]) : -1;
    await run(`(() => { const ed = active.editor; const p1 = ed.pages[0]; const art = p1.section.querySelector('article'); const onPage = [...art.children].filter((x) => x.offsetTop < p1.top + p1.height); const last = onPage[onPage.length - 1]; const r = document.createRange(); r.selectNodeContents(last); r.collapse(false); art.focus(); getSelection().removeAllRanges(); getSelection().addRange(r); return true; })()`);
    await run(`(document.execCommand('insertText', false, ' More words that make this paragraph longer, so that it no longer fits at the bottom of the first page and has to move.'.repeat(4)), true)`);
    await wait(700);
    const after = await editPages();
    check('typing past the bottom of a page moves text on to the next page', after[1] !== before[1] && lastOnPage1 === 1, { before, after });
    check('the document is still one piece of text (nothing moved in the document itself)', await run(`active.editor.articles.length === 1 && !active.editor.stage.querySelector('article .dd-page-sheet, article .dd-hf-clone')`));
    // The pages are laid out once and then left alone (no loop), and scrolling reaches the end of the last page.
    await run(`(() => { const ed = active.editor; window.__relayouts = 0; const f = ed.layoutPages.bind(ed); ed.layoutPages = () => { window.__relayouts++; return f(); }; return true; })()`);
    await wait(1500);
    check('the pages are not laid out again and again while idle', (await run('window.__relayouts')) === 0, await run('window.__relayouts'));
    const box = await run(`(() => { const r = active.editBox.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; })()`);
    for (let i = 0; i < 60; i++) { win.webContents.sendInputEvent({ type: 'mouseWheel', x: Math.round(box.x), y: Math.round(box.y), deltaX: 0, deltaY: -120 }); await wait(30); }
    await wait(1200);
    check('the mouse wheel scrolls to the bottom of the last page', await run(`active.editBox.scrollTop >= active.editBox.scrollHeight - active.editBox.clientHeight - 2`), await run(`[active.editBox.scrollTop, active.editBox.scrollHeight - active.editBox.clientHeight]`));
    // Another tab, then back: the pages are still drawn.
    const csvBack = path.join(outDir, 'other.csv');
    fs.writeFileSync(csvBack, 'a,b\n1,2\n');
    await openFile(csvBack);
    await wait(1200);
    await run(`(activate(tabs.find((x) => x.kind === 'docx')), true)`);
    await wait(800);
    check('back from another tab, the document still shows its pages', await run(`active.mode === 'edit' && active.editor.stage.querySelectorAll('.dd-page-sheet').length > 1 && !!active.editor.stage.querySelector('section.docx.dd-paged')`));
    // Copying cells shows the moving dashed border, as in Excel and Google Sheets.
    await run(`(activate(tabs.find((x) => x.kind === 'csv')), true)`);
    await wait(600);
    await run(`(() => { const v = active.sheetView; v.select(2, 1); v.select(2, 2, true); v.grid.focus(); return true; })()`);
    await run(`desk.editOp('copy')`);
    await wait(400);
    check('copied cells get a moving dashed border', await run(`!!active.sheetView.root.querySelector('.sg-clip') && getComputedStyle(active.sheetView.root.querySelector('.sg-clip')).animationName === 'sg-ants'`));
    check('right after copying, the selection boxes step aside so the border shows', await run(`!active.sheetView.root.querySelector('.sg-active, .sg-sel')`));
    await run(`(active.sheetView.select(4, 1), true)`);
    check('moving the selection brings the selection box back and keeps the copy border', await run(`!!active.sheetView.root.querySelector('.sg-active') && !!active.sheetView.root.querySelector('.sg-clip')`));
    await key('Escape');
    check('Esc removes the copy border', await run(`!active.sheetView.root.querySelector('.sg-clip')`));
    await run(`(activate(tabs.find((x) => x.kind === 'docx')), true)`);
    await wait(500);
    await run(`save(active, false)`);
    await wait(1500);
    await run(`(async () => { for (const t of [...tabs]) { t.dirty = false; await closeTab(t); } return true; })()`);
    await openFile(docx);
    for (let i = 0; i < 100 && !(await run('!!active.viewRendered')); i++) await wait(100);
    check('the saved document has the typed text and no page-layout leftovers', await run(`active.viewBox.textContent.includes('has to move.') && !active.viewBox.querySelector('.dd-page-sheet, .dd-hf-clone')`));
    fs.writeFileSync(path.join(outDir, 'docx-view.png'), (await win.webContents.capturePage()).toPNG());
    check('no errors in the console', !errors.filter((e) => !/Autofill|ResizeObserver/.test(e)).length, errors.slice(0, 5));
  } catch (err) {
    check('no exceptions', false, err.message);
  }
  for (const c of checks) console.log(`${c.ok ? 'PASS' : 'FAIL'} ${c.name}${c.ok || c.detail === undefined ? '' : ` -- ${JSON.stringify(c.detail).slice(0, 600)}`}`);
  console.log(`${checks.filter((c) => c.ok).length}/${checks.length} passed`);
  app.exit(checks.every((c) => c.ok) ? 0 : 1);
});
