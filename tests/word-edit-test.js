'use strict';
// Word documents, the 1.2.0 fixes: lists and tables open as in Word (number tab, contextual spacing, cell padding,
// line spacing); in Edit, Tab moves between table cells (and adds a row in the last cell), the font size picked
// before typing applies to the typed text, a size on selected text wins over the text's own size, Enter on an empty
// list item and Backspace at an item's start end the list, pictures and tables paste, cells merge, take a colour and
// resize, the right-click table menu, Insert > Header puts the caret in the header with the Header & Footer bar,
// the colour buttons, and Help > Search the Menus finds "margins". The saved file is checked too.
//   DOCSTUDIO_OUT=<dir> electron tests/word-edit-test.js
const { app, BrowserWindow, clipboard, nativeImage } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

const outDir = process.env.DOCSTUDIO_OUT || path.join(os.tmpdir(), 'docstudio-wordedit-out');
app.setPath('userData', fs.mkdtempSync(path.join(os.tmpdir(), 'docstudio-wordedit-')));
fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });
require('../main.js');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const checks = [];
const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail });

// A small Word file: a title, a 12 pt paragraph, a lettered list (List Paragraph, contextual spacing, hanging
// indent), a 3 x 2 table in 10 pt, and a closing paragraph.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const para = (text, ppr = '', rpr = '') => `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const item = (text) => para(text, '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
const cell = (text) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(text, '', '<w:sz w:val="20"/><w:szCs w:val="20"/>')}</w:tc>`;
const FILES = {
  '[Content_Types].xml': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>',
  '_rels/.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  'word/_rels/document.xml.rels': '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>',
  'word/styles.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style></w:styles>`,
  'word/numbering.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%1)"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
  'word/document.xml': `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>${
    para('Tubing Reference', '', '<w:b/>') + para('Intro paragraph at twelve point.') + item('First lettered item') + item('Second lettered item') + item('Third lettered item') + para('Text before the table.')
  }<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${
    ['Topic|Frequency|Notes', 'Transparent dressing|Every 7 days|Unless soiled'].map((r) => `<w:tr>${r.split('|').map(cell).join('')}</w:tr>`).join('')
  }</w:tbl>${para('Text after the table.')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
};

app.whenReady().then(async () => {
  let win;
  while (!(win = BrowserWindow.getAllWindows()[0])) await wait(100);
  win.setSize(1400, 1000);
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
    if (keyCode === 'Return') win.webContents.sendInputEvent({ type: 'char', keyCode: '\r', modifiers: modifiers || [] });
    win.webContents.sendInputEvent({ type: 'keyUp', keyCode, modifiers: modifiers || [] });
    await wait(80);
  };
  const type = async (text) => { for (const ch of text) await key(ch, ch !== ch.toLowerCase() ? ['shift'] : []); };
  const until = async (js, ms = 8000) => { const t = Date.now(); while (Date.now() - t < ms) { if (await run(js)) return true; await wait(100); } return false; };
  // Caret at the start or end of the paragraph (in Edit) whose text contains `text`.
  const caret = (text, where) => run(`(() => { const p = [...active.editor.stage.querySelectorAll('article p, header p, footer p')].find((x) => x.textContent.includes(${JSON.stringify(text)})); if (!p) return false; const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let n, first = null, last = null; while ((n = w.nextNode())) { if (!n.data.length) continue; first = first || n; last = n; } const r = document.createRange(); if (${JSON.stringify(where)} === 'start') r.setStart(first, 0); else r.setStart(last, last.data.length); r.collapse(true); p.closest('[contenteditable="true"]').focus(); getSelection().removeAllRanges(); getSelection().addRange(r); return true; })()`);
  const selectText = (text) => run(`(() => { const w = document.createTreeWalker(active.editor.stage, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode())) { const i = n.data.indexOf(${JSON.stringify(text)}); if (i < 0) continue; const r = document.createRange(); r.setStart(n, i); r.setEnd(n, i + ${text.length}); n.parentElement.closest('[contenteditable="true"]').focus(); getSelection().removeAllRanges(); getSelection().addRange(r); return true; } return false; })()`);
  const sizeOf = (text) => run(`(() => { const w = document.createTreeWalker(active.editor.stage, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode())) if (n.data.includes(${JSON.stringify(text)})) return parseFloat(getComputedStyle(n.parentElement).fontSize); return 0; })()`);
  const caretCell = () => run(`(() => { const n = getSelection().anchorNode; const td = n && (n.nodeType === 1 ? n : n.parentElement).closest('td'); return td ? td.textContent.trim() : null; })()`);
  const reloaded = async (fn) => { const before = await run('active.editor.history.length'); await fn(); return until(`active.editor.history.length > ${before}`); };
  // The test uses the Windows clipboard; what was on it is put back at the end.
  const clipBefore = { text: clipboard.readText(), html: clipboard.readHTML(), image: clipboard.readImage() };
  try {
    const bytes = await run(`(async () => { const z = new JSZip(); const f = ${JSON.stringify(FILES)}; for (const [k, v] of Object.entries(f)) z.file(k, v); return [...new Uint8Array(await z.generateAsync({ type: 'arraybuffer' }))]; })()`);
    const file = path.join(outDir, 'tubing.docx');
    fs.writeFileSync(file, Buffer.from(bytes));
    await run(`(openPath(${JSON.stringify(file)}), true)`);
    await until('!!(active && active.viewRendered)', 15000);
    await wait(500);

    // ---------- opening: lists, spacing, tables and line height as in Word
    const listInfo = await run(`(() => { const ps = [...active.viewBox.querySelectorAll('p')].filter((p) => /lettered item/.test(p.textContent)); const b = getComputedStyle(ps[0], '::before'); return { n: ps.length, markerW: parseFloat(b.minWidth), indent: parseFloat(getComputedStyle(ps[0]).textIndent), gap: ps[1].getBoundingClientRect().top - ps[0].getBoundingClientRect().bottom, after: parseFloat(getComputedStyle(ps[2]).marginBottom) }; })()`);
    check('list numbers take the hanging indent, so the text lines up as in Word', listInfo.n === 3 && Math.abs(listInfo.markerW + listInfo.indent) < 1 && listInfo.markerW > 20, listInfo);
    check('list items of the same style have no space between them (contextual spacing)', listInfo.gap < 1 && listInfo.after > 5, listInfo);
    check('table cells have Word\'s inner padding', await run(`parseFloat(getComputedStyle(active.viewBox.querySelector('td')).paddingLeft) > 6`));
    check('single line spacing uses the font\'s own line height (not 1 x the size)', await run(`(() => { const p = [...active.viewBox.querySelectorAll('p')].find((x) => /Intro paragraph/.test(x.textContent)); return parseFloat(getComputedStyle(p).lineHeight) / parseFloat(getComputedStyle(p).fontSize) > 1.08; })()`));

    await run(`setMode(active, 'edit')`);
    await until('!!(active.editor && active.editor.stage && active.editor.stage.querySelector("td"))', 15000);
    await wait(800);

    // ---------- Tab between table cells
    await caret('Frequency', 'end');
    await key('Tab');
    check('Tab in a table cell moves to the next cell', (await caretCell()) === 'Notes', await caretCell());
    await key('Tab', ['shift']);
    check('Shift+Tab moves to the previous cell', (await caretCell()) === 'Frequency', await caretCell());
    const rows0 = await run(`active.editor.stage.querySelectorAll('article tr').length`);
    await caret('Unless soiled', 'end');
    await key('Tab');
    await until(`active.editor.stage.querySelectorAll('article tr').length > ${rows0}`);
    await wait(400);
    check('Tab in the last cell adds a row and moves into it', (await run(`active.editor.stage.querySelectorAll('article tr').length`)) === rows0 + 1 && (await caretCell()) === '', await caretCell());

    // ---------- font size before typing, and on selected text that has its own size
    await caret('Intro paragraph at twelve point.', 'end');
    await run(`(() => { const s = [...document.querySelectorAll('.size-select')].find((x) => x.offsetParent); s.value = '20'; s.dispatchEvent(new Event('change')); return true; })()`);
    await type(' BIG');
    check('the size picked before typing applies to the typed text', Math.abs((await sizeOf('BIG')) - 20 / 0.75) < 0.5, await sizeOf('BIG'));
    await selectText('Every 7 days');
    await run(`(() => { const s = [...document.querySelectorAll('.size-select')].find((x) => x.offsetParent); s.value = '18'; s.dispatchEvent(new Event('change')); return true; })()`);
    check('a size on selected text wins over the text\'s own size (10 pt in the table)', Math.abs((await sizeOf('Every 7 days')) - 24) < 0.5, await sizeOf('Every 7 days'));
    check('text outside the selection keeps its size', Math.abs((await sizeOf('Unless soiled')) - 10 / 0.75) < 0.5, await sizeOf('Unless soiled'));

    // ---------- colour buttons
    await selectText('Topic');
    await run(`(() => { const b = [...document.querySelectorAll('.colour-arrow')].find((x) => x.offsetParent && /Text Colour/.test(x.title)); b.click(); return true; })()`);
    check('the text colour arrow opens a palette of simple colours', await run(`document.querySelectorAll('.colour-pop .colour-swatch').length >= 12`));
    await run(`(document.querySelector('.colour-pop .colour-swatch[title="Red"]').click(), true)`);
    check('picking a colour colours the selected text', await run(`(() => { const w = document.createTreeWalker(active.editor.stage, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode())) if (n.data.includes('Topic')) return getComputedStyle(n.parentElement).color === 'rgb(255, 0, 0)'; })()`));
    await selectText('Notes');
    await run(`([...document.querySelectorAll('.colour-main')].find((x) => x.offsetParent && /Text Colour/.test(x.title)).click(), true)`);
    check('the colour button applies the current colour in one click', await run(`(() => { const w = document.createTreeWalker(active.editor.stage, NodeFilter.SHOW_TEXT); let n; while ((n = w.nextNode())) if (n.data.includes('Notes')) return getComputedStyle(n.parentElement).color === 'rgb(255, 0, 0)'; })()`));

    // ---------- lists: Enter on an empty item, Backspace at an item's start
    await caret('Third lettered item', 'end');
    await key('Return');
    await reloaded(() => key('Return'));
    await wait(500);
    const ended = await run(`(() => { const ps = [...active.editor.stage.querySelectorAll('article p')]; const i = ps.findIndex((p) => p.textContent.includes('Third lettered')); const next = ps[i + 1]; return { third: /-num-/.test(ps[i].className), next: next ? next.className : null, nextText: next ? next.textContent : null }; })()`);
    check('Enter on an empty list item ends the list', ended.third && ended.next !== null && !/-num-/.test(ended.next) && !ended.nextText.trim(), ended);
    await caret('First lettered item', 'start');
    await reloaded(() => key('Backspace'));
    await wait(400);
    const back = await run(`(() => { const ps = [...active.editor.stage.querySelectorAll('article p')]; const p = ps.find((x) => x.textContent.includes('First lettered item')); const before = ps[ps.indexOf(p) - 1]; return { numbered: /-num-/.test(p.className), kept: !!p, before: before.textContent }; })()`);
    check('Backspace at the start of a list item removes its letter and keeps the text', back.kept && !back.numbered && /Intro paragraph/.test(back.before), back);
    check('the rest of the list renumbers', await run(`(() => { const p = [...active.editor.stage.querySelectorAll('article p')].find((x) => x.textContent.includes('Second lettered item')); return /-num-/.test(p.className); })()`));

    // ---------- pasting a picture and a table
    const imgs0 = await run(`active.editor.stage.querySelectorAll('article img').length`);
    const png = await run(`(() => { const c = document.createElement('canvas'); c.width = 40; c.height = 30; const g = c.getContext('2d'); g.fillStyle = '#2a6'; g.fillRect(0, 0, 40, 30); return c.toDataURL('image/png'); })()`);
    const picture = nativeImage.createFromDataURL(png);
    clipboard.writeImage(picture);
    check('(test setup) the clipboard holds the test picture', clipboard.readImage().getSize().width === 40);
    await caret('Text after the table.', 'end');
    await reloaded(() => key('v', ['control']));
    check('Ctrl+V pastes a picture from the clipboard', (await run(`active.editor.stage.querySelectorAll('article img').length`)) === imgs0 + 1);
    const tables0 = await run(`active.editor.stage.querySelectorAll('article table').length`);
    clipboard.write({ text: 'Site\tChange\nPICC\tWeekly', html: '<p>Pasted below:</p><table><tr><td style="background-color:#ffff00"><b>Site</b></td><td>Change</td></tr><tr><td>PICC</td><td>Weekly</td></tr></table>' });
    await caret('Text after the table.', 'end');
    await reloaded(() => key('v', ['control']));
    const pasted = await run(`(() => { const ts = [...active.editor.stage.querySelectorAll('article table')]; const t = ts.find((x) => x.textContent.includes('PICC')); return t ? { rows: t.rows.length, cols: t.rows[0].cells.length, first: t.rows[0].cells[0].textContent.trim(), bold: +getComputedStyle(t.rows[0].cells[0].querySelector('span')).fontWeight >= 600, bg: getComputedStyle(t.rows[0].cells[0]).backgroundColor, n: ts.length } : null; })()`);
    check('a pasted table stays a table (not one line per cell)', pasted && pasted.n === tables0 + 1 && pasted.rows === 2 && pasted.cols === 2 && pasted.first === 'Site', pasted);
    check('a pasted table keeps bold text and cell colour', pasted && pasted.bold && pasted.bg === 'rgb(255, 255, 0)', pasted);
    check('text pasted with the table comes along', await run(`active.editor.stage.textContent.includes('Pasted below:')`));
    // Copying a table in Doc Studio and pasting it gives a second copy of the table.
    await run(`(() => { const t = [...active.editor.stage.querySelectorAll('article table')].find((x) => x.textContent.includes('PICC')); const r = document.createRange(); r.setStartBefore(t); r.setEndAfter(t); t.closest('[contenteditable="true"]').focus(); getSelection().removeAllRanges(); getSelection().addRange(r); return true; })()`);
    await run(`desk.editOp('copy')`);
    await wait(300);
    await caret('Text after the table.', 'end');
    await reloaded(() => key('v', ['control']));
    check('a table copied in Doc Studio pastes as a table', (await run(`[...active.editor.stage.querySelectorAll('article table')].filter((x) => x.textContent.includes('PICC') && x.rows.length === 2).length`)) === 2, clipboard.readHTML().slice(0, 300));

    // ---------- selecting cells, merging, colour, resizing, the right-click menu
    const pickCells = (a, b) => run(`(() => { const tds = [...active.editor.stage.querySelector('article table').querySelectorAll('td')]; const find = (t) => tds.find((td) => td.textContent.includes(t)); const r = document.createRange(); r.setStart(find(${JSON.stringify(a)}).querySelector('p'), 0); r.setEnd(find(${JSON.stringify(b)}).querySelector('p'), 1); find(${JSON.stringify(a)}).closest('[contenteditable="true"]').focus(); getSelection().removeAllRanges(); getSelection().addRange(r); return true; })()`);
    await pickCells('Transparent', 'Every 7');
    await wait(200);
    check('selecting across cells shows them selected', (await run(`active.editor.stage.querySelectorAll('td.dd-cell-sel').length`)) === 2);
    const menu = await run(`(() => { const td = active.editor.stage.querySelector('td.dd-cell-sel'); const r = td.getBoundingClientRect(); td.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: r.left + 5, clientY: r.top + 5 })); return [...document.querySelectorAll('.sg-menu button')].map((b) => b.textContent); })()`);
    check('right-clicking in a table shows the table menu (rows, columns, merge, colours)', ['Insert Row Below', 'Insert Column Right', 'Delete Row', 'Merge Cells', 'Cell Colour…'].every((x) => menu.some((m) => m.startsWith(x))), menu);
    await reloaded(() => run(`([...document.querySelectorAll('.sg-menu button')].find((b) => b.textContent.startsWith('Merge Cells')).click(), true)`));
    check('Merge Cells joins the selected cells and keeps their text', await run(`(() => { const td = [...active.editor.stage.querySelector('article table').querySelectorAll('td')].find((x) => x.textContent.includes('Transparent')); return td.colSpan === 2 && td.textContent.includes('Every 7 days'); })()`));
    await caret('Topic', 'end');
    await run(`(() => { const td = [...active.editor.stage.querySelectorAll('td')].find((x) => x.textContent.includes('Topic')); const r = td.getBoundingClientRect(); td.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: r.left + 5, clientY: r.top + 5 })); [...document.querySelectorAll('.sg-menu button')].find((b) => b.textContent.startsWith('Cell Colour')).click(); return true; })()`);
    await reloaded(() => run(`(document.querySelector('.colour-pop .colour-swatch[title="Light Blue"]').click(), true)`));
    check('Cell Colour shades the cell', await run(`getComputedStyle([...active.editor.stage.querySelectorAll('td')].find((x) => x.textContent.includes('Topic'))).backgroundColor === 'rgb(222, 234, 246)'`));
    const w0 = await run(`[...active.editor.stage.querySelectorAll('td')].find((x) => x.textContent.includes('Topic')).getBoundingClientRect().width`);
    await reloaded(() => run(`(active.editor.resizeTable([...active.editor.stage.querySelectorAll('td')].find((x) => x.textContent.includes('Topic')), { width: ${Math.round(w0 + 60)} }), true)`));
    const w1 = await run(`[...active.editor.stage.querySelectorAll('td')].find((x) => x.textContent.includes('Topic')).getBoundingClientRect().width`);
    check('dragging a column border makes the column wider', w1 > w0 + 30, { w0, w1 });

    // ---------- header and footer
    await caret('Text before the table.', 'end');
    await run(`active.editor.addHeaderFooter('header').then(() => active.editor.focusHeaderFooter('header'))`);
    await wait(500);
    check('Insert > Header puts the caret in the header', await run(`(() => { const n = getSelection().anchorNode; const el = n && (n.nodeType === 1 ? n : n.parentElement); return !!(el && el.closest('section.docx > header')); })()`));
    check('the Header & Footer bar shows, with page numbers and Different First Page', await run(`(() => { const b = active.editHost.parentElement.querySelector('.hf-bar'); return !!b && !b.hidden && /Page Numbers/.test(b.textContent) && /Different First Page/.test(b.textContent); })()`));
    await type('Facility Policy');
    await run(`([...active.editHost.parentElement.querySelectorAll('.hf-bar button')].find((b) => /Close Header/.test(b.textContent)).click(), true)`);
    await wait(200);
    check('Close Header and Footer goes back to the text and hides the bar', await run(`active.editHost.parentElement.querySelector('.hf-bar').hidden`));

    // ---------- Help > Search the Menus
    await run(`(Menus.focusSearch(), true)`);
    await until(`!!document.querySelector('.cmd-palette-input')`);
    await type('margins');
    await wait(300);
    const hits = await run(`[...document.querySelectorAll('.cmd-palette-list .menu-label')].map((x) => x.textContent)`);
    check('Help > Search the Menus opens a search box, and "margins" finds Page setup', /^Page setup/i.test(hits[0] || ''), hits);
    await key('Escape');

    // ---------- the saved file
    await run(`save(active, false)`);
    await until('!active.dirty', 10000);
    const saved = await run(`(async () => { const z = await JSZip.loadAsync(${JSON.stringify(fs.readFileSync(file).toString('base64'))}, { base64: true }); return { doc: await z.file('word/document.xml').async('string'), hdr: z.file(/word\\/header\\d+\\.xml/).length ? await z.file(/word\\/header\\d+\\.xml/)[0].async('string') : '' }; })()`);
    const doc = saved.doc;
    check('saved: the typed text has the size picked before typing (20 pt)', /<w:sz w:val="40"\/>(?:(?!<\/w:r>).)*BIG/s.test(doc));
    check('saved: no invisible typing markers are left in the text', !/​/.test(doc));
    check('saved: the pasted tables and the merged cell are in the file', (doc.match(/<w:tbl>/g) || []).length === 3 && /<w:gridSpan w:val="2"\/>/.test(doc));
    check('saved: the cell colour is in the file', /<w:shd w:val="clear" w:color="auto" w:fill="DEEAF6"\/>/.test(doc));
    check('saved: the header text is in the file', /Facility Policy/.test(saved.hdr));
    check('saved: the first item has no number and the list still does', (() => { const ps = doc.split('</w:p>'); const first = ps.find((p) => p.includes('First lettered item')) || ''; const second = ps.find((p) => p.includes('Second lettered item')) || ''; return !/<w:numId w:val="1"\/>/.test(first) && /<w:numId w:val="1"\/>/.test(second); })());
    fs.writeFileSync(path.join(outDir, 'word-edit.png'), (await win.webContents.capturePage()).toPNG());
    check('no errors in the console', !errors.filter((e) => !/Autofill|ResizeObserver/.test(e)).length, errors.slice(0, 5));
  } catch (err) {
    check('no exceptions', false, err.message);
  }
  if (!clipBefore.image.isEmpty()) clipboard.writeImage(clipBefore.image);
  else if (clipBefore.text || clipBefore.html) clipboard.write({ text: clipBefore.text, html: clipBefore.html || undefined });
  else clipboard.clear();
  let pass = 0;
  for (const c of checks) { console.log(`${c.ok ? 'PASS' : 'FAIL'} ${c.name}${c.ok ? '' : ` ${JSON.stringify(c.detail === undefined ? '' : c.detail).slice(0, 400)}`}`); if (c.ok) pass++; }
  console.log(`${pass}/${checks.length} passed`);
  app.exit(pass === checks.length ? 0 : 1);
});
