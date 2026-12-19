'use strict';
// Word documents, the changes from the Word comparison (docs/WORD-COMPARISON.md): exact row heights (and text cut off
// in them, as Word prints it), 1 pt spacer lines, floating pictures placed on the page, single line spacing, the
// toolbar table button and Insert Table of any size, Table Properties, border styles, margin presets, View/Edit
// keeping the place, thumbnails following edits, no duplicate menu items and title case, every installed font,
// print preview, shapes and text boxes, wrap and position for pictures, and templates. The saved file is checked.
//   DOCSTUDIO_OUT=<dir> electron tests/word-layout-test.js
const { app, BrowserWindow } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

const outDir = process.env.DOCSTUDIO_OUT || path.join(os.tmpdir(), 'docstudio-wordlayout-out');
const userData = fs.mkdtempSync(path.join(os.tmpdir(), 'docstudio-wordlayout-'));
app.setPath('userData', userData);
fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });
require('../main.js');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const checks = [];
const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail });

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
// A worksheet like the owner's: a 1-column table of exact 0.25" rows with a 1 pt spacer line after it, a
// picture floating in front of the text 1" from the page's left and 2" from its top, and a row whose 28 pt text
// doesn't fit its exact height.
const exactRow = (text, sz) => `<w:tr><w:trPr><w:trHeight w:val="360" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr>${text ? `<w:r><w:rPr><w:sz w:val="${sz}"/></w:rPr><w:t>${text}</w:t></w:r>` : ''}</w:p></w:tc></w:tr>`;
const docXml = (pic) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>
<w:p><w:r><w:t>Worksheet title</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>${exactRow('', 0)}${exactRow('', 0)}${exactRow('Too tall for its row', 56)}${exactRow('', 0)}</w:tbl>
<w:p><w:pPr><w:spacing w:after="0"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>
<w:p><w:r><w:t>After the spacer</w:t></w:r><w:r><w:drawing>${pic}</w:drawing></w:r></w:p>
<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>`;
const picXml = `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="5" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>1828800</wp:posOffset></wp:positionV><wp:extent cx="914400" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="7" name="Sticker"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="sticker.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor>`;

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
  const until = async (js, ms = 10000) => { const t = Date.now(); while (Date.now() - t < ms) { if (await run(js)) return true; await wait(100); } return false; };
  const reloaded = async (fn) => { const before = await run('active.editor.history.length'); await fn(); return until(`active.editor.history.length > ${before}`); };
  const caretIn = (text) => run(`(() => { const p = [...active.editor.stage.querySelectorAll('article p')].find((x) => x.textContent.includes(${JSON.stringify(text)})); const r = document.createRange(); r.selectNodeContents(p); r.collapse(false); p.closest('[contenteditable="true"]').focus(); getSelection().removeAllRanges(); getSelection().addRange(r); return true; })()`);
  const saved = async (file) => run(`(async () => { const z = await JSZip.loadAsync(${JSON.stringify(fs.readFileSync(file).toString('base64'))}, { base64: true }); return z.file('word/document.xml').async('string'); })()`);
  try {
    // ---------- the test file, with a small picture made here
    const png = await run(`(() => { const c = document.createElement('canvas'); c.width = 96; c.height = 48; const g = c.getContext('2d'); g.fillStyle = '#e44'; g.fillRect(0, 0, 96, 48); return c.toDataURL('image/png').split(',')[1]; })()`);
    const bytes = await run(`(async () => { const z = new JSZip();
      z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
      z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
      z.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/sticker.png"/></Relationships>');
      z.file('word/media/sticker.png', ${JSON.stringify(png)}, { base64: true });
      z.file('word/document.xml', ${JSON.stringify(docXml(picXml))});
      return [...new Uint8Array(await z.generateAsync({ type: 'arraybuffer' }))]; })()`);
    const file = path.join(outDir, 'worksheet.docx');
    fs.writeFileSync(file, Buffer.from(bytes));
    await run(`(openPath(${JSON.stringify(file)}), true)`);
    await until('!!(active && active.viewRendered)', 15000);
    await wait(600);

    // ---------- View: exact rows, the spacer line, the floating picture, line spacing
    const rows = await run(`[...active.viewBox.querySelectorAll('tr')].map((tr) => Math.round(tr.getBoundingClientRect().height))`);
    check('rows with an exact height are exactly that tall (0.25" = 24 px), even with text too big for them', rows.length === 4 && rows.every((x) => Math.abs(x - 24) <= 1), rows);
    check('text too big for an exact row is cut off at the row, as Word prints it', await run(`(() => { const td = [...active.viewBox.querySelectorAll('td')].find((x) => x.textContent.includes('Too tall')); const clip = td.querySelector('.dd-row-clip'); return !!clip && getComputedStyle(clip).overflow === 'hidden'; })()`));
    check('a 1 pt spacer line is about 1 pt tall, not a full line', (await run(`(() => { const ps = [...active.viewBox.querySelectorAll('article > p')]; return ps[1].getBoundingClientRect().height; })()`)) < 4);
    const pic = await run(`(() => { const img = active.viewBox.querySelector('article img'); const el = img.parentElement; const sec = el.closest('section.docx'); const sr = sec.getBoundingClientRect(), r = el.getBoundingClientRect(); return { pos: getComputedStyle(el).position, x: Math.round(r.left - sr.left), y: Math.round(r.top - sr.top), w: Math.round(r.width), pages: active.viewBox.querySelectorAll('section.docx').length }; })()`);
    check('a picture floating in front of the text is placed where Word puts it (1" from the left, 2" from the top of its page)', pic.pos === 'absolute' && Math.abs(pic.x - 96) <= 2 && Math.abs(pic.y - 192) <= 2 && Math.abs(pic.w - 96) <= 2, pic);
    check('the floating picture doesn\'t push text onto another page', pic.pages === 1, pic);
    check('Word pages use the font\'s own line height, not the app\'s 1.45', await run(`getComputedStyle(active.viewBox.querySelector('.docx-view')).lineHeight === 'normal'`));

    // ---------- Edit: the same rows and picture
    await run(`setMode(active, 'edit')`);
    await until('!!(active.editor && active.editor.stage && active.editor.stage.querySelector("td"))', 15000);
    await wait(900);
    const erows = await run(`[...active.editor.stage.querySelectorAll('article tr')].map((tr) => Math.round(tr.getBoundingClientRect().height))`);
    check('Edit: exact rows are the same height as in View', erows.every((x) => Math.abs(x - 24) <= 1), erows);
    const epic = await run(`(() => { const el = active.editor.stage.querySelector('article img').parentElement; const sec = el.closest('section.docx'); const sr = sec.getBoundingClientRect(), r = el.getBoundingClientRect(); return { pos: getComputedStyle(el).position, x: Math.round(r.left - sr.left), y: Math.round(r.top - sr.top) }; })()`);
    check('Edit: the floating picture is in the same place as in View', epic.pos === 'absolute' && Math.abs(epic.x - 96) <= 2 && Math.abs(epic.y - 192) <= 2, epic);

    // ---------- the toolbar table button and Insert Table of any size
    await caretIn('After the spacer');
    const tables0 = await run(`active.editor.stage.querySelectorAll('article table').length`);
    await reloaded(() => run(`(() => { const b = [...document.querySelectorAll('button.tool')].find((x) => x.offsetParent && x.title === 'Insert table'); b.click(); const cell = [...document.querySelectorAll('.grid-picker .grid-cell')].find((c) => c.dataset.r === '3' && c.dataset.c === '2'); cell.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); return true; })()`));
    check('the toolbar table button inserts the table picked (3 × 2)', await run(`(() => { const ts = [...active.editor.stage.querySelectorAll('article table')]; const t = ts[ts.length - 1]; return ts.length === ${tables0 + 1} && t.rows.length === 3 && t.rows[0].cells.length === 2; })()`));
    await caretIn('After the spacer');
    await run(`(() => { const b = [...document.querySelectorAll('button.tool')].find((x) => x.offsetParent && x.title === 'Insert table'); b.click(); return true; })()`);
    check('the table picker has Insert Table… for any size', await run(`!!document.querySelector('.grid-picker .grid-more')`));
    await run(`(document.querySelector('.grid-picker .grid-more').dispatchEvent(new MouseEvent('mousedown', { bubbles: true })), true)`);
    await until(`!!document.querySelector('.form-dialog [name="rows"]')`);
    await reloaded(() => run(`(() => { const f = document.querySelector('.form-dialog'); f.querySelector('[name="cols"]').value = '1'; f.querySelector('[name="rows"]').value = '24'; f.querySelector('button[type="submit"]').click(); return true; })()`));
    check('Insert Table… makes a 24-row table (more than the picker\'s 10)', await run(`[...active.editor.stage.querySelectorAll('article table')].some((t) => [...t.rows].filter((r) => !r.classList.contains('dd-layout')).length === 24 && t.rows[0].cells.length === 1)`));

    // ---------- Table Properties and borders on the 24-row table
    const cellsOf = `[...[...active.editor.stage.querySelectorAll('article table')].find((t) => [...t.rows].filter((r) => !r.classList.contains('dd-layout')).length === 24).querySelectorAll('tr:not(.dd-layout) > td')]`;
    const props = await run(`active.editor.tablePropsOf(${cellsOf}[0])`);
    check('Table Properties reads the cell (width in twips, height automatic)', props && props.width > 1000 && props.height === 0, props);
    await reloaded(() => run(`active.editor.setTableProps(${cellsOf}, { height: 605, rule: 'exact', vAlign: 'center', margins: { top: 0, bottom: 0, left: 144, right: 144 } })`));
    const tall = await run(`${cellsOf}.slice(0, 3).map((td) => Math.round(td.closest('tr').getBoundingClientRect().height))`);
    check('Table Properties sets an exact row height for the selected rows (0.42")', tall.every((x) => Math.abs(x - 40) <= 1), tall);
    await reloaded(() => run(`active.editor.cellBorders([${cellsOf}[0]], { style: 'dashed', size: 4, color: '#808080', apply: 'bottom' })`));
    check('the bottom border of a row can be dashed (the middle line of a writing row), and the next row keeps its own', await run(`getComputedStyle(${cellsOf}[0]).borderBottomStyle === 'dashed' && getComputedStyle(${cellsOf}[1]).borderBottomStyle !== 'dashed'`), await run(`[${cellsOf}[0].getAttribute('style'), ${cellsOf}[1].getAttribute('style')]`));
    await run(`(DocTools.tableBorders(active.editor, [${cellsOf}[0]]), true)`);
    check('the Table Borders box offers styles, widths and which lines', await run(`(() => { const f = document.querySelector('.form-dialog'); const ok = !!f && [...f.querySelector('[name="style"]').options].some((o) => o.value === 'dashSmallGap') && [...f.querySelector('[name="apply"]').options].some((o) => o.value === 'insideH'); f.querySelector('button[type="button"]').click(); return ok; })()`));

    // ---------- Page setup presets
    await run(`(DocTools.pageSetup(active.editor), true)`);
    await until(`!!document.querySelector('.form-dialog [name="preset"]')`);
    const preset = await run(`(() => { const f = document.querySelector('.form-dialog'); const s = f.querySelector('[name="preset"]'); const was = s.value; s.value = 'narrow'; s.dispatchEvent(new Event('change')); const v = ['top', 'bottom', 'left', 'right'].map((k) => f.querySelector('[name="' + k + '"]').value); const title = f.querySelector('h3').textContent; f.querySelector('button[type="button"]').click(); return { was, v, title }; })()`);
    check('Page Setup has Word\'s margin presets; Narrow fills in 0.5" margins', preset.v.every((x) => x === '0.50'), preset);
    check('dialog titles are in title case', preset.title === 'Page Setup', preset.title);

    // ---------- menus: no duplicates, title case, search keywords still work
    const ins = await run(`Menus.build().then((m) => m.find((x) => x.name === 'Insert').items.filter((i) => i.label).map((i) => i.label))`);
    check('the Insert menu has no duplicates (Table…, not also Insert table)', ins.includes('Table…') && !ins.includes('Insert table') && !ins.includes('Add comment'), ins);
    await run(`(Menus.show(1), true)`);
    await wait(300);
    const shown = await run(`[...document.querySelectorAll('.menu-panel .menu-label')].map((x) => x.textContent)`);
    check('menu items show in title case', shown.includes('Paste Without Formatting') && shown.includes('Select All'), shown);
    await run(`(Menus.close(), true)`);

    // ---------- every installed font
    const fonts = await run(`(async () => { await desk.fonts(); await new Promise((r) => setTimeout(r, 300)); const s = [...document.querySelectorAll('.font-select')].find((x) => x.offsetParent); return s.options.length; })()`);
    check('the font list has the fonts installed on this PC (more than the 13 common ones)', fonts > 20, fonts);

    // ---------- shapes and text boxes
    await caretIn('After the spacer');
    await reloaded(() => run(`active.editor.insertShape({ geom: 'ellipse', w: 914400, h: 457200, fill: '#ffcc00', line: '#000000', lineW: 12700, text: 'Hi!', wrap: 'inline' })`));
    check('Insert > Shape draws the shape with its text', await run(`(() => { const s = active.editor.stage.querySelector('.dd-shape'); return !!s && !!s.querySelector('ellipse') && s.textContent.includes('Hi!') && Math.round(s.getBoundingClientRect().width) === 96; })()`));
    await caretIn('After the spacer');
    await reloaded(() => run(`active.editor.insertShape({ geom: 'rect', textBox: true, w: 1828800, h: 457200, fill: '#ffffff', line: '#000000', lineW: 12700, text: 'Name: ______', wrap: 'front' })`));
    check('a text box in front of the text floats', await run(`(() => { const s = [...active.editor.stage.querySelectorAll('.dd-shape')].find((x) => x.textContent.includes('Name:')); return !!s && getComputedStyle(s).position === 'absolute'; })()`));

    // ---------- wrap and position for a picture: the floating picture goes in line, and back in front, then moves
    const picId = await run(`active.editor.stage.querySelector('article img').parentElement.dataset.ddPic`);
    await reloaded(() => run(`active.editor.setImage({ id: ${JSON.stringify(picId)}, wrap: 'inline' })`));
    check('Wrap Text: a floating picture can go in line with the text', await run(`getComputedStyle(active.editor.stage.querySelector('article img').parentElement).position !== 'absolute'`));
    await reloaded(() => run(`active.editor.setImage({ id: ${JSON.stringify(picId)}, wrap: 'front', pos: { x: 2 * 914400, y: 3 * 914400 } })`));
    const moved = await run(`(() => { const el = active.editor.stage.querySelector('[data-dd-pic="${picId}"]'); const sec = el.closest('section.docx'); const sr = sec.getBoundingClientRect(), r = el.getBoundingClientRect(); return { pos: getComputedStyle(el).position, x: Math.round(r.left - sr.left), y: Math.round(r.top - sr.top) }; })()`);
    check('…and back in front of the text, at a place on the page (2" × 3")', moved.pos === 'absolute' && Math.abs(moved.x - 192) <= 2 && Math.abs(moved.y - 288) <= 2, moved);

    // ---------- View and Edit keep the place; thumbnails follow edits
    await run(`(active.editBox.scrollTop = 0, true)`);
    await run(`setMode(active, 'view')`);
    await until('!!active.viewRendered && !active.viewBox.hidden');
    await run(`setMode(active, 'edit')`);
    await wait(500);
    check('switching to Edit doesn\'t jump down the page', (await run('active.editBox.scrollTop')) < 40, await run('active.editBox.scrollTop'));
    await caretIn('Worksheet title');
    await run(`(document.execCommand('insertText', false, ' Week 3'), true)`);
    await until(`[...document.querySelectorAll('#thumbs .thumb-slot')].some((t) => t.textContent.includes('Week 3'))`, 6000);
    check('the page thumbnails follow the edits', await run(`[...document.querySelectorAll('#thumbs .thumb-slot')].some((t) => t.textContent.includes('Week 3'))`));

    // ---------- print preview
    await run(`(doPrint(), true)`);
    await until(`!!document.querySelector('.print-preview iframe')`, 10000);
    check('Print shows the pages in the Print box, with Print and Save as PDF…', await run(`(() => { const b = document.querySelector('.print-preview'); return !!b && [...b.querySelectorAll('.dialog-actions button')].some((x) => x.textContent === 'Print') && /Save as PDF…/.test(b.textContent) && /\\d+ page/.test(b.textContent); })()`));
    await run(`([...document.querySelectorAll('.print-preview button')].find((x) => x.textContent === 'Close').click(), true)`);

    // ---------- the saved file
    await run(`save(active, false)`);
    await until('!active.dirty', 10000);
    const doc = await saved(file);
    check('saved: exact row heights and the dashed borders', /<w:trHeight w:val="605" w:hRule="exact"\/>/.test(doc) && /<w:bottom w:val="dashed" w:sz="4" w:space="0" w:color="808080"\/>/.test(doc));
    check('saved: the shapes are Word shapes (DrawingML), with their text', /<wps:wsp/.test(doc) && /prst="ellipse"/.test(doc) && /Hi!/.test(doc) && /txBox="1"/.test(doc));
    check('saved: the picture floats in front of the text at 2" × 3" from the page corner', /<wp:positionH relativeFrom="page"><wp:posOffset>1828800<\/wp:posOffset>/.test(doc) && /<wp:positionV relativeFrom="page"><wp:posOffset>2743200<\/wp:posOffset>/.test(doc) && /behindDoc="0"/.test(doc));

    // ---------- templates
    await run(`(saveAsTemplate(active), true)`);
    await until(`!!document.querySelector('.form-dialog [name="name"]')`);
    await run(`(() => { const f = document.querySelector('.form-dialog'); f.querySelector('[name="name"]').value = 'Writing Sheet'; f.querySelector('button[type="submit"]').click(); return true; })()`);
    await until(`desk.templates().then((l) => l.some((t) => t.name === 'Writing Sheet'))`);
    check('Save as Template keeps the document in the templates folder', fs.existsSync(path.join(userData, 'templates', 'Writing Sheet.docx')));
    const n0 = await run('tabs.length');
    await run(`(templatePicker(), true)`);
    await until(`!!document.querySelector('.template-dialog .template-open')`);
    await run(`(document.querySelector('.template-dialog .template-open').click(), true)`);
    await until(`tabs.length > ${n0} && !!active.data`, 10000);
    check('New From Template opens an untitled copy of it', await run(`!active.path && /^Writing Sheet \\d+\\.docx$/.test(active.name) && active.kind === 'docx'`), await run('active.name'));

    fs.writeFileSync(path.join(outDir, 'word-layout.png'), (await win.webContents.capturePage()).toPNG());
    check('no errors in the console', !errors.filter((e) => !/Autofill|ResizeObserver/.test(e)).length, errors.slice(0, 5));
  } catch (err) {
    check('no exceptions', false, err.message);
  }
  let pass = 0;
  for (const c of checks) { console.log(`${c.ok ? 'PASS' : 'FAIL'} ${c.name}${c.ok ? '' : ` ${JSON.stringify(c.detail === undefined ? '' : c.detail).slice(0, 500)}`}`); if (c.ok) pass++; }
  console.log(`${pass}/${checks.length} passed`);
  app.exit(pass === checks.length ? 0 : 1);
});
