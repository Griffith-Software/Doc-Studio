'use strict';
// The Print box (renderer/app.js doPrint): the preview with the printer, copies, orientation, pages, colour, paper and
// two-sided choices beside it, in one window. Changing the orientation or paper redraws the preview; page numbers are
// checked; Print and More Settings hand the choices on (the test stops there, so nothing reaches a real printer); the
// choices are remembered. Word pages print one per sheet at the document's own page size (they used to spill onto
// a second sheet each). Markdown is scaled to the paper, one scale for the whole document, inside white borders.
//   DOCSTUDIO_OUT=<dir> electron tests/print-test.js
const { app, BrowserWindow, nativeTheme } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

const outDir = process.env.DOCSTUDIO_OUT || path.join(os.tmpdir(), 'docstudio-print-out');
app.setPath('userData', fs.mkdtempSync(path.join(os.tmpdir(), 'docstudio-print-')));
fs.mkdirSync(outDir, { recursive: true });
require('../main.js');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const checks = [];
const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail });

app.whenReady().then(async () => {
  let win;
  while (!(win = BrowserWindow.getAllWindows()[0])) await wait(100);
  win.setPosition(-3000, 0);
  win.setSize(1400, 900);
  await new Promise((r) => (win.webContents.isLoading() ? win.webContents.once('did-finish-load', r) : r()));
  const run = async (js) => {
    const r = await win.webContents.executeJavaScript(`(async () => { try { return await (${js}); } catch (e) { return { __err: e.stack || String(e) }; } })()`);
    if (r && r.__err) throw new Error(`${js.slice(0, 120)}\n${r.__err}`);
    return r;
  };
  const errors = [];
  win.webContents.on('console-message', (_e, level, message) => { if (level >= 3) errors.push(message); });

  try {
    await wait(1500);
    // A three-page Word document.
    const bytes = await run(`desk.docxFromHtml('<h1>Print Test</h1>' + Array.from({ length: 140 }, (_, i) => '<p>Line ' + (i + 1) + ' of the print test.</p>').join(''), 'Print Test').then((b) => Array.from(new Uint8Array(b)))`);
    const docx = path.join(outDir, 'print-test.docx');
    fs.writeFileSync(docx, Buffer.from(bytes));
    await run(`(openPath(${JSON.stringify(docx)}), true)`);
    await wait(2500);

    // Stand in for sending: record the choices instead (no paper is used).
    await run(`(window.__sent = [], printNow = async (c) => { window.__sent.push(c); }, true)`);
    await run(`(doPrint(), true)`);
    for (let i = 0; i < 60 && !(await run(`!!document.querySelector('.print-preview') && !document.querySelector('.print-side select').disabled`)); i++) await wait(250);
    await wait(800);
    const box = await run(`(() => {
      const b = document.querySelector('.print-preview');
      return {
        title: b.querySelector('h3').textContent, count: b.querySelector('.print-preview-head .muted').textContent,
        labels: [...b.querySelectorAll('.print-field > span:first-child')].map((x) => x.textContent),
        printers: [...b.querySelectorAll('.print-field select')[0].options].map((o) => o.textContent),
        papers: [...b.querySelectorAll('.print-field select')[4].options].map((o) => o.value), paperText: b.querySelectorAll('.print-field select')[4].options[0].textContent,
        locked: b.querySelectorAll('.print-field select')[1].disabled && b.querySelectorAll('.print-field select')[4].disabled,
        notes: [...b.querySelectorAll('.print-field .print-note')].map((x) => x.textContent).join(' | '),
        wordPages: active.body.querySelectorAll('.docx-wrapper > section.docx').length,
        buttons: [...b.querySelectorAll('.dialog-actions button')].map((x) => x.textContent),
        more: !!b.querySelector('.print-more'), frame: !!b.querySelector('.print-preview-frame').src,
        windows: document.querySelectorAll('.print-preview').length,
      };
    })()`);
    check('Print opens one box titled Print with the preview', box.title === 'Print' && box.frame && box.windows === 1, JSON.stringify(box));
    check('the settings are beside the preview', box.labels.join('|') === 'Printer|Copies|Orientation|Pages|Colour|Paper Size|Print on Both Sides', box.labels.join('|'));
    check("Windows' printers are listed, the default marked", box.printers.length >= 1 && box.printers.some((p) => /\(Default\)$/.test(p)), box.printers.join(', '));
    check("a Word document's paper shows its own size", box.papers.length === 1 && /^[\d.]+ × [\d.]+ in$/.test(box.paperText), box.paperText);
    check('the buttons are Close, Save as PDF… and Print, with More Settings…', box.buttons.join('|') === 'Close|Save as PDF…|Print' && box.more, box.buttons.join('|'));
    check('each Word page prints on one sheet', box.wordPages >= 2 && parseInt(box.count, 10) === box.wordPages, `${box.count} for ${box.wordPages} Word pages`);
    check("a Word document's orientation and paper come from the document", box.locked && /set by the document/i.test(box.notes), JSON.stringify(box));
    await run(`(document.querySelector('.print-preview-back').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), true)`);
    await wait(2500);

    // A Markdown file (text that flows onto any paper).
    const md = path.join(outDir, 'print-test.md');
    fs.writeFileSync(md, '# Print Test\n\n' + Array.from({ length: 160 }, (_, i) => `Line ${i + 1} of the print test.\n`).join('\n'));
    await run(`(openPath(${JSON.stringify(md)}), true)`);
    await wait(2000);
    await run(`(doPrint(), true)`);
    for (let i = 0; i < 60 && !(await run(`!!document.querySelector('.print-preview') && !document.querySelector('.print-side select').disabled`)); i++) await wait(250);
    await wait(800);
    const portraitPages = parseInt(await run(`document.querySelector('.print-preview-head .muted').textContent`), 10);
    check('the page count is shown', portraitPages >= 2, String(portraitPages));
    const papers = await run(`[...document.querySelectorAll('.print-field select')[4].options].map((o) => o.value)`);
    check('paper sizes are offered for text that flows', ['Letter', 'A4'].every((p) => papers.includes(p)), papers.join(','));

    // Markdown on paper, in the dark theme: white margins of half an inch, one scale for the whole document, and
    // everything inside the margins.
    const paperCheck = (text, opts) => run(`(async () => {
      await openPath(${JSON.stringify(text)}); await new Promise((r) => setTimeout(r, 1500));
      const o = ${JSON.stringify(opts)};
      preparePrint(o);
      const md = document.querySelector('#print-root .markdown-body'); const zoom = +md.style.zoom;
      const pdf = await desk.printPreview(o); endPrint();
      const doc = await DDPdf.pdfjs.getDocument({ data: new Uint8Array(pdf) }).promise;
      const pages = []; const sizes = new Set();
      for (let i = 1; i <= doc.numPages; i++) {
        const p = await doc.getPage(i), vp = p.getViewport({ scale: 1 });
        const c = document.createElement('canvas'); c.width = Math.round(vp.width); c.height = Math.round(vp.height);
        const x = c.getContext('2d'); await p.render({ canvasContext: x, viewport: vp }).promise;
        const d = x.getImageData(0, 0, c.width, c.height).data; let l = c.width, r = 0, t = c.height, b = 0;
        for (let y = 0; y < c.height; y++) for (let q = 0; q < c.width; q++) { const k = (y * c.width + q) * 4; if (d[k] + d[k + 1] + d[k + 2] < 700) { l = Math.min(l, q); r = Math.max(r, q); t = Math.min(t, y); b = Math.max(b, y); } }
        const tc = await p.getTextContent();
        for (const it of tc.items) if (/^Same size/.test(it.str)) sizes.add(Math.hypot(it.transform[0], it.transform[1]).toFixed(1));
        pages.push({ left: l, right: c.width - r, top: t, bottom: c.height - b, text: tc.items.map((it) => it.str).join(' ') });
      }
      return { zoom, pages, sizes: [...sizes] };
    })()`);
    const inside = (r) => r.pages.every((p) => Math.min(p.left, p.right, p.top, p.bottom) >= 33);
    const brief = (r) => JSON.stringify({ zoom: r.zoom, sizes: r.sizes, pages: r.pages.map(({ text, ...m }) => m) });
    const filler = Array.from({ length: 60 }, (_, i) => `Same size line ${i + 1}.\n`).join('\n');
    const tableOf = (cols, rows) => `|${Array.from({ length: cols }, (_, i) => `Heading${i}`).join('|')}|\n|${'---|'.repeat(cols)}\n${Array.from({ length: rows }, (_, r) => `|${Array.from({ length: cols }, (_, i) => `r${r}value${i}`).join('|')}|`).join('\n')}\n`;
    const file = (name, text) => { const f = path.join(outDir, name); fs.writeFileSync(f, text); return f; };
    await run(`(document.querySelector('.print-preview-back').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), true)`);
    const wasTheme = nativeTheme.themeSource;
    nativeTheme.themeSource = 'dark';
    const plain = await paperCheck(file('plain.md', `# Plain\n\n${tableOf(4, 8)}\n${filler}`), { paper: 'Letter' });
    check('Markdown prints on white paper with half-inch borders, at full size when it fits', inside(plain) && plain.zoom === 1, brief(plain));
    const wide = await paperCheck(file('wide.md', `${filler}\n${tableOf(11, 6)}\n${filler}`), { paper: 'Letter' });
    check('a wide table is scaled to fit inside the borders', inside(wide) && wide.zoom < 1 && wide.zoom >= 0.6, brief(wide));
    check('every page has the same text size', wide.pages.length >= 2 && wide.sizes.length === 1, brief(wide));
    const wideLand = await paperCheck(path.join(outDir, 'wide.md'), { paper: 'Letter', landscape: true });
    check('the scale follows the orientation', inside(wideLand) && wideLand.zoom > wide.zoom, brief(wideLand));
    const kept = await paperCheck(file('kept.md', `${filler.split('\n').slice(0, 40).join('\n')}\n\n${tableOf(4, 16)}`), { paper: 'Letter' });
    check('a table that fits on a page is not split over two', kept.pages.filter((p) => /r\d+value0/.test(p.text)).length === 1, brief(kept));
    const long = await paperCheck(file('long.md', `# Long\n\nIntro.\n\n${tableOf(4, 80)}`), { paper: 'Letter' });
    check('a table longer than a page starts under its heading', inside(long) && /r0value0/.test(long.pages[0].text) && /r79value0/.test(long.pages[long.pages.length - 1].text), brief(long));
    const code = await paperCheck(file('code.md', `# Code\n\n\`\`\`\n${'const aLongLine = somethingElse(); '.repeat(9)}LASTWORD\n\`\`\`\n`), { paper: 'Letter' });
    check('a very long code line wraps instead of being cut off', inside(code) && /LASTWORD/.test(code.pages.map((p) => p.text).join(' ')), brief(code));
    nativeTheme.themeSource = wasTheme;
    await run(`(openPath(${JSON.stringify(md)}), true)`);
    await wait(1000);
    await run(`(doPrint(), true)`);
    for (let i = 0; i < 60 && !(await run(`!!document.querySelector('.print-preview') && !document.querySelector('.print-side select').disabled`)); i++) await wait(250);
    await wait(500);

    // Landscape redraws the preview (more pages for the same text).
    await run(`(() => { const s = document.querySelectorAll('.print-field select')[1]; s.value = 'landscape'; s.dispatchEvent(new Event('change')); return true; })()`);
    for (let i = 0; i < 40 && /Updating/.test(await run(`document.querySelector('.print-preview-head .muted').textContent`)); i++) await wait(250);
    const landscapePages = parseInt(await run(`document.querySelector('.print-preview-head .muted').textContent`), 10);
    check('Landscape redraws the preview', landscapePages > portraitPages, `${portraitPages} -> ${landscapePages}`);

    // Pages: bad numbers stop Print; good ones are passed on.
    const pages = await run(`(async () => {
      const b = document.querySelector('.print-preview');
      const which = b.querySelectorAll('.print-field select')[2]; which.value = 'some'; which.dispatchEvent(new Event('change'));
      const input = b.querySelector('.print-pages input'); const print = [...b.querySelectorAll('.dialog-actions button')].pop();
      input.value = '1-99'; input.dispatchEvent(new Event('input')); const badOff = print.disabled; const note = b.querySelector('.print-pages .print-note').textContent;
      input.value = '1, 2'; input.dispatchEvent(new Event('input')); const goodOn = !print.disabled;
      return { badOff, note, goodOn, shown: !input.hidden };
    })()`);
    check('page numbers past the end stop Print, with a note', pages.badOff && /from 1 to \d+/.test(pages.note) && pages.shown, JSON.stringify(pages));
    check('good page numbers allow Print', pages.goodOn, JSON.stringify(pages));

    // Print hands on the choices.
    const sent = await run(`(async () => {
      const b = document.querySelector('.print-preview');
      const sel = b.querySelectorAll('.print-field select');
      b.querySelector('.print-field input[type=number]').value = '2';
      sel[3].value = 'bw'; sel[4].value = 'A4'; sel[4].dispatchEvent(new Event('change')); sel[5].value = 'longEdge';
      await new Promise((r) => setTimeout(r, 2500));
      [...b.querySelectorAll('.dialog-actions button')].pop().click();
      await new Promise((r) => setTimeout(r, 300));
      return { sent: window.__sent[0], open: !!document.querySelector('.print-preview') };
    })()`);
    const c = sent.sent || {};
    check('Print sends the choices straight to the printer and closes the box', !sent.open && c.dialog === false && c.page === null && c.copies === 2 && c.landscape === true && c.color === false && c.sides === 'longEdge' && c.paper === 'A4' && JSON.stringify(c.pages) === '[{"from":1,"to":1},{"from":2,"to":2}]' && !!c.printer, JSON.stringify(sent));

    // The choices are remembered (not the pages or copies); More Settings opens Windows' dialog with them.
    await run(`(doPrint(), true)`);
    for (let i = 0; i < 60 && !(await run(`!!document.querySelector('.print-preview') && !document.querySelector('.print-side select').disabled`)); i++) await wait(250);
    await wait(500);
    const again = await run(`(async () => {
      const b = document.querySelector('.print-preview'); const sel = b.querySelectorAll('.print-field select');
      const r = { turn: sel[1].value, colour: sel[3].value, paper: sel[4].value, sides: sel[5].value, pages: sel[2].value, copies: b.querySelector('.print-field input[type=number]').value };
      b.querySelector('.print-more').click(); await new Promise((res) => setTimeout(res, 300));
      r.more = window.__sent[1] && window.__sent[1].dialog === true; r.closed = !document.querySelector('.print-preview');
      return r;
    })()`);
    check('the printer settings are remembered next time', again.turn === 'landscape' && again.colour === 'bw' && again.paper === 'A4' && again.sides === 'longEdge' && again.pages === 'all' && again.copies === '1', JSON.stringify(again));
    check("More Settings… opens Windows' print dialog with the choices", again.more && again.closed, JSON.stringify(again));

    // Close and Escape leave without printing.
    await run(`(doPrint(), true)`);
    for (let i = 0; i < 40 && !(await run(`!!document.querySelector('.print-preview')`)); i++) await wait(250);
    await run(`(document.querySelector('.print-preview-back').dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true })), true)`);
    await wait(300);
    check('Escape closes the box without printing', !(await run(`!!document.querySelector('.print-preview')`)) && (await run(`window.__sent.length`)) === 2);
    await wait(2000); // the printer list may still be arriving for the closed box
  } catch (err) {
    check('the suite ran to the end', false, err.stack || String(err));
  }

  check('no errors in the console', !errors.length, errors.slice(0, 5).join('\n'));
  for (const c of checks) console.log(`${c.ok ? 'PASS' : 'FAIL'} ${c.name}${c.ok ? '' : ` ${JSON.stringify(c.detail || '')}`}`);
  const passed = checks.filter((c) => c.ok).length;
  console.log(`${passed}/${checks.length} passed`);
  app.exit(passed === checks.length ? 0 : 1);
});
