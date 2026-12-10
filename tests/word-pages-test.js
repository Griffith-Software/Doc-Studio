'use strict';
// Word pages in View and Edit (docs/WORD-COMPARISON.md, section 6): headers and footers on every page as Word
// shows them (a first page with its own empty footer, a section without its own header and footer using the one
// before's, page numbers from the PAGE field), tab stops from the paragraph style, a page-break-only paragraph, and a
// long table that carries on across pages repeating its heading row. Edit must show the same pages, and saving after
// an edit must keep the document's own rows and fields (nothing the page layout adds is saved).
//   DOCSTUDIO_OUT=<dir> electron tests/word-pages-test.js
const { app, BrowserWindow } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

const outDir = process.env.DOCSTUDIO_OUT || path.join(os.tmpdir(), 'docstudio-wordpages-out');
app.setPath('userData', fs.mkdtempSync(path.join(os.tmpdir(), 'docstudio-wordpages-')));
fs.rmSync(outDir, { recursive: true, force: true });
fs.mkdirSync(outDir, { recursive: true });
require('../main.js');

const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const checks = [];
const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail });

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS = `xmlns:w="${W}" xmlns:r="${R}"`;
const ROWS = 70;
const row = (text, head) => `<w:tr>${head ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}<w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4680" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:t>${head ? 'Amount' : `$${text.length * 10}`}</w:t></w:r></w:p></w:tc></w:tr>`;
const rows = [row('Heading row', true)];
for (let i = 1; i < ROWS; i++) rows.push(row(`Item ${i}`));
const sect = (extra) => `<w:sectPr>${extra}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`;
const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>
<w:p><w:r><w:t>Cover page</w:t></w:r></w:p>
<w:p><w:r><w:br w:type="page"/></w:r></w:p>
<w:p><w:r><w:t>Body start</w:t></w:r></w:p>
<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4680"/><w:gridCol w:w="4680"/></w:tblGrid>${rows.join('')}</w:tbl>
<w:p><w:pPr>${sect('<w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/><w:footerReference w:type="first" r:id="rId3"/><w:titlePg/>')}</w:pPr></w:p>
<w:p><w:r><w:t>Second section text</w:t></w:r></w:p>
${sect('')}</w:body></w:document>`;
const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="FooterRight"><w:name w:val="Footer Right"/><w:basedOn w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="right" w:pos="9360"/></w:tabs><w:spacing w:after="0"/></w:pPr></w:style></w:styles>`;
const headerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${NS}><w:p><w:r><w:t>Report header</w:t></w:r></w:p></w:hdr>`;
const footerXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${NS}><w:p><w:pPr><w:pStyle w:val="FooterRight"/></w:pPr><w:r><w:t>Footer text</w:t></w:r><w:r><w:tab/></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>9</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>`;
const firstFooterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${NS}><w:p/></w:ftr>`;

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
  try {
    const bytes = await run(`(async () => { const z = new JSZip();
      z.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/><Override PartName="/word/footer2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>');
      z.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
      z.file('word/_rels/document.xml.rels', '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
      z.file('word/document.xml', ${JSON.stringify(docXml)});
      z.file('word/styles.xml', ${JSON.stringify(stylesXml)});
      z.file('word/header1.xml', ${JSON.stringify(headerXml)});
      z.file('word/footer1.xml', ${JSON.stringify(footerXml)});
      z.file('word/footer2.xml', ${JSON.stringify(firstFooterXml)});
      return [...new Uint8Array(await z.generateAsync({ type: 'arraybuffer' }))]; })()`);
    const file = path.join(outDir, 'pages.docx');
    fs.writeFileSync(file, Buffer.from(bytes));
    await run(`(openPath(${JSON.stringify(file)}), true)`);
    await until('!!(active && active.viewRendered)', 15000);
    await wait(1200);

    // ---------- View
    const view = await run(`(() => {
      const pages = [...active.viewBox.querySelectorAll('section.docx')];
      return pages.map((p) => { const f = p.querySelector(':scope > footer'); const h = p.querySelector(':scope > header'); const tab = f && f.querySelector('.dd-tab');
        return { footer: f ? f.textContent.trim() : '', header: h ? h.textContent.trim() : '', tab: tab ? tab.getBoundingClientRect().width : 0, text: p.querySelector('article').textContent.slice(0, 30), splitHead: [...p.querySelectorAll('table[data-dd-split]')].some((t) => t.rows[0].textContent.includes('Heading row')) }; });
    })()`);
    const n = view.length;
    check('View: the cover, then the body on a page of its own (the page-break line makes no blank page)', n >= 4 && /Cover page/.test(view[0].text) && /Body start/.test(view[1].text), view.map((v) => v.text));
    check('View: no footer on the first page (its own first-page footer is empty)', !/Footer text/.test(view[0].footer), view[0].footer);
    check('View: every other page has the footer with its own page number', view.slice(1).every((v, i) => v.footer.replace(/\s/g, '') === `Footertext${i + 2}`), view.map((v) => v.footer));
    check('View: the footer\'s tab lines the number up on the right (the tab stop comes from the paragraph style)', view.slice(1).every((v) => v.tab > 200), view.map((v) => Math.round(v.tab)));
    check('View: the long table carries on to the next page with its heading row repeated', view.some((v) => v.splitHead));
    check('View: the second section, which has no header or footer of its own, uses the first one\'s', /Second section/.test(view[n - 1].text) && view[n - 1].header === 'Report header' && /Footer text/.test(view[n - 1].footer), view[n - 1]);

    // ---------- Edit
    await run(`setMode(active, 'edit')`);
    await until('!!(active.editor && active.editor.stage && active.editor.pages && active.editor.pages.length)', 15000);
    await wait(1500);
    const edit = await run(`(() => {
      const ed = active.editor, st = ed.stage;
      const visible = (el) => el && getComputedStyle(el).visibility !== 'hidden';
      const footers = ed.pages.map((pg) => {
        const sec = pg.section, top = pg.top, bottom = pg.top + pg.height;
        const els = [...sec.querySelectorAll(':scope > .dd-hf-clone, :scope > footer')].filter((e) => visible(e) && e.offsetTop >= top + pg.height / 2 && e.offsetTop < bottom);
        return els.map((e) => { const c = e.cloneNode(true); return e.tagName === 'FOOTER' ? e.innerText.replace(/\\s/g, '') : c.textContent.replace(/\\s/g, ''); }).join('|');
      });
      const tab = st.querySelector('.dd-hf-clone .dd-tab');
      return { pages: ed.pages.length, footers, gaps: st.querySelectorAll('tr.dd-row-gap').length, heads: [...st.querySelectorAll('tr.dd-layout:not(.dd-row-gap)')].filter((r) => r.textContent.includes('Heading row')).length, tab: tab ? tab.getBoundingClientRect().width : 0 };
    })()`);
    check('Edit: the same number of pages as View', edit.pages === n, { edit: edit.pages, view: n });
    check('Edit: the long table carries on to the next page with its heading row repeated', edit.gaps >= 1 && edit.heads === edit.gaps, edit);
    check('Edit: no footer on the first page; the others show the footer with their own page number', edit.footers[0] === '' && edit.footers.slice(1).every((f, i) => f === `Footertext${i + 2}`), edit.footers);
    check('Edit: the footer copies line the number up on the right', edit.tab > 200, edit.tab);

    // An edit in a row on the second page of the table, then save: the document's own rows and fields only.
    await run(`(() => { const st = active.editor.stage; const gap = st.querySelector('tr.dd-row-gap'); let r = gap.nextElementSibling; while (r && r.classList.contains('dd-layout')) r = r.nextElementSibling; const p = r.querySelector('p'); const range = document.createRange(); range.selectNodeContents(p); range.collapse(false); p.closest('[contenteditable="true"]').focus(); getSelection().removeAllRanges(); getSelection().addRange(range); document.execCommand('insertText', false, ' edited'); return true; })()`);
    await run(`save(active, false)`);
    await until('!active.dirty', 10000);
    const { doc, foot } = await run(`(async () => { const z = await JSZip.loadAsync(${JSON.stringify(fs.readFileSync(file).toString('base64'))}, { base64: true }); return { doc: await z.file('word/document.xml').async('string'), foot: await z.file('word/footer1.xml').async('string') }; })()`);
    const count = (re) => (doc.match(re) || []).length;
    check('saved: the edit, and the table\'s own rows only (no gap rows or repeated headings)', / edited/.test(doc) && count(/<w:tr[ >]/g) === ROWS && count(/Heading row/g) === 1 && count(/<w:tblHeader\/>/g) === 1, { tr: count(/<w:tr[ >]/g), head: count(/Heading row/g) });
    check('saved: the footer keeps its PAGE field (the number shown on each page isn\'t written into it)', foot.includes('PAGE') && foot.includes('<w:t>9</w:t>'));

    fs.writeFileSync(path.join(outDir, 'word-pages.png'), (await win.webContents.capturePage()).toPNG());
    check('no errors in the console', !errors.filter((e) => !/Autofill|ResizeObserver/.test(e)).length, errors.slice(0, 5));
  } catch (err) {
    check('no exceptions', false, err.message);
  }
  let pass = 0;
  for (const c of checks) { console.log(`${c.ok ? 'PASS' : 'FAIL'} ${c.name}${c.ok ? '' : ` ${JSON.stringify(c.detail === undefined ? '' : c.detail).slice(0, 500)}`}`); if (c.ok) pass++; }
  console.log(`${pass}/${checks.length} passed`);
  app.exit(pass === checks.length ? 0 : 1);
});
