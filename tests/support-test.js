'use strict';
// Support This App: every way in (the Home banner, the About box, Settings, the in-app Help menu and the
// window's own Help menu) opens exactly Griffith Software's support address in the default browser, and nothing
// is opened inside Doc Studio.   DOCSTUDIO_OUT=<dir> electron tests/support-test.js
const { app, BrowserWindow, Menu, shell } = require('electron');
const path = require('path');
const fs = require('fs');
const os = require('os');

const SUPPORT = 'https://griffith.software/support?app=doc-studio';
const outDir = process.env.DOCSTUDIO_OUT || path.join(os.tmpdir(), 'docstudio-support-out');
app.setPath('userData', fs.mkdtempSync(path.join(os.tmpdir(), 'docstudio-support-')));
fs.mkdirSync(outDir, { recursive: true });
// What would go to the default browser is recorded instead of opened.
const opened = [];
shell.openExternal = async (url) => { opened.push(url); };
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
  // Each way in should add exactly the support address, once.
  const opens = async (name, act) => {
    const before = opened.length;
    await act();
    for (let i = 0; i < 30 && opened.length === before; i++) await wait(100);
    const got = opened.slice(before);
    check(name, got.length === 1 && got[0] === SUPPORT, got);
  };
  try {
    const windows = BrowserWindow.getAllWindows().length;
    await wait(800);
    // Home banner.
    const banner = await run(`(() => { const b = document.querySelector('.support-card'); return b && { text: [...b.querySelectorAll('.support-label, .support-title, .support-text, .support-cta')].map((x) => x.textContent).join(' | '), img: b.querySelector('img').getAttribute('src') }; })()`);
    check('Home shows the support banner', banner && banner.text === 'Support | Support Doc Studio | Pay what you want, one time or monthly. | Support the App →' && banner.img === 'assets/megaphone.png', banner);
    check('the banner sits between the welcome and Start Something New', await run(`(() => { const b = document.querySelector('.support-card'); return b.previousElementSibling.classList.contains('home-hero') && b.nextElementSibling.textContent === 'Start something new'; })()`));
    check('the megaphone picture loads', await run(`new Promise((r) => { const i = document.querySelector('.support-card img'); if (i.complete) r(i.naturalWidth > 0); else { i.onload = () => r(true); i.onerror = () => r(false); } })`));
    fs.writeFileSync(path.join(outDir, 'support-home.png'), (await win.webContents.capturePage()).toPNG());
    await opens('the Home banner opens the support address', () => run(`(document.querySelector('.support-card').click(), true)`));
    // About box: Support This App is the default (red) button.
    await run(`(showAbout(), true)`);
    await wait(500);
    const about = await run(`(() => { const b = document.querySelector('.msgbox'); return b && [...b.querySelectorAll('button')].map((x) => x.textContent + (x.classList.contains('msgbox-default') ? '*' : '')); })()`);
    check('About has Support This App (default) and Close', JSON.stringify(about) === JSON.stringify(['Close', 'Support This App*']), about);
    await opens('About > Support This App opens the support address', () => run(`([...document.querySelectorAll('.msgbox button')].find((x) => x.textContent === 'Support This App').click(), true)`));
    check('the About box closes', !(await run(`!!document.querySelector('.msgbox')`)));
    // Settings.
    await run(`(document.querySelector('#btn-settings').click(), true)`);
    await wait(700);
    const row = await run(`(() => { const r = document.querySelector('.settings-support'); return r && r.innerText.replace(/\\s+/g, ' ').trim(); })()`);
    check('Settings has a Support Doc Studio row', row === 'Support Doc Studio Pay what you want, one time or monthly. Support This App', row);
    await opens('Settings > Support This App opens the support address', () => run(`(document.querySelector('.settings-support button').click(), true)`));
    await run(`(document.querySelectorAll('.backdrop').forEach((b) => b.remove()), true)`);
    // The in-app Help menu.
    const help = await run(`Menus.allItems().then((all) => all.filter((x) => x.label === 'Support This App').map((x) => x.path.join(' > ')))`);
    check('Help > Support This App is in the menus', help.includes('Help > Support This App'), help);
    await opens('Help > Support This App opens the support address', () => run(`Menus.allItems().then((all) => (all.find((x) => x.label === 'Support This App').run(), true))`));
    // The window's own (hidden) Help menu.
    const native = Menu.getApplicationMenu().items.find((m) => m.label === '&Help').submenu.items.find((x) => x.label === 'Support This App');
    check('the window Help menu has Support This App', !!native);
    await opens('the window Help menu opens the support address', async () => native.click());
    // Nothing opened inside Doc Studio, and only the support address went to the browser.
    check('no window was opened inside Doc Studio', BrowserWindow.getAllWindows().length === windows);
    check('only the support address was sent to the browser', opened.length === 5 && opened.every((u) => u === SUPPORT), opened);
    check('no errors in the console', !errors.filter((e) => !/Autofill|ResizeObserver/.test(e)).length, errors.slice(0, 5));
  } catch (err) {
    check('no exceptions', false, err.message);
  }
  for (const c of checks) console.log(`${c.ok ? 'PASS' : 'FAIL'} ${c.name}${c.ok || c.detail === undefined ? '' : ` -- ${JSON.stringify(c.detail).slice(0, 600)}`}`);
  console.log(`${checks.filter((c) => c.ok).length}/${checks.length} passed`);
  app.exit(checks.every((c) => c.ok) ? 0 : 1);
});
