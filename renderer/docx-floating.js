'use strict';
// Floating pictures, shapes and text boxes in Word documents, in View and Edit.
//
// docx-preview draws a floating ("anchored") picture where its paragraph is, not where Word puts it on the page,
// and draws no DrawingML shapes or text boxes (only the older VML copy some files carry). This module reads every
// drawing in the body from the XML (readDrawings), draws the shapes and text boxes itself (drawShapes, before the
// page is laid out) and then places everything that floats where Word puts it: relative to the page, the margins
// or its paragraph, in front of or behind the text, or with text wrapping around it (place, after layout).
// Drawings are matched to the page by document order: pictures to the <img> elements of the body, shapes to the
// paragraph they are anchored in.

const DocxFloating = (() => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const EMU = 9525; // EMUs per CSS pixel
  const kids = (n) => (n ? [...n.childNodes].filter((c) => c.nodeType === 1) : []);
  const ch = (n, ns, name) => kids(n).find((c) => c.namespaceURI === ns && c.localName === name) || null;
  const deep = (n, ns, name) => (n ? n.getElementsByTagNameNS(ns, name)[0] || null : null);
  const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  // The Office theme's colours, for files without a theme of their own. A file's own theme (word/theme/theme1.xml)
  // replaces them while its drawings are read (readDrawings).
  const OFFICE = { dk1: '000000', lt1: 'FFFFFF', dk2: '44546A', lt2: 'E7E6E6', accent1: '4472C4', accent2: 'ED7D31', accent3: 'A5A5A5', accent4: 'FFC000', accent5: '5B9BD5', accent6: '70AD47', hlink: '0563C1', folHlink: '954F72' };
  const ALIAS = { tx1: 'dk1', bg1: 'lt1', tx2: 'dk2', bg2: 'lt2' };
  const PRESET = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080', silver: 'C0C0C0' };
  let theme = OFFICE;

  // ---------------------------------------------------------------- reading the XML

  // The colours of a theme part (its text), by name.
  function readTheme(xml) {
    const out = { ...OFFICE };
    if (!xml) return out;
    try {
      const doc = new DOMParser().parseFromString(xml, 'application/xml');
      for (const c of kids(deep(doc, A, 'clrScheme'))) {
        const v = kids(c)[0];
        const hex = !v ? null : v.localName === 'srgbClr' ? v.getAttribute('val') : v.localName === 'sysClr' ? (v.getAttribute('lastClr') || (v.getAttribute('val') === 'window' ? 'FFFFFF' : '000000')) : null;
        if (hex) out[c.localName] = hex;
      }
      // The theme's heading and body fonts (charts use them).
      for (const [key, name] of [['majorFont', 'majorFont'], ['minorFont', 'minorFont']]) {
        const latin = deep(deep(doc, A, name), A, 'latin');
        if (latin && latin.getAttribute('typeface')) out[key] = latin.getAttribute('typeface');
      }
    } catch { /* the Office theme */ }
    return out;
  }
  // Colour changes (shade, tint) are made on light values, as Word does; brightness changes (lumMod, lumOff) in HSL.
  const lin = (c) => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4);
  const gam = (c) => (c <= 0.0031308 ? c * 12.92 : 1.055 * Math.max(0, c) ** (1 / 2.4) - 0.055);
  function toHsl(r, g, b) {
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2;
    if (mx === mn) return [0, 0, l];
    const d = mx - mn, s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    const h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
    return [h / 6, s, l];
  }
  function fromHsl(h, s, l) {
    l = Math.min(1, Math.max(0, l)); s = Math.min(1, Math.max(0, s));
    if (!s) return [l, l, l];
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
    const f = (t) => { t = (t + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
    return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
  }
  // A colour element (a:srgbClr, a:schemeClr, a:sysClr, a:prstClr) with its changes, as a CSS colour.
  const COLOURS = new Set(['srgbClr', 'schemeClr', 'sysClr', 'prstClr']);
  function colourEl(el) {
    if (!el) return null;
    const val = el.getAttribute('val');
    const hex = el.localName === 'srgbClr' ? val
      : el.localName === 'schemeClr' ? theme[ALIAS[val] || val] || null
        : el.localName === 'sysClr' ? el.getAttribute('lastClr') || (val === 'window' ? 'FFFFFF' : '000000')
          : el.localName === 'prstClr' ? PRESET[val] || '000000' : null;
    if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null;
    let rgb = [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16) / 255);
    let alpha = 1;
    for (const m of kids(el)) {
      const v = +m.getAttribute('val') / 100000;
      if (!Number.isFinite(v)) continue;
      if (m.localName === 'alpha') alpha = v;
      else if (m.localName === 'shade') rgb = rgb.map((c) => gam(lin(c) * v));
      else if (m.localName === 'tint') rgb = rgb.map((c) => gam(lin(c) * v + (1 - v)));
      else if (m.localName === 'lumMod' || m.localName === 'lumOff' || m.localName === 'satMod') {
        const [hh, s, l] = toHsl(...rgb);
        rgb = m.localName === 'lumMod' ? fromHsl(hh, s, l * v) : m.localName === 'lumOff' ? fromHsl(hh, s, l + v) : fromHsl(hh, s * v, l);
      }
    }
    const to = (c) => Math.round(Math.min(1, Math.max(0, c)) * 255);
    return alpha < 1 ? `rgba(${rgb.map(to).join(', ')}, ${+alpha.toFixed(3)})` : `#${rgb.map((c) => to(c).toString(16).padStart(2, '0')).join('')}`;
  }
  const colourIn = (n) => colourEl(kids(n).find((c) => c.namespaceURI === A && COLOURS.has(c.localName)));
  // The fill (or line fill) set in an spPr or a:ln: a CSS colour, 'none', { stops, angle } for a gradient,
  // { blip } for a picture, or null when it isn't set there.
  function colourOf(fillParent) {
    if (!fillParent) return null;
    if (ch(fillParent, A, 'noFill')) return 'none';
    const solid = ch(fillParent, A, 'solidFill');
    if (solid) return colourIn(solid);
    const grad = ch(fillParent, A, 'gradFill');
    if (grad) {
      const stops = [...grad.getElementsByTagNameNS(A, 'gs')].map((gs) => ({ pos: +gs.getAttribute('pos') / 1000, colour: colourIn(gs) })).filter((s) => s.colour);
      const lin2 = ch(grad, A, 'lin');
      const path = ch(grad, A, 'path');
      if (stops.length && path) {
        // A gradient out from a point (the middle of its "fill to" rectangle, given as insets from each edge).
        const ftr = ch(path, A, 'fillToRect');
        const inset = (n) => (ftr ? (+ftr.getAttribute(n) || 0) / 100000 : 0.5);
        const cx = ftr ? (inset('l') + 1 - inset('r')) / 2 : 0.5, cy = ftr ? (inset('t') + 1 - inset('b')) / 2 : 0.5;
        return { stops, radial: true, cx, cy, r: Math.hypot(Math.max(cx, 1 - cx), Math.max(cy, 1 - cy)) };
      }
      if (stops.length) return { stops, angle: lin2 ? +lin2.getAttribute('ang') / 60000 : 90 };
    }
    const blipFill = ch(fillParent, A, 'blipFill');
    const blip = blipFill && ch(blipFill, A, 'blip');
    if (blip && blip.getAttributeNS(R, 'embed')) return { blip: blip.getAttributeNS(R, 'embed') };
    return null;
  }
  // A colour from a style reference (fillRef, lnRef): index 0 means none.
  function refColour(style, name) {
    const ref = style && ch(style, A, name);
    if (!ref) return null;
    if (ref.getAttribute('idx') === '0') return 'none';
    return colourIn(ref);
  }
  // A picture's or shape's shadow (a:effectLst/a:outerShdw) as a CSS drop-shadow filter.
  function shadowOf(spPr) {
    const fx = spPr && ch(spPr, A, 'effectLst');
    const sh = fx && ch(fx, A, 'outerShdw');
    if (!sh) return null;
    const dist = (+sh.getAttribute('dist') || 0) / EMU, dir = (+sh.getAttribute('dir') || 0) / 60000 * Math.PI / 180;
    const blur = (+sh.getAttribute('blurRad') || 0) / EMU;
    return `drop-shadow(${(Math.cos(dir) * dist).toFixed(2)}px ${(Math.sin(dir) * dist).toFixed(2)}px ${(blur / 2).toFixed(2)}px ${colourIn(sh) || 'rgba(0, 0, 0, 0.35)'})`;
  }
  // The line (a:ln) of an spPr: colour, width in pixels and dash, with the style's line when the shape has none.
  function lineOf(spPr, style, fallback) {
    const ln = spPr && ch(spPr, A, 'ln');
    let line = ln && colourOf(ln);
    if (line && typeof line === 'object') line = line.stops ? line.stops[0].colour : null;
    if (!line) line = refColour(style, 'lnRef') || fallback;
    const ref = style && ch(style, A, 'lnRef');
    const themeW = { 1: 6350, 2: 12700, 3: 19050 }[ref ? ref.getAttribute('idx') : ''] || 9525;
    const dash = ln && ch(ln, A, 'prstDash');
    return { line, lineW: Math.max(0.5, (ln && ln.getAttribute('w') ? +ln.getAttribute('w') : themeW) / EMU), dash: dash ? dash.getAttribute('val') : null };
  }
  function textOf(txbx) {
    const content = deep(txbx, W, 'txbxContent');
    if (!content) return [];
    return kids(content).filter((p) => p.namespaceURI === W && p.localName === 'p').map((p) => {
      const pPr = ch(p, W, 'pPr');
      const jc = pPr && ch(pPr, W, 'jc');
      const runs = [...p.getElementsByTagNameNS(W, 'r')].map((r) => {
        const rPr = ch(r, W, 'rPr');
        const on = (name) => { const e = rPr && ch(rPr, W, name); return !!e && !/^(0|false|off)$/.test(e.getAttributeNS(W, 'val') || ''); };
        const sz = rPr && ch(rPr, W, 'sz');
        const color = rPr && ch(rPr, W, 'color');
        const font = rPr && ch(rPr, W, 'rFonts');
        const sp = rPr && ch(rPr, W, 'spacing');
        return {
          spacing: sp ? (+sp.getAttributeNS(W, 'val') || 0) / 20 : 0,
          text: [...r.childNodes].filter((c) => c.nodeType === 1).map((c) => (c.localName === 't' ? c.textContent : c.localName === 'tab' ? '\t' : c.localName === 'br' ? '\n' : '')).join(''),
          b: on('b'), i: on('i'), u: !!(rPr && ch(rPr, W, 'u')) && (ch(rPr, W, 'u').getAttributeNS(W, 'val') || 'single') !== 'none',
          size: sz ? +sz.getAttributeNS(W, 'val') / 2 : null, color: color && color.getAttributeNS(W, 'val') !== 'auto' ? `#${color.getAttributeNS(W, 'val')}` : null,
          font: font ? font.getAttributeNS(W, 'ascii') || null : null,
        };
      });
      return { align: jc ? jc.getAttributeNS(W, 'val') : null, runs };
    });
  }
  // A shape (wps:wsp): geometry, fill, line, text. Its size comes from where it is (a drawing or a group).
  function readShape(wsp) {
    const spPr = ch(wsp, WPS, 'spPr');
    const geom = spPr && ch(spPr, A, 'prstGeom');
    const xfrm = spPr && ch(spPr, A, 'xfrm');
    const style = ch(wsp, WPS, 'style');
    const textBox = !!(ch(wsp, WPS, 'cNvSpPr') && ch(wsp, WPS, 'cNvSpPr').getAttribute('txBox') === '1');
    const gd = geom && deep(geom, A, 'gd');
    const cust = !geom && spPr ? ch(spPr, A, 'custGeom') : null;
    const s = {
      kind: 'shape',
      geom: geom ? geom.getAttribute('prst') : cust ? 'custom' : 'rect',
      cust,
      adj: gd && /^val -?\d+$/.test(gd.getAttribute('fmla') || '') ? +gd.getAttribute('fmla').slice(4) : null,
      flipH: !!(xfrm && xfrm.getAttribute('flipH') === '1'),
      flipV: !!(xfrm && xfrm.getAttribute('flipV') === '1'),
      rot: xfrm && xfrm.getAttribute('rot') ? +xfrm.getAttribute('rot') / 60000 : 0,
    };
    let fill = colourOf(spPr) || (!textBox && refColour(style, 'fillRef')) || (textBox ? '#FFFFFF' : `#${theme.accent1}`);
    if (fill && fill.blip) { s.blip = fill.blip; fill = 'none'; }
    s.fill = fill;
    Object.assign(s, lineOf(spPr, style, textBox ? '#000000' : '#2F528F'));
    s.shadow = shadowOf(spPr);
    const body = ch(wsp, WPS, 'bodyPr');
    const ins = (n, def) => (body && body.getAttribute(n) ? +body.getAttribute(n) / EMU : def);
    s.insets = [ins('tIns', 4.8), ins('rIns', 9.6), ins('bIns', 4.8), ins('lIns', 9.6)];
    s.vAnchor = body ? body.getAttribute('anchor') || 't' : 't';
    s.text = textOf(ch(wsp, WPS, 'txbx'));
    return s;
  }
  // A picture (pic:pic) inside a group: its picture, shape, frame and shadow.
  function readPicture(pic) {
    const spPr = ch(pic, PIC, 'spPr');
    const geom = spPr && ch(spPr, A, 'prstGeom');
    const blip = deep(ch(pic, PIC, 'blipFill'), A, 'blip');
    const xfrm = spPr && ch(spPr, A, 'xfrm');
    const ln = spPr && ch(spPr, A, 'ln');
    return {
      kind: 'pic', geom: geom ? geom.getAttribute('prst') : 'rect', fill: 'none', blip: blip ? blip.getAttributeNS(R, 'embed') : null,
      rot: xfrm && xfrm.getAttribute('rot') ? +xfrm.getAttribute('rot') / 60000 : 0, flipH: false, flipV: false,
      ...(ln ? lineOf(spPr, null, 'none') : { line: 'none', lineW: 0, dash: null }), shadow: shadowOf(spPr), text: [],
    };
  }
  // An a:xfrm (or a group's, with its child extents).
  function readXfrm(xfrm) {
    const n = (name, a) => { const e = xfrm && ch(xfrm, A, name); return e ? +e.getAttribute(a) || 0 : null; };
    const x = n('off', 'x') || 0, y = n('off', 'y') || 0, cx = n('ext', 'cx') || 0, cy = n('ext', 'cy') || 0;
    return { x, y, cx, cy, chx: n('chOff', 'x') ?? x, chy: n('chOff', 'y') ?? y, chcx: n('chExt', 'cx') || cx, chcy: n('chExt', 'cy') || cy };
  }
  // The shapes and pictures of a group (wpg:wgp or a group inside it), in pixels inside the drawing's box.
  // `map` turns the group's child units into pixels: { x(u), y(u), sx, sy }.
  function readGroup(grp, map, out) {
    for (const c of kids(grp)) {
      if (c.localName !== 'wsp' && c.localName !== 'pic' && c.localName !== 'grpSp') continue;
      const spPr = ch(c, c.localName === 'pic' ? PIC : c.localName === 'wsp' ? WPS : WPG, c.localName === 'grpSp' ? 'grpSpPr' : 'spPr');
      const xf = readXfrm(spPr && ch(spPr, A, 'xfrm'));
      if (c.localName === 'grpSp') {
        const sx = map.sx * (xf.chcx ? xf.cx / xf.chcx : 1), sy = map.sy * (xf.chcy ? xf.cy / xf.chcy : 1);
        const ox = map.x(xf.x), oy = map.y(xf.y);
        readGroup(c, { sx, sy, x: (u) => ox + (u - xf.chx) * sx, y: (u) => oy + (u - xf.chy) * sy }, out);
        continue;
      }
      const part = c.localName === 'pic' ? readPicture(c) : readShape(c);
      out.push(Object.assign(part, { x: map.x(xf.x), y: map.y(xf.y), w: xf.cx * map.sx, h: xf.cy * map.sy }));
    }
    return out;
  }
  // A drawing (wp:inline or wp:anchor) and what it holds.
  function readHolder(holder) {
    const anchor = holder.localName === 'anchor';
    const ext = ch(holder, WP, 'extent');
    const d = { anchor, w: ext ? +ext.getAttribute('cx') / EMU : 0, h: ext ? +ext.getAttribute('cy') / EMU : 0 };
    const docPr = ch(holder, WP, 'docPr');
    d.id = docPr ? docPr.getAttribute('id') : null;
    if (anchor) {
      d.behind = /^(1|true)$/.test(holder.getAttribute('behindDoc') || '');
      d.wrap = ['wrapNone', 'wrapSquare', 'wrapTight', 'wrapThrough', 'wrapTopAndBottom'].map((n) => ch(holder, WP, n) && n).find(Boolean) || 'wrapNone';
      for (const [key, name] of [['ph', 'positionH'], ['pv', 'positionV']]) {
        const pos = ch(holder, WP, name);
        const align = pos && ch(pos, WP, 'align');
        const off = pos && ch(pos, WP, 'posOffset');
        d[key] = { rel: pos ? pos.getAttribute('relativeFrom') : (key === 'ph' ? 'column' : 'paragraph'), align: align ? align.textContent.trim() : null, off: off ? +off.textContent / EMU : 0 };
      }
    }
    const group = deep(holder, WPG, 'wgp');
    const wsp = !group && deep(holder, WPS, 'wsp');
    const pic = !group && !wsp && deep(holder, PIC, 'pic');
    const chartRef = !group && !wsp && !pic && deep(holder, CH, 'chart');
    if (group) {
      // A group: each shape and picture in it, drawn in one box the size of the drawing.
      const gp = ch(group, WPG, 'grpSpPr');
      const xf = readXfrm(gp && ch(gp, A, 'xfrm'));
      const sx = xf.chcx ? d.w / xf.chcx : 1 / EMU, sy = xf.chcy ? d.h / xf.chcy : 1 / EMU;
      Object.assign(d, { kind: 'shape', geom: 'group', fill: 'none', line: 'none', lineW: 0, text: [], rot: 0 });
      d.parts = readGroup(group, { sx, sy, x: (u) => (u - xf.chx) * sx, y: (u) => (u - xf.chy) * sy }, []);
    } else if (wsp) Object.assign(d, readShape(wsp));
    else if (pic) {
      d.kind = 'pic';
      // A picture's frame and shadow (docx-preview draws the picture without them).
      const spPr = ch(pic, PIC, 'spPr');
      const ln = spPr && ch(spPr, A, 'ln');
      if (ln && !ch(ln, A, 'noFill')) Object.assign(d, lineOf(spPr, null, 'none'));
      d.shadow = shadowOf(spPr);
    } else if (chartRef) Object.assign(d, { kind: 'chart', chartRel: chartRef.getAttributeNS(R, 'id') });
    else d.kind = 'other';
    return d;
  }
  // Pictures used by drawn shapes and groups (blip ids of the part at `partPath`), loaded as data URLs into `img`.
  async function loadPictures(drawings, zip, partPath) {
    await loadCharts(drawings, zip, partPath);
    const all = [];
    for (const d of drawings || []) { all.push(d); if (d.parts) all.push(...d.parts); }
    const want = new Set(all.map((x) => x.blip).filter(Boolean));
    if (!want.size) return;
    const rf = zip.file(partPath.replace(/([^/]+)$/, '_rels/$1.rels'));
    if (!rf) return;
    const rels = new DOMParser().parseFromString(await rf.async('string'), 'application/xml');
    const urls = new Map();
    const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp' };
    for (const r of rels.getElementsByTagName('Relationship')) {
      const id = r.getAttribute('Id');
      if (!want.has(id) || r.getAttribute('TargetMode') === 'External') continue;
      const target = r.getAttribute('Target') || '';
      const parts = target.startsWith('/') ? [] : partPath.split('/').slice(0, -1);
      for (const seg of target.replace(/^\//, '').split('/')) { if (seg === '..') parts.pop(); else if (seg && seg !== '.') parts.push(seg); }
      const path = parts.join('/');
      const mime = MIME[(path.split('.').pop() || '').toLowerCase()];
      const f = mime && zip.file(path);
      if (f) urls.set(id, `data:${mime};base64,${await f.async('base64')}`);
    }
    for (const x of all) if (x.blip) x.img = urls.get(x.blip) || null;
  }
  // Every drawing in the body paragraphs `paras` (in document order), with the index of its paragraph. Copies Word
  // keeps for older programs (mc:Fallback) are left out.
  function readDrawings(paras, themeXml) {
    theme = readTheme(themeXml);
    const out = [];
    paras.forEach((p, pi) => {
      for (const dr of p.getElementsByTagNameNS(W, 'drawing')) {
        let skip = false;
        for (let a = dr.parentNode; a && a !== p; a = a.parentNode) if (a.localName === 'txbxContent' || (a.namespaceURI === MC && a.localName === 'Fallback')) skip = true;
        if (skip) continue;
        const holder = ch(dr, WP, 'anchor') || ch(dr, WP, 'inline');
        if (!holder) continue;
        const d = readHolder(holder);
        d.pi = pi;
        // docx-preview skips a shape's modern form; its picture comes from the older copy (dropped, see dropShapeFallbacks).
        if (d.kind === 'pic' && dr.parentNode && dr.parentNode.namespaceURI === MC) d.kind = 'other';
        out.push(d);
      }
    });
    return out;
  }
  // Shapes and text boxes come with an older VML copy that docx-preview would draw instead; it is dropped from the
  // copy that is rendered, so each shape is drawn once (by drawShapes). Returns true when anything was dropped.
  function dropShapeFallbacks(doc) {
    let dropped = false;
    for (const ac of [...doc.getElementsByTagNameNS(MC, 'AlternateContent')]) {
      const choice = ch(ac, MC, 'Choice');
      if (!choice || !(deep(choice, WPS, 'wsp') || deep(choice, WPG, 'wgp'))) continue;
      const fb = ch(ac, MC, 'Fallback');
      if (fb) { ac.removeChild(fb); dropped = true; }
    }
    return dropped;
  }
  // The copy of a part that is rendered, made ready for docx-preview (the file itself is never changed):
  // - content controls (w:sdt) in tables are unwrapped: docx-preview reads them only outside tables, so the text in
  //   them (most of a template's text, often) would not show;
  // - paragraphs without a style name the default paragraph style, so their text gets its size and font;
  // - character spacing set on a run (w:rPr/w:spacing, which docx-preview leaves out) is given to the run as a
  //   character style named for it (DDsp<value>), added to `styles`, so the page can space its letters (spacingCss).
  // Paragraphs and runs stay in the same order, so Edit's marks still match the file. Returns true when it changed.
  function prepareCopy(doc, styles) {
    let changed = false;
    for (let again = true; again;) {
      again = false;
      for (const sdt of [...doc.getElementsByTagNameNS(W, 'sdt')]) {
        const parent = sdt.parentNode;
        if (!parent || parent.namespaceURI !== W || !['tc', 'tr', 'tbl'].includes(parent.localName)) continue;
        const content = ch(sdt, W, 'sdtContent');
        if (content) for (const c of [...content.childNodes]) parent.insertBefore(c, sdt);
        parent.removeChild(sdt);
        changed = again = true;
      }
    }
    // A table's indent (w:tblInd w:w, often negative so the table reaches into the margin): docx-preview reads only
    // w:left, so it is given that too.
    for (const ind of [...doc.getElementsByTagNameNS(W, 'tblInd')]) {
      const w = ind.getAttributeNS(W, 'w');
      if (w && !ind.hasAttributeNS(W, 'left') && (ind.getAttributeNS(W, 'type') || 'dxa') === 'dxa') { ind.setAttributeNS(W, 'w:left', w); changed = true; }
    }
    const root = styles && ch(styles, W, 'styles');
    // A paragraph without a style has the default paragraph style (Normal), but docx-preview styles its text only
    // through the style's class, so it would get the document's default size instead: name the style.
    const normal = root && [...root.getElementsByTagNameNS(W, 'style')].find((s) => s.getAttributeNS(W, 'type') === 'paragraph' && /^(1|true|on)$/.test(s.getAttributeNS(W, 'default') || ''));
    const normalId = normal && normal.getAttributeNS(W, 'styleId');
    if (normalId) {
      for (const p of [...doc.getElementsByTagNameNS(W, 'p')]) {
        let pPr = ch(p, W, 'pPr');
        if (pPr && ch(pPr, W, 'pStyle')) continue;
        if (!pPr) { pPr = doc.createElementNS(W, 'w:pPr'); p.insertBefore(pPr, p.firstChild); }
        const ps = doc.createElementNS(W, 'w:pStyle');
        ps.setAttributeNS(W, 'w:val', normalId);
        pPr.insertBefore(ps, pPr.firstChild);
        changed = true;
      }
    }
    if (root) {
      const have = new Set([...root.getElementsByTagNameNS(W, 'style')].map((s) => s.getAttributeNS(W, 'styleId')));
      for (const sp of [...doc.getElementsByTagNameNS(W, 'spacing')]) {
        const rPr = sp.parentNode;
        if (!rPr || rPr.localName !== 'rPr' || !rPr.parentNode || rPr.parentNode.localName !== 'r') continue;
        const val = Math.round(+sp.getAttributeNS(W, 'val'));
        if (!val) continue;
        const rs = ch(rPr, W, 'rStyle');
        const base = rs ? rs.getAttributeNS(W, 'val') : '';
        const id = `DDsp${val < 0 ? 'm' : ''}${Math.abs(val)}${base ? `-${base}` : ''}`;
        if (!have.has(id)) {
          have.add(id);
          const st = styles.createElementNS(W, 'w:style');
          st.setAttributeNS(W, 'w:type', 'character');
          st.setAttributeNS(W, 'w:customStyle', '1');
          st.setAttributeNS(W, 'w:styleId', id);
          const name = styles.createElementNS(W, 'w:name'); name.setAttributeNS(W, 'w:val', id); st.append(name);
          if (base) { const b = styles.createElementNS(W, 'w:basedOn'); b.setAttributeNS(W, 'w:val', base); st.append(b); }
          root.append(st);
        }
        if (rs) rs.setAttributeNS(W, 'w:val', id);
        else { const n = doc.createElementNS(W, 'w:rStyle'); n.setAttributeNS(W, 'w:val', id); rPr.insertBefore(n, rPr.firstChild); }
        changed = true;
      }
    }
    return changed;
  }
  // CSS for character spacing, which docx-preview leaves out: from the styles that set it (styles.xml text, following
  // basedOn) and the DDsp styles prepareCopy gives runs that set it themselves.
  function spacingCss(stylesXml) {
    const rules = [];
    const cls = (id) => `docx_${id.replace(/[ .]+/g, '-').replace(/[&]+/g, 'and').toLowerCase()}`;
    try {
      const doc = new DOMParser().parseFromString(stylesXml || '<x/>', 'application/xml');
      const byId = new Map([...doc.getElementsByTagNameNS(W, 'style')].map((s) => [s.getAttributeNS(W, 'styleId'), s]));
      const own = (s) => { const rPr = ch(s, W, 'rPr'); const sp = rPr && ch(rPr, W, 'spacing'); return sp ? +sp.getAttributeNS(W, 'val') || 0 : null; };
      const spacing = (s, seen = new Set()) => {
        if (!s || seen.has(s)) return null;
        seen.add(s);
        const v = own(s);
        if (v !== null) return v;
        const b = ch(s, W, 'basedOn');
        return b ? spacing(byId.get(b.getAttributeNS(W, 'val')), seen) : null;
      };
      for (const [id, s] of byId) {
        const v = spacing(s);
        if (v) rules.push(`:where(.docx) .${CSS.escape(cls(id))} { letter-spacing: ${v / 20}pt; }`);
      }
    } catch { /* no style spacing */ }
    return rules.join('\n');
  }
  // CSS for the DDsp styles found on the rendered page (prepareCopy).
  function runSpacingCss(root) {
    const found = new Set();
    root.querySelectorAll('[class*="docx_ddsp"]').forEach((el) => el.classList.forEach((c) => { if (/^docx_ddsp/.test(c)) found.add(c); }));
    return [...found].map((c) => {
      const m = /^docx_ddsp(m?)(\d+)/.exec(c);
      return m ? `:where(.docx) .${CSS.escape(c)} { letter-spacing: ${(m[1] ? -1 : 1) * +m[2] / 20}pt; }` : '';
    }).join('\n');
  }
  // View renders a prepared copy of the file (see dropShapeFallbacks and prepareCopy).
  async function viewBytes(data) { return (await viewCopy(data)).bytes; }

  // Fonts the document asks for that aren't on this PC (such as Microsoft's download-on-demand "cloud" fonts, like
  // Aptos or Avenir Next LT Pro, which Word fetches for itself) are shown in the closest installed font instead of
  // the page's default serif font: a sans-serif, serif or fixed-width one by the font's kind (from the file's font
  // list), and a light or semibold weight when the font's name says so. Installed fonts are left alone.
  async function fontFallbackCss(fontTableXml, themeXml) {
    let installed = null;
    try { installed = typeof desk !== 'undefined' && desk.fonts ? await desk.fonts() : null; } catch { installed = null; }
    if (!installed || !installed.length) return '';
    const have = new Set(installed.map((n) => n.toLowerCase()));
    const fonts = new Map();
    if (fontTableXml) {
      for (const f of new DOMParser().parseFromString(fontTableXml, 'application/xml').getElementsByTagNameNS(W, 'font')) {
        const name = f.getAttributeNS(W, 'name');
        const fam = (wc(f, 'family') || f).getAttributeNS(W, 'val');
        const pitch = (wc(f, 'pitch') || f).getAttributeNS(W, 'val');
        if (name) fonts.set(name, fam === 'roman' ? 'serif' : fam === 'modern' || pitch === 'fixed' ? 'mono' : fam === 'script' ? 'script' : 'sans');
      }
    }
    if (themeXml) for (const m of themeXml.matchAll(/<a:latin typeface="([^"]+)"/g)) if (!fonts.has(m[1])) fonts.set(m[1], 'sans');
    // Line height comes from the missing font's own metrics (Word's single line is its ascent plus descent), so lines
    // and pages break where Word's do: from Office's font cache when it is here, else the common ones below.
    let metrics = {};
    try { metrics = (typeof desk !== 'undefined' && desk.fontMetrics ? await desk.fontMetrics() : null) || {}; } catch { metrics = {}; }
    const known = (name) => metrics[name] || CLOUD_METRICS[(Object.keys(CLOUD_METRICS).find((k) => name.toLowerCase().startsWith(k.toLowerCase())) || '')];
    const q = (s) => `"${s.replace(/["\\]/g, '')}"`;
    const pct = (x) => `${Math.round(x * 10000) / 100}%`;
    let css = '';
    for (const [name, kind] of fonts) {
      if (have.has(name.toLowerCase()) || /^\+|\(|^Symbol$|^Wingdings/i.test(name)) continue;
      const light = /\b(thin|extralight|ultralight|light)\b/i.test(name), semi = /\b(demi|demibold|semibold|medium)\b/i.test(name);
      const base = { serif: ['Times New Roman', 'Times New Roman Bold'], mono: ['Consolas', 'Consolas Bold'], script: ['Segoe Script', 'Segoe Script Bold'] }[kind]
        || [light ? 'Segoe UI Light' : semi ? 'Segoe UI Semibold' : 'Segoe UI', light ? 'Segoe UI Semibold' : 'Segoe UI Bold'];
      // (Word draws a Light font's bold by thickening the light letters, which comes out near a semibold.)
      const m = known(name);
      base.forEach((stand, i) => {
        let extra = '';
        if (m) {
          // The same average letter width as the real font (size-adjust), and its line height (the overrides are
          // scaled by size-adjust, so they are divided by it).
          const own = sampleWidth(stand);
          const adjust = m.width && own ? Math.min(1.4, Math.max(0.7, m.width / own)) : 1;
          extra = `;size-adjust:${pct(adjust)};ascent-override:${pct(m.ascent / adjust)};descent-override:${pct(m.descent / adjust)};line-gap-override:0%`;
        }
        css += `@font-face{font-family:${q(name)};src:local(${q(stand)});font-weight:${i ? '550 1000' : '1 549'}${extra}}`;
      });
    }
    return css;
  }
  // WIDTH_SAMPLE's width in an installed font, in ems (main.js measures the missing fonts on the same text).
  const WIDTH_SAMPLE = 'The quick brown fox jumps over the lazy dog. PACK MY BOX WITH FIVE DOZEN LIQUOR JUGS 0123456789';
  function sampleWidth(family) {
    const c = document.createElement('canvas').getContext('2d');
    const bold = / Bold$/.test(family);
    c.font = `${bold ? 'bold ' : ''}100px "${family.replace(/ Bold$/, '')}"`;
    return c.measureText(WIDTH_SAMPLE).width / 100;
  }
  // Ascent and descent (parts of the em, from the fonts' OS/2 tables) of the Office cloud fonts documents use most.
  const CLOUD_METRICS = {
    Aptos: { ascent: 2068 / 2048, descent: 563 / 2048, width: 45.17 },
    'Avenir Next LT Pro': { ascent: 1972 / 2048, descent: 512 / 2048, width: 49.06 },
  };

  // ---------------------------------------------------------------- tab stops (View)
  //
  // docx-preview uses only the tab stops set on the paragraph itself (not its style's), and measures them half a
  // second after drawing, which misses pages split later and header copies. In the View copy each tab becomes a
  // marker naming its paragraph's full list of stops (style chain, then the paragraph's own, with "clear" taken
  // out); layoutTabs sizes them once the pages are final.
  const TAB_OPEN = '', TAB_CLOSE = '';
  function styleTabs(styles) {
    const own = new Map(), based = new Map();
    let def = null;
    for (const st of styles ? styles.getElementsByTagNameNS(W, 'style') : []) {
      if (st.getAttributeNS(W, 'type') !== 'paragraph') continue;
      const id = st.getAttributeNS(W, 'styleId');
      if (st.getAttributeNS(W, 'default') === '1' || st.getAttributeNS(W, 'default') === 'true') def = id;
      const b = wc(st, 'basedOn');
      if (b) based.set(id, b.getAttributeNS(W, 'val'));
      own.set(id, wc(wc(st, 'pPr'), 'tabs'));
    }
    const memo = new Map();
    const resolve = (id, depth = 0) => {
      if (!id || depth > 20) return new Map();
      if (memo.has(id)) return memo.get(id);
      const m = new Map(resolve(based.get(id), depth + 1));
      applyTabs(m, own.get(id));
      memo.set(id, m);
      return m;
    };
    return { resolve, def };
  }
  function applyTabs(m, tabs) {
    for (const t of wkids(tabs).filter((x) => x.localName === 'tab')) {
      const pos = +t.getAttributeNS(W, 'pos') || 0, val = t.getAttributeNS(W, 'val');
      if (val === 'clear') m.delete(pos);
      else m.set(pos, { pos: pos / 15, type: val === 'end' ? 'right' : val === 'start' ? 'left' : val || 'left', leader: t.getAttributeNS(W, 'leader') || 'none' });
    }
  }
  // The number of a paragraph's list of stops in `lists` (added when new).
  function tabKey(p, st, lists) {
    const ppr = wc(p, 'pPr');
    const ps = wc(ppr, 'pStyle');
    const m = new Map(st.resolve(ps ? ps.getAttributeNS(W, 'val') : st.def));
    applyTabs(m, wc(ppr, 'tabs'));
    const key = JSON.stringify([...m.values()].filter((t) => t.type !== 'bar').sort((a, b) => a.pos - b.pos));
    let k = lists.indexOf(key);
    if (k < 0) { k = lists.length; lists.push(key); }
    return k;
  }
  // Edit keeps docx-preview's own tab spans (they are how a tab is saved); this gives each one its list of stops.
  function tabKeyer(styles, lists) {
    const st = styleTabs(styles);
    return (p) => tabKey(p, st, lists);
  }
  function markTabs(doc, st, lists) {
    for (const p of [...doc.getElementsByTagNameNS(W, 'p')]) {
      const tabs = [...p.getElementsByTagNameNS(W, 'tab')].filter((t) => t.parentNode.localName === 'r' && t.closest('p') === p);
      if (!tabs.length) continue;
      const k = tabKey(p, st, lists);
      for (const t of tabs) {
        const tt = doc.createElementNS(W, 'w:t');
        tt.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
        tt.textContent = `${TAB_OPEN}${k}${TAB_CLOSE}`;
        t.replaceWith(tt);
      }
    }
  }
  // In Word a paragraph's own style outranks its table's style (table style, then paragraph style, then the
  // paragraph's and run's own formatting); docx-preview's CSS lets the table style win. In a table cell, each
  // paragraph and run property both styles set is written onto the paragraph or run (unless it has its own), from
  // the paragraph style. The document's default paragraph style (Normal) still gives way to the table style, as in
  // Word.
  function tableStyleOrder(doc, styles) {
    if (!styles) return;
    const byId = new Map();
    let def = null;
    for (const st of styles.getElementsByTagNameNS(W, 'style')) {
      byId.set(st.getAttributeNS(W, 'styleId'), st);
      if (st.getAttributeNS(W, 'type') === 'paragraph' && /^(1|true)$/.test(st.getAttributeNS(W, 'default') || '')) def = st.getAttributeNS(W, 'styleId');
    }
    const chain = (id, stop) => { const out = []; for (let k = 0; id && id !== stop && k < 20; k++) { const st = byId.get(id); if (!st) break; out.unshift(st); const b = wc(st, 'basedOn'); id = b && b.getAttributeNS(W, 'val'); } return out; };
    // Property names a table style (its chain, with its conditional parts) sets, for runs and for paragraphs.
    const tableSets = new Map();
    const setsOf = (id) => {
      if (!tableSets.has(id)) {
        const r = new Set(), p = new Set();
        for (const st of chain(id)) for (const el of st.getElementsByTagNameNS(W, '*')) {
          if (el.localName === 'rPr' && el.parentNode.localName !== 'pPr') for (const x of wkids(el)) r.add(x.localName);
          if (el.localName === 'pPr') for (const x of wkids(el)) if (x.localName !== 'rPr') p.add(x.localName);
        }
        tableSets.set(id, { r, p });
      }
      return tableSets.get(id);
    };
    // A paragraph style's own properties (its chain without the default style), last one set wins.
    const paraProps = new Map();
    const propsOf = (id) => {
      if (!paraProps.has(id)) {
        const r = new Map(), p = new Map();
        for (const st of chain(id, def)) {
          const ppr = wc(st, 'pPr'), rpr = wc(st, 'rPr');
          for (const x of wkids(ppr)) if (x.localName !== 'rPr') p.set(x.localName, x);
          for (const x of wkids(rpr)) r.set(x.localName, x);
        }
        paraProps.set(id, { r, p });
      }
      return paraProps.get(id);
    };
    const ensure = (parent, name, before) => { let el = wc(parent, name); if (!el) { el = doc.createElementNS(W, `w:${name}`); if (before) parent.prepend(el); else parent.append(el); } return el; };
    for (const tbl of doc.getElementsByTagNameNS(W, 'tbl')) {
      const ts = wc(wc(tbl, 'tblPr'), 'tblStyle');
      if (!ts) continue;
      const sets = setsOf(ts.getAttributeNS(W, 'val'));
      if (!sets.r.size && !sets.p.size) continue;
      for (const p of tbl.getElementsByTagNameNS(W, 'p')) {
        if (p.closest('tbl') !== tbl) continue;
        const ps = wc(wc(p, 'pPr'), 'pStyle');
        const id = ps && ps.getAttributeNS(W, 'val');
        if (!id || id === def) continue;
        const own = propsOf(id);
        const pr = [...own.p].filter(([k]) => sets.p.has(k)), rr = [...own.r].filter(([k]) => sets.r.has(k));
        if (!pr.length && !rr.length) continue;
        const ppr = ensure(p, 'pPr', true);
        for (const [k, el] of pr) if (!wc(ppr, k)) ppr.append(el.cloneNode(true));
        for (const r of wkids(p).flatMap((x) => (x.localName === 'r' ? [x] : [...x.getElementsByTagNameNS(W, 'r')]))) {
          if (!rr.length) break;
          const rpr = ensure(r, 'rPr', true);
          // A character style on the run outranks the paragraph style too.
          const rs = wc(rpr, 'rStyle');
          const charSets = new Set(rs ? chain(rs.getAttributeNS(W, 'val')).flatMap((st) => wkids(wc(st, 'rPr')).map((x) => x.localName)) : []);
          for (const [k, el] of rr) if (!wc(rpr, k) && !charSets.has(k)) rpr.append(el.cloneNode(true));
        }
      }
    }
  }

  // Word shows a table of contents' entries in the TOC style, not the Hyperlink style its links carry.
  function plainTocLinks(doc) {
    for (const p of doc.getElementsByTagNameNS(W, 'p')) {
      const ps = wc(wc(p, 'pPr'), 'pStyle');
      if (!ps || !/^TOC\d$/i.test(ps.getAttributeNS(W, 'val'))) continue;
      for (const rs of [...p.getElementsByTagNameNS(W, 'rStyle')]) if (/^Hyperlink$/i.test(rs.getAttributeNS(W, 'val')) && rs.closest('hyperlink')) rs.remove();
    }
  }
  // The tab markers become spans that layoutTabs sizes.
  function tabSpans(el) {
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const nodes = [];
    for (let n = walk.nextNode(); n; n = walk.nextNode()) if (n.data.includes(TAB_OPEN)) nodes.push(n);
    const re = new RegExp(`(${TAB_OPEN}\\d+${TAB_CLOSE})`);
    for (const n of nodes) {
      const frag = document.createDocumentFragment();
      for (const part of n.data.split(re)) {
        if (part.startsWith(TAB_OPEN)) { const s = document.createElement('span'); s.className = 'dd-tab'; s.dataset.t = part.slice(1, -1); frag.append(s); }
        else if (part) frag.append(document.createTextNode(part));
      }
      n.replaceWith(frag);
    }
  }
  const LEADER = { dot: '.', middleDot: '·', hyphen: '-', underscore: '_', heavy: '_' };
  // Sizes every tab on the pages as Word does: to the next stop past it (or the next default stop), with right and
  // centre stops lining up the text after them, and a hanging indent counting as a stop. A stop past the column's
  // right edge lines up at that edge.
  function layoutTabs(root) {
    const info = root._ddTabs;
    if (!info) return;
    const lists = info.lists.map((x) => JSON.parse(x));
    const paras = new Set([...root.querySelectorAll('span.dd-tab')].map((s) => s.closest('p')).filter(Boolean));
    for (const p of paras) {
      const spans = [...p.querySelectorAll('span.dd-tab')];
      // (docx-preview sizes its own tab spans with word spacing and an underline; Edit keeps those spans.)
      for (const s of spans) { s.style.width = '0px'; s.style.wordSpacing = ''; s.style.textDecoration = ''; s.textContent = ''; }
      const sec = p.closest('section.docx');
      const scale = sec ? sec.getBoundingClientRect().width / (sec.offsetWidth || 1) || 1 : 1;
      const cs = getComputedStyle(p);
      const pr = p.getBoundingClientRect();
      const ml = parseFloat(cs.marginLeft) || 0;
      const origin = pr.left / scale - ml;
      const right = pr.right / scale - (parseFloat(cs.paddingRight) || 0) - origin - 0.5;
      const indent = ml + (parseFloat(cs.paddingLeft) || 0);
      const hanging = parseFloat(cs.textIndent) < 0;
      spans.forEach((s, i) => {
        const x = s.getBoundingClientRect().left / scale - origin;
        const stops = lists[+s.dataset.t] || [];
        let stop = stops.find((t) => t.pos > x + 0.5);
        if (hanging && indent > x + 0.5 && (!stop || indent < stop.pos)) stop = { pos: indent, type: 'left', leader: 'none' };
        if (!stop) stop = { pos: (Math.floor(x / info.step) + 1) * info.step, type: 'left', leader: 'none' };
        const pos = Math.min(stop.pos, right);
        let w = pos - x;
        if (stop.type === 'right' || stop.type === 'center' || stop.type === 'decimal') {
          const range = document.createRange();
          range.setStartAfter(s);
          if (spans[i + 1]) range.setEndBefore(spans[i + 1]); else range.setEndAfter(p.lastChild || p);
          const tw = range.getBoundingClientRect().width / scale;
          w -= stop.type === 'center' ? tw / 2 : tw;
        }
        w = Math.max(w, 1);
        s.style.width = `${w}px`;
        // A leader fills the gap with as many of its character as fit.
        const lead = LEADER[stop.leader];
        if (lead) {
          const probe = document.createElement('span');
          probe.textContent = lead.repeat(10);
          probe.style.cssText = 'position:absolute;visibility:hidden;white-space:pre';
          s.append(probe);
          const per = probe.getBoundingClientRect().width / scale / 10;
          probe.remove();
          if (per > 0) s.textContent = lead.repeat(Math.max(0, Math.floor(w / per) - 1));
        }
      });
    }
  }

  // ---------------------------------------------------------------- headers and footers on every page (View)
  //
  // docx-preview gives a page a header only from its own section (Word takes it from the section before when a
  // section has none), shows the number saved in the file in page-number fields, and Doc Studio's own page split
  // (Viewers.paginate) copies the header of the page it splits, even a first-page one. So View marks each section's
  // start and each page-number field in the copy it shows, draws every header and footer part once on a sheet of
  // its own (hfBytes), and pageHeaders then gives each page the header and footer Word would and its number.

  const PAGE_MARK = '\uF8F0', PAGES_MARK = '\uF8F1', SECT_OPEN = '\uF8E2', SECT_CLOSE = '\uF8E3', HEAD_ROW = '\uF8E4';
  const wc = (n, name) => ch(n, W, name);
  const wkids = (n) => kids(n).filter((c) => c.namespaceURI === W);
  const on = (el, name) => { const x = el && wc(el, name); if (!x) return false; const v = x.getAttributeNS(W, 'val'); return v == null || !/^(0|false|off)$/i.test(v); };

  // Page-number fields (PAGE, NUMPAGES) show a marker instead of the number saved in the file.
  function markPageFields(hdoc) {
    let changed = false;
    const markIn = (texts, mark) => texts.forEach((t, i) => { t.textContent = i ? '' : mark; changed = true; });
    for (const fs2 of [...hdoc.getElementsByTagNameNS(W, 'fldSimple')]) {
      const m = /^\s*(PAGE|NUMPAGES)\b/i.exec(fs2.getAttributeNS(W, 'instr') || '');
      if (m) markIn([...fs2.getElementsByTagNameNS(W, 't')], m[1].toUpperCase() === 'PAGE' ? PAGE_MARK : PAGES_MARK);
    }
    for (const p of [...hdoc.getElementsByTagNameNS(W, 'p')]) {
      let state = null, instr = '', mark = null, texts = [];
      for (const r of [...p.getElementsByTagNameNS(W, 'r')]) {
        const fc = wc(r, 'fldChar');
        const type = fc && fc.getAttributeNS(W, 'fldCharType');
        if (type === 'begin') { state = 'instr'; instr = ''; texts = []; mark = null; continue; }
        if (type === 'separate' && state === 'instr') { const m = /^\s*(PAGE|NUMPAGES)\b/i.exec(instr); mark = m ? (m[1].toUpperCase() === 'PAGE' ? PAGE_MARK : PAGES_MARK) : null; state = 'result'; continue; }
        if (type === 'end') {
          if (state === 'instr') { const m = /^\s*(PAGE|NUMPAGES)\b/i.exec(instr); if (m) { const nr = hdoc.createElementNS(W, 'w:r'); const t = hdoc.createElementNS(W, 'w:t'); t.textContent = m[1].toUpperCase() === 'PAGE' ? PAGE_MARK : PAGES_MARK; nr.append(t); r.after(nr); changed = true; } }
          else if (mark) markIn(texts, mark);
          state = null; continue;
        }
        if (state === 'instr') instr += [...r.getElementsByTagNameNS(W, 'instrText')].map((x) => x.textContent).join('');
        else if (state === 'result' && mark) texts.push(...r.getElementsByTagNameNS(W, 't'));
      }
    }
    return changed;
  }

  // Each section's headers and footers (with Word's rule that a section without one uses the section before's),
  // "different first page", and where its page numbers start.
  function sectionPlan(doc, settings) {
    const body = doc.getElementsByTagNameNS(W, 'body')[0];
    if (!body) return null;
    const sps = [...body.getElementsByTagNameNS(W, 'sectPr')].filter((sp) => sp.parentNode.localName === 'pPr' || sp.parentNode === body);
    const plan = [];
    sps.forEach((sp, k) => {
      const s = { titlePg: on(sp, 'titlePg'), header: {}, footer: {}, sp };
      for (const c of wkids(sp)) {
        const kind = c.localName === 'headerReference' ? 'header' : c.localName === 'footerReference' ? 'footer' : null;
        if (kind) s[kind][c.getAttributeNS(W, 'type') || 'default'] = c.getAttributeNS(R, 'id');
      }
      const prev = plan[k - 1];
      if (prev) for (const kind of ['header', 'footer']) for (const t of ['first', 'default', 'even']) if (!s[kind][t] && prev[kind][t]) s[kind][t] = prev[kind][t];
      const pn = wc(sp, 'pgNumType');
      const st = pn && pn.getAttributeNS(W, 'start');
      s.start = st != null && st !== '' ? +st : null;
      s.fmt = (pn && pn.getAttributeNS(W, 'fmt')) || 'decimal';
      // Margins and header/footer distances (px), which place the header and footer on the section's pages.
      const mar = wc(sp, 'pgMar');
      if (mar) s.mar = Object.fromEntries(['top', 'bottom', 'header', 'footer'].map((n) => [n, Math.abs(+mar.getAttributeNS(W, n) || 0) / 15]));
      plan.push(s);
    });
    return { sections: plan, evenOdd: !!settings && on(settings.documentElement, 'evenAndOddHeaders') };
  }

  // A marker at the start of each section's first paragraph, so pageHeaders knows where each section begins.
  function markSections(doc, plan) {
    const body = doc.getElementsByTagNameNS(W, 'body')[0];
    let k = 0, pending = true;
    for (const el of wkids(body)) {
      if (el.localName === 'sectPr') break;
      if (pending) {
        const p = el.localName === 'p' ? el : el.getElementsByTagNameNS(W, 'p')[0];
        if (p) {
          const r = doc.createElementNS(W, 'w:r'); const t = doc.createElementNS(W, 'w:t');
          t.textContent = `${SECT_OPEN}${k}${SECT_CLOSE}`; r.append(t);
          const ppr = wc(p, 'pPr'); if (ppr) ppr.after(r); else p.prepend(r);
          pending = false;
        }
      }
      if (el.localName === 'p' && plan.sections[k] && wc(wc(el, 'pPr'), 'sectPr') === plan.sections[k].sp) { k++; pending = true; }
    }
  }

  // A marker in the first cell of each table heading row (Word's "repeat as header row"), which docx-preview doesn't
  // show, so a table split across pages can repeat those rows (Viewers.paginate).
  function markHeadRows(doc) {
    for (const tr of doc.getElementsByTagNameNS(W, 'tr')) {
      if (!on(wc(tr, 'trPr'), 'tblHeader')) continue;
      const p = tr.getElementsByTagNameNS(W, 'p')[0];
      if (!p) continue;
      const r = doc.createElementNS(W, 'w:r'); const t = doc.createElementNS(W, 'w:t');
      t.textContent = HEAD_ROW; r.append(t);
      const ppr = wc(p, 'pPr'); if (ppr) ppr.after(r); else p.prepend(r);
    }
  }

  // A document with one page per header/footer part, so each can be drawn once (with the page size and margins
  // of a section that uses it).
  function partsSheet(docXml, plan) {
    const parts = { header: [], footer: [] };
    for (const s of plan.sections) for (const kind of ['header', 'footer']) for (const t of ['first', 'default', 'even']) {
      const id = s[kind][t];
      if (id && !parts[kind].some((x) => x.id === id)) parts[kind].push({ id, s });
    }
    const n = Math.max(parts.header.length, parts.footer.length);
    if (!n) return null;
    const ser = new XMLSerializer();
    let body = '';
    for (let i = 0; i < n; i++) {
      const hd = parts.header[i], ft = parts.footer[i], s = (hd || ft).s;
      const size = ['pgSz', 'pgMar'].map((nm) => wc(s.sp, nm)).filter(Boolean).map((x) => ser.serializeToString(x)).join('');
      body += `<w:p><w:pPr><w:sectPr>${hd ? `<w:headerReference w:type="default" r:id="${hd.id}"/>` : ''}${ft ? `<w:footerReference w:type="default" r:id="${ft.id}"/>` : ''}${size}</w:sectPr></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>`;
    }
    return { xml: docXml.replace(/<w:body\b[^>]*>[\s\S]*<\/w:body>/, `<w:body>${body}<w:sectPr/></w:body>`), order: Array.from({ length: n }, (_, i) => ({ header: parts.header[i] && parts.header[i].id, footer: parts.footer[i] && parts.footer[i].id })) };
  }

  // The copy View renders: { bytes, hf: { bytes, order } | null, plan }.
  async function viewCopy(data) {
    try {
      const zip = await JSZip.loadAsync(data);
      const rels = zip.file('_rels/.rels');
      const main = rels ? (/Target="\/?([^"]+)"[^>]*officeDocument"|officeDocument"[^>]*Target="\/?([^"]+)"/.exec(await rels.async('string')) || []).slice(1).find(Boolean) : null;
      const mainPath = main || 'word/document.xml';
      const f = zip.file(mainPath);
      if (!f) return { bytes: data, hf: null, plan: null, tabs: null };
      const parse = async (file) => (file ? new DOMParser().parseFromString(await file.async('string'), 'application/xml') : null);
      const doc = await parse(f);
      const stylesPath = mainPath.replace(/[^/]+$/, 'styles.xml');
      const styles = await parse(zip.file(stylesPath));
      const settings = await parse(zip.file(mainPath.replace(/[^/]+$/, 'settings.xml')));
      const st = styleTabs(styles);
      const step = (+((settings && settings.getElementsByTagNameNS(W, 'defaultTabStop')[0]) || { getAttributeNS: () => 720 }).getAttributeNS(W, 'val') || 720) / 15;
      const tabs = { lists: [], step };
      dropShapeFallbacks(doc);
      prepareCopy(doc, styles);
      plainTocLinks(doc);
      tableStyleOrder(doc, styles);
      markTabs(doc, st, tabs.lists);
      for (const hf of zip.file(/(header|footer)\d*\.xml$/)) {
        const hdoc = await parse(hf);
        dropShapeFallbacks(hdoc);
        prepareCopy(hdoc, styles);
        markPageFields(hdoc);
        markTabs(hdoc, st, tabs.lists);
        zip.file(hf.name, new XMLSerializer().serializeToString(hdoc));
      }
      const plan = sectionPlan(doc, settings);
      if (plan) markSections(doc, plan);
      markHeadRows(doc);
      const docXml = new XMLSerializer().serializeToString(doc);
      zip.file(mainPath, docXml);
      if (styles) zip.file(stylesPath, new XMLSerializer().serializeToString(styles));
      const bytes = await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
      let hf = null;
      const sheet = plan && partsSheet(docXml, plan);
      if (sheet) { zip.file(mainPath, sheet.xml); hf = { bytes: await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' }), order: sheet.order }; }
      if (plan) plan.sections.forEach((s) => delete s.sp);
      return { bytes, hf, plan, tabs };
    } catch { return { bytes: data, hf: null, plan: null, tabs: null }; }
  }

  // Draws every header and footer part once (from viewCopy's hf sheet) and keeps them on root._ddHF for pageHeaders.
  async function headerSheet(root, prep, options) {
    root._ddTabs = prep.tabs && prep.tabs.lists.length ? prep.tabs : null;
    if (root._ddTabs) tabSpans(root);
    const tpl = { header: new Map(), footer: new Map() };
    if (prep.plan && prep.hf) {
      const tmp = document.createElement('div');
      await docx.renderAsync(prep.hf.bytes, tmp, null, options);
      [...tmp.querySelectorAll('section.docx')].forEach((sec, i) => {
        const o = prep.hf.order[i];
        if (!o) return;
        for (const kind of ['header', 'footer']) {
          const el = sec.querySelector(`:scope > ${kind}`);
          if (o[kind] && el) { el.dataset.ddPart = o[kind]; numberSpans(el); tabSpans(el); tpl[kind].set(o[kind], el); }
        }
      });
    }
    root._ddHF = prep.plan ? { plan: prep.plan, tpl } : null;
    // Each section's first block, from the markers viewCopy put in (the markers are taken out again).
    const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const found = [];
    for (let n = walk.nextNode(); n; n = walk.nextNode()) if (n.data.includes(SECT_OPEN) || n.data.includes(HEAD_ROW)) found.push(n);
    const re = new RegExp(`${SECT_OPEN}(\\d+)${SECT_CLOSE}`, 'g');
    for (const n of found) {
      const art = n.parentElement && n.parentElement.closest('section.docx > article');
      let block = n.parentElement;
      while (block && block.parentElement !== art) block = block.parentElement;
      for (const m of n.data.matchAll(re)) if (block && block.dataset.ddSect == null) block.dataset.ddSect = m[1];
      if (n.data.includes(HEAD_ROW)) { const tr = n.parentElement.closest('tr'); if (tr) tr.dataset.ddHead = '1'; }
      n.data = n.data.replace(re, '').split(HEAD_ROW).join('');
      const span = n.parentElement;
      if (!n.data) { n.remove(); if (span && span.tagName === 'SPAN' && !span.childNodes.length) span.remove(); }
    }
    pageHeaders(root);
  }

  // Edit: the section plan and every header and footer part drawn once, as View has them (headerSheet), for the
  // copies Edit puts on each page. Tabs in them use `lists` (shared with the body's tab spans). Returns
  // { plan, tpl: { header: Map(rId → element), footer } } or null.
  async function editHeaders(data, options, lists) {
    try {
      const zip = await JSZip.loadAsync(data);
      const rels = zip.file('_rels/.rels');
      const main = rels ? (/Target="\/?([^"]+)"[^>]*officeDocument"|officeDocument"[^>]*Target="\/?([^"]+)"/.exec(await rels.async('string')) || []).slice(1).find(Boolean) : null;
      const mainPath = main || 'word/document.xml';
      const f = zip.file(mainPath);
      if (!f) return null;
      const parse = async (file) => (file ? new DOMParser().parseFromString(await file.async('string'), 'application/xml') : null);
      const docXml = await f.async('string');
      const doc = new DOMParser().parseFromString(docXml, 'application/xml');
      const stylesPath = mainPath.replace(/[^/]+$/, 'styles.xml');
      const styles = await parse(zip.file(stylesPath));
      const settings = await parse(zip.file(mainPath.replace(/[^/]+$/, 'settings.xml')));
      const plan = sectionPlan(doc, settings);
      if (!plan) return null;
      const st = styleTabs(styles);
      for (const hf of zip.file(/(header|footer)\d*\.xml$/)) {
        const hdoc = await parse(hf);
        dropShapeFallbacks(hdoc);
        prepareCopy(hdoc, styles);
        markPageFields(hdoc);
        markTabs(hdoc, st, lists);
        zip.file(hf.name, new XMLSerializer().serializeToString(hdoc));
      }
      if (styles) zip.file(stylesPath, new XMLSerializer().serializeToString(styles));
      const tpl = { header: new Map(), footer: new Map() };
      const sheet = partsSheet(docXml, plan);
      if (sheet) {
        zip.file(mainPath, sheet.xml);
        const tmp = document.createElement('div');
        await docx.renderAsync(await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' }), tmp, null, options);
        [...tmp.querySelectorAll('section.docx')].forEach((sec, i) => {
          const o = sheet.order[i];
          if (!o) return;
          for (const kind of ['header', 'footer']) {
            const el = sec.querySelector(`:scope > ${kind}`);
            if (o[kind] && el) { numberSpans(el); tabSpans(el); tpl[kind].set(o[kind], el); }
          }
        });
      }
      plan.sections.forEach((s) => delete s.sp);
      return { plan, tpl };
    } catch { return null; }
  }

  // The runs of a paragraph that show a PAGE or NUMPAGES field's result: Map(w:r → 'PAGE' | 'NUMPAGES'), the
  // first run of each result only (Edit shows the page's number in place of the one saved in the file).
  function pageFieldRuns(p) {
    const out = new Map();
    const fieldOf = (instr) => { const m = /^\s*(PAGE|NUMPAGES)\b/i.exec(instr || ''); return m ? m[1].toUpperCase() : null; };
    for (const fs2 of p.getElementsByTagNameNS(W, 'fldSimple')) {
      const k = fieldOf(fs2.getAttributeNS(W, 'instr'));
      const r = k && fs2.getElementsByTagNameNS(W, 'r')[0];
      if (r) out.set(r, k);
    }
    let state = null, instr = '', kind = null, done = false;
    for (const r of p.getElementsByTagNameNS(W, 'r')) {
      const fc = wc(r, 'fldChar');
      const type = fc && fc.getAttributeNS(W, 'fldCharType');
      if (type === 'begin') { state = 'instr'; instr = ''; continue; }
      if (type === 'separate' && state === 'instr') { kind = fieldOf(instr); state = 'result'; done = false; continue; }
      if (type === 'end') { state = null; kind = null; continue; }
      if (state === 'instr') instr += [...r.getElementsByTagNameNS(W, 'instrText')].map((x) => x.textContent).join('');
      else if (state === 'result' && kind && !done && r.getElementsByTagNameNS(W, 't').length) { out.set(r, kind); done = true; }
    }
    return out;
  }

  // The page-number markers become spans that pageHeaders fills in.
  function numberSpans(el) {
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const nodes = [];
    for (let n = walk.nextNode(); n; n = walk.nextNode()) if (n.data.includes(PAGE_MARK) || n.data.includes(PAGES_MARK)) nodes.push(n);
    for (const n of nodes) {
      const frag = document.createDocumentFragment();
      for (const part of n.data.split(/([\uF8F0\uF8F1])/)) {
        if (part === PAGE_MARK || part === PAGES_MARK) { const s = document.createElement('span'); s.className = part === PAGE_MARK ? 'dd-page-num' : 'dd-page-count'; frag.append(s); }
        else if (part) frag.append(document.createTextNode(part));
      }
      n.replaceWith(frag);
    }
  }

  const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  function pageLabel(n, fmt) {
    if (/roman/i.test(fmt)) { let s = ''; for (const [v, r] of ROMAN) while (n >= v) { s += r; n -= v; } return fmt === 'upperRoman' ? s.toUpperCase() : s; }
    if (/letter/i.test(fmt)) { const s = String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1); return fmt === 'upperLetter' ? s.toUpperCase() : s; }
    return String(n);
  }

  // Gives every page the header and footer Word shows there, and its page number. Runs again after each page split.
  function pageHeaders(root) {
    const hf = root._ddHF;
    if (hf) pageParts(root, hf);
    layoutTabs(root);
  }
  function pageParts(root, hf) {
    const { sections, evenOdd } = hf.plan;
    const pages = [...root.querySelectorAll('section.docx')];
    let sect = 0, num = 0;
    pages.forEach((page) => {
      const art = page.querySelector(':scope > article');
      const first = art && art.firstElementChild;
      const starts = first && first.dataset.ddSect != null ? +first.dataset.ddSect : null;
      if (starts != null) sect = starts;
      const s = sections[sect] || sections[sections.length - 1];
      const isFirst = starts != null;
      num = isFirst && s.start != null ? s.start : num + 1;
      const type = s.titlePg && isFirst ? 'first' : evenOdd && num % 2 === 0 ? 'even' : 'default';
      for (const kind of ['header', 'footer']) {
        const id = s[kind][type] || null;
        const cur = page.querySelector(`:scope > ${kind}`);
        const keep = cur && cur.dataset.ddPart && cur.dataset.ddPart === id;
        const t = id && hf.tpl[kind].get(id);
        // No part, or an empty one (nothing drawn): no header or footer on this page.
        if (!keep && !t) { if (cur && hf.tpl[kind].size) cur.remove(); continue; }
        const el = keep ? cur : t.cloneNode(true);
        if (s.mar) {
          // Where the section puts it (the copy was drawn on a page of another section).
          if (kind === 'header') Object.assign(el.style, { marginTop: `${s.mar.header - s.mar.top}px`, minHeight: `${s.mar.top - s.mar.header}px` });
          // Word's footer distance is to the bottom of the footer's text: the footer's bottom edge goes there.
          else Object.assign(el.style, { marginBottom: `${s.mar.footer - s.mar.bottom}px`, minHeight: '' });
        }
        if (keep) continue;
        if (cur) cur.replaceWith(el);
        else if (kind === 'header') page.prepend(el);
        else page.append(el);
      }
      // Blocks that carry on into the section from an earlier page keep the section's number running.
      for (const b of art ? art.children : []) if (b !== first && b.dataset.ddSect != null) sect = +b.dataset.ddSect;
      page.dataset.ddPageNo = pageLabel(num, s.fmt);
    });
    for (const page of pages) {
      page.querySelectorAll(':scope > header .dd-page-num, :scope > footer .dd-page-num').forEach((x) => { x.textContent = page.dataset.ddPageNo; });
      page.querySelectorAll(':scope > header .dd-page-count, :scope > footer .dd-page-count').forEach((x) => { x.textContent = String(pages.length); });
    }
  }

  // ---------------------------------------------------------------- drawing shapes and text boxes

  // ---------------------------------------------------------------- freeform shapes (a:custGeom)

  // A freeform shape's outline as SVG path data, for a shape `w` x `hh` pixels. Word describes it with guides
  // (named values worked out from formulas, gdLst) and paths of moveTo/lnTo/cubicBezTo/quadBezTo/arcTo/close points.
  // Returns [{ d, fill, stroke }] (one per path).
  function customPaths(cust, w, hh) {
    const W2 = w * EMU, H2 = hh * EMU; // the shape's size in EMUs, which the guides are measured in
    const g = {
      w: W2, h: H2, l: 0, t: 0, r: W2, b: H2, hc: W2 / 2, vc: H2 / 2, wd2: W2 / 2, hd2: H2 / 2, wd3: W2 / 3, hd3: H2 / 3,
      wd4: W2 / 4, hd4: H2 / 4, wd5: W2 / 5, hd5: H2 / 5, wd6: W2 / 6, hd6: H2 / 6, wd8: W2 / 8, hd8: H2 / 8, wd10: W2 / 10, hd10: H2 / 10,
      wd12: W2 / 12, wd32: W2 / 32, ss: Math.min(W2, H2), ls: Math.max(W2, H2), cd2: 10800000, cd4: 5400000, cd8: 2700000,
      '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000,
    };
    for (const k of [2, 4, 6, 8, 16, 32]) g[`ssd${k}`] = g.ss / k;
    const num = (v) => (v in g ? g[v] : +v || 0);
    const ang = (v) => num(v) / 60000 * Math.PI / 180;
    const evalGd = (gd) => {
      const [op, ...a] = (gd.getAttribute('fmla') || '').trim().split(/\s+/);
      const [x, y, z] = a.map(num);
      switch (op) {
        case '*/': return z ? (x * y) / z : 0;
        case '+-': return x + y - z;
        case '+/': return z ? (x + y) / z : 0;
        case '?:': return x > 0 ? y : z;
        case 'abs': return Math.abs(x);
        case 'at2': return Math.atan2(y, x) * 180 / Math.PI * 60000;
        case 'cat2': return x * Math.cos(Math.atan2(z, y));
        case 'sat2': return x * Math.sin(Math.atan2(z, y));
        case 'cos': return x * Math.cos(ang(a[1]));
        case 'sin': return x * Math.sin(ang(a[1]));
        case 'tan': return x * Math.tan(ang(a[1]));
        case 'max': return Math.max(x, y);
        case 'min': return Math.min(x, y);
        case 'mod': return Math.sqrt(x * x + y * y + z * z);
        case 'pin': return y < x ? x : y > z ? z : y;
        case 'sqrt': return Math.sqrt(Math.max(0, x));
        case 'val': return x;
        default: return 0;
      }
    };
    for (const list of [ch(cust, A, 'avLst'), ch(cust, A, 'gdLst')]) for (const gd of kids(list)) if (gd.localName === 'gd') g[gd.getAttribute('name')] = evalGd(gd);
    const out = [];
    for (const path of kids(ch(cust, A, 'pathLst'))) {
      if (path.localName !== 'path') continue;
      const pw = +path.getAttribute('w') || W2, ph = +path.getAttribute('h') || H2;
      const sx = w / pw, sy = hh / ph;
      const pt = (p) => [num(p.getAttribute('x')) * sx, num(p.getAttribute('y')) * sy];
      const f = (n) => +n.toFixed(2);
      let cur = [0, 0], start = [0, 0];
      const d = [];
      for (const c of kids(path)) {
        const pts = kids(c).filter((p) => p.localName === 'pt').map(pt);
        switch (c.localName) {
          case 'moveTo': if (pts[0]) { cur = start = pts[0]; d.push(`M${f(cur[0])} ${f(cur[1])}`); } break;
          case 'lnTo': if (pts[0]) { cur = pts[0]; d.push(`L${f(cur[0])} ${f(cur[1])}`); } break;
          case 'cubicBezTo': if (pts.length === 3) { d.push(`C${pts.map((p) => `${f(p[0])} ${f(p[1])}`).join(' ')}`); cur = pts[2]; } break;
          case 'quadBezTo': if (pts.length === 2) { d.push(`Q${pts.map((p) => `${f(p[0])} ${f(p[1])}`).join(' ')}`); cur = pts[1]; } break;
          case 'arcTo': {
            // An arc of the ellipse with radii wR, hR from angle stAng, turning swAng (Word's angles are measured on
            // the ellipse as drawn, so they are turned into the ellipse's own angles first).
            const rx = num(c.getAttribute('wR')) * sx, ry = num(c.getAttribute('hR')) * sy;
            const st = ang(c.getAttribute('stAng')), sw = ang(c.getAttribute('swAng'));
            const param = (a) => Math.atan2(Math.sin(a) * (rx || 1), Math.cos(a) * (ry || 1));
            const t1 = param(st), t2 = param(st + sw);
            const cx = cur[0] - rx * Math.cos(t1), cy = cur[1] - ry * Math.sin(t1);
            const end = [cx + rx * Math.cos(t2), cy + ry * Math.sin(t2)];
            if (Math.abs(sw) >= 2 * Math.PI - 1e-6) {
              // A whole ellipse: two halves (SVG can't draw a closed arc in one step).
              const mid = [cx - rx * Math.cos(t1), cy - ry * Math.sin(t1)];
              d.push(`A${f(rx)} ${f(ry)} 0 1 ${sw > 0 ? 1 : 0} ${f(mid[0])} ${f(mid[1])}`, `A${f(rx)} ${f(ry)} 0 1 ${sw > 0 ? 1 : 0} ${f(cur[0])} ${f(cur[1])}`);
            } else d.push(`A${f(rx)} ${f(ry)} 0 ${Math.abs(sw) > Math.PI ? 1 : 0} ${sw > 0 ? 1 : 0} ${f(end[0])} ${f(end[1])}`);
            cur = Math.abs(sw) >= 2 * Math.PI - 1e-6 ? cur : end;
            break;
          }
          case 'close': d.push('Z'); cur = start; break;
          default: break;
        }
      }
      out.push({ d: d.join(' '), fill: path.getAttribute('fill') !== 'none', stroke: path.getAttribute('stroke') !== '0' && path.getAttribute('stroke') !== 'false' });
    }
    return out;
  }

  const svgNS = 'http://www.w3.org/2000/svg';
  let uid = 0;
  // The outline of a shape `w` x `hh` pixels, inset by `i` (half the line width): [SVG tag, attributes].
  function geometry(d, w, hh, i) {
    const box = { x: i, y: i, width: Math.max(0, w - 2 * i), height: Math.max(0, hh - 2 * i) };
    switch (d.geom) {
      case 'ellipse': return ['ellipse', { cx: w / 2, cy: hh / 2, rx: Math.max(0, w / 2 - i), ry: Math.max(0, hh / 2 - i) }];
      case 'roundRect': { const r = Math.min(w, hh) * (d.adj ?? 16667) / 100000; return ['rect', { ...box, rx: r, ry: r }]; }
      case 'line': case 'straightConnector1': {
        const x1 = d.flipH ? w : 0, x2 = d.flipH ? 0 : w, y1 = d.flipV ? hh : 0, y2 = d.flipV ? 0 : hh;
        return ['line', { x1, y1, x2, y2 }];
      }
      case 'triangle': return ['polygon', { points: `${w / 2},${i} ${w - i},${hh - i} ${i},${hh - i}` }];
      case 'rightArrow': return ['polygon', { points: `${i},${hh * 0.25} ${w * 0.6},${hh * 0.25} ${w * 0.6},${i} ${w - i},${hh / 2} ${w * 0.6},${hh - i} ${w * 0.6},${hh * 0.75} ${i},${hh * 0.75}` }];
      case 'star5': {
        const pts = [];
        for (let k = 0; k < 10; k++) { const r = k % 2 ? 0.38 : 0.5; const a = -Math.PI / 2 + k * Math.PI / 5; pts.push(`${w / 2 + Math.cos(a) * r * w},${hh / 2 + Math.sin(a) * r * hh}`); }
        return ['polygon', { points: pts.join(' ') }];
      }
      default: return ['rect', box];
    }
  }
  function shapeSvg(d) {
    const w = Math.max(1, d.w), hh = Math.max(1, d.h), sw = d.line === 'none' ? 0 : d.lineW || 0;
    const svg = document.createElementNS(svgNS, 'svg');
    svg.setAttribute('width', w); svg.setAttribute('height', hh);
    svg.setAttribute('viewBox', `0 0 ${w} ${hh}`);
    svg.setAttribute('class', 'dd-shape-svg');
    const el = (tag, attrs, parent = svg) => { const e = document.createElementNS(svgNS, tag); for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v); parent.append(e); return e; };
    // The outlines: one for a preset shape, one per path for a freeform shape.
    const outlines = d.cust
      ? customPaths(d.cust, w, hh).map((p) => ['path', { d: p.d }, p.fill, p.stroke])
      : [[...geometry(d, w, hh, sw / 2), true, true]];
    const isLine = outlines.length === 1 && outlines[0][0] === 'line';
    let fill = isLine || !d.fill ? 'none' : d.fill;
    const defs = (fill && typeof fill === 'object') || d.img ? el('defs', {}) : null;
    if (fill && typeof fill === 'object') {
      // A gradient: its stops along its angle (Word measures the angle clockwise from left to right).
      const id = `dd-grad-${++uid}`;
      const g = fill.radial
        ? el('radialGradient', { id, cx: fill.cx, cy: fill.cy, r: fill.r }, defs)
        : el('linearGradient', { id, gradientTransform: `rotate(${fill.angle || 0} 0.5 0.5)` }, defs);
      for (const s of fill.stops) el('stop', { offset: `${s.pos}%`, 'stop-color': s.colour }, g);
      fill = `url(#${id})`;
    }
    if (d.img) {
      // A picture, cut to the shape (a round photo is a picture in an ellipse).
      const id = `dd-clip-${++uid}`;
      const clip = el('clipPath', { id }, defs);
      for (const [tag, attrs, filled] of outlines) if (filled) el(tag, attrs, clip);
      if (fill !== 'none') for (const [tag, attrs, filled] of outlines) if (filled) el(tag, { ...attrs, fill, stroke: 'none' });
      el('image', { href: d.img, x: 0, y: 0, width: w, height: hh, preserveAspectRatio: 'none', 'clip-path': `url(#${id})` });
      fill = 'none';
    }
    const dash = d.dash && d.dash !== 'solid' ? (/dot/i.test(d.dash) ? `${sw} ${sw * 2}` : `${sw * 4} ${sw * 3}`) : null;
    for (const [tag, attrs, filled, stroked] of outlines) {
      const f = filled ? fill : 'none', s = stroked && sw ? d.line : 'none';
      if (f === 'none' && s === 'none') continue;
      const paint = { fill: f, stroke: s, 'stroke-width': sw, 'fill-rule': 'evenodd' };
      if (dash) paint['stroke-dasharray'] = dash;
      el(tag, { ...attrs, ...paint });
    }
    return svg;
  }
  function shapeText(d) {
    if (!d.text || !d.text.some((p) => p.runs.some((r) => r.text.trim()))) return null;
    const t = document.createElement('span');
    t.className = 'dd-shape-text';
    Object.assign(t.style, { padding: d.insets.map((x) => `${x}px`).join(' '), justifyContent: { ctr: 'center', b: 'flex-end' }[d.vAnchor] || 'flex-start' });
    for (const p of d.text) {
      const line = document.createElement('span');
      line.className = 'dd-shape-p';
      line.style.textAlign = { center: 'center', right: 'right', end: 'right', both: 'justify' }[p.align] || 'left';
      for (const r of p.runs) {
        const s = document.createElement('span');
        s.textContent = r.text;
        if (r.b) s.style.fontWeight = '700';
        if (r.i) s.style.fontStyle = 'italic';
        if (r.u) s.style.textDecoration = 'underline';
        if (r.size) s.style.fontSize = `${r.size}pt`;
        if (r.color) s.style.color = r.color;
        if (r.font) s.style.fontFamily = `"${r.font}"`;
        if (r.spacing) s.style.letterSpacing = `${r.spacing}pt`;
        line.append(s);
      }
      if (!line.textContent) line.textContent = ' ';
      t.append(line);
    }
    return t;
  }
  function shapeElement(d) {
    const box = document.createElement('span');
    box.className = 'dd-shape';
    box.contentEditable = 'false';
    box.dataset.ddShape = d.id || '';
    Object.assign(box.style, { width: `${d.w}px`, height: `${d.h}px` });
    if (d.rot) box.style.transform = `rotate(${d.rot}deg)`;
    if (d.shadow) box.style.filter = d.shadow;
    if (d.parts) {
      // A group: each shape and picture in its own place in the box.
      for (const part of d.parts) {
        const s = document.createElement('span');
        s.className = 'dd-shape-part';
        Object.assign(s.style, { left: `${part.x}px`, top: `${part.y}px`, width: `${part.w}px`, height: `${part.h}px` });
        if (part.rot) s.style.transform = `rotate(${part.rot}deg)`;
        if (part.shadow) s.style.filter = part.shadow;
        s.append(flipped(shapeSvg(part), part));
        const t = shapeText(part);
        if (t) s.append(t);
        box.append(s);
      }
      return box;
    }
    box.append(flipped(shapeSvg(d), d));
    const t = shapeText(d);
    if (t) box.append(t);
    return box;
  }
  // A shape's drawing turned over as Word flips it (lines are flipped in their geometry; text is never mirrored).
  function flipped(svg, d) {
    if ((d.flipH || d.flipV) && d.geom !== 'line' && d.geom !== 'straightConnector1') {
      svg.style.transform = `scale(${d.flipH ? -1 : 1}, ${d.flipV ? -1 : 1})`;
    }
    return svg;
  }
  // Before layout: draw each shape in its paragraph (where Word anchors or places it in line), and take pictures and
  // shapes that sit in front of or behind the text out of the text, so they don't make their line taller (docx-preview
  // draws them as an inline block as tall as the picture) before the pages are laid out.
  // docx-preview crops a picture by clipping it and scaling it up around its middle, which shows the kept part off
  // to one side when more is cut from one side than the other. Scaling from the point that keeps the kept part in
  // the picture's box shows it where Word does.
  function fixCrops(root) {
    for (const img of root.querySelectorAll('section.docx img')) {
      const m = /rect\(\s*([\d.]+)%\s+([\d.]+)%\s+([\d.]+)%\s+([\d.]+)%\s*\)/.exec(img.style.clipPath || '');
      if (!m) continue;
      const [t, r, b, l] = [+m[1] / 100, 1 - m[2] / 100, 1 - m[3] / 100, +m[4] / 100];
      img.style.transformOrigin = `${l + r > 0 ? (l / (l + r)) * 100 : 50}% ${t + b > 0 ? (t / (t + b)) * 100 : 50}%`;
    }
  }
  function mapPictures(root, info) {
    fixCrops(root);
    const pics = info.drawings.filter((d) => d.kind === 'pic');
    const imgs = [...root.querySelectorAll('section.docx > article img')].filter((i) => !i.closest('.dd-shape, svg, .dd-hf-clone'));
    if (imgs.length !== pics.length) return;
    pics.forEach((d, k) => {
      const img = imgs[k];
      // The picture's frame (drawn half inside, half outside its edge, as Word does) and shadow. A cropped picture
      // (docx-preview crops with clip-path, which would cut them off too) gets them on a box around it, which also
      // takes its turn; the picture keeps its crop.
      const frame = d.line && d.line !== 'none' && d.lineW ? { outline: `${d.lineW}px solid ${d.line}`, outlineOffset: `${-d.lineW / 2}px` } : null;
      let target = img;
      if ((frame || d.shadow) && img.style.clipPath) {
        let box = img.parentElement && img.parentElement.classList.contains('dd-pic-frame') ? img.parentElement : null;
        if (!box) {
          box = document.createElement('span');
          box.className = 'dd-pic-frame';
          box.contentEditable = 'false';
          Object.assign(box.style, { width: img.style.width, height: img.style.height });
          const turn = /rotate\([^)]*\)/.exec(img.style.transform || '');
          if (turn) { box.style.transform = turn[0]; img.style.transform = img.style.transform.replace(turn[0], '').trim(); }
          img.before(box);
          box.append(img);
        }
        target = box;
      }
      if (frame) Object.assign(target.style, frame);
      if (d.shadow) target.style.filter = d.shadow;
      const holder = target === img ? img.parentElement : target.parentElement;
      d.el = holder && holder.tagName === 'DIV' ? holder : target;
      d.el.dataset.ddPic = d.id || '';
    });
  }
  function drawShapes(root, info) {
    if (!info || !info.drawings) return;
    root.querySelectorAll('.dd-shape').forEach((x) => x.remove());
    const ps = [...root.querySelectorAll('section.docx > article p')];
    for (const d of info.drawings) {
      if ((d.kind !== 'shape' && !(d.kind === 'chart' && d.chart)) || !ps[d.pi]) continue;
      const el = d.kind === 'chart' ? chartElement(d) : shapeElement(d);
      d.el = el;
      const p = ps[d.pi];
      // An inline chart goes in the empty box docx-preview left for it (same size), which is hidden.
      const key = String(d.id || d.chartRel);
      const spot = d.kind === 'chart' && !d.anchor && ([...p.querySelectorAll('div[data-dd-chart-spot]')].find((x) => x.dataset.ddChartSpot === key)
        || [...p.querySelectorAll('div')].find((x) => !x.dataset.ddChartSpot && !x.querySelector('img, svg, .dd-shape') && Math.abs(x.offsetWidth - d.w) < 3));
      if (spot) { spot.dataset.ddChartSpot = key; spot.style.display = 'none'; spot.after(el); }
      else if (d.anchor) p.prepend(el); else p.append(el);
    }
    mapPictures(root, info);
    for (const d of info.drawings) {
      if (!d.el || !d.anchor || d.wrap !== 'wrapNone') continue;
      Object.assign(d.el.style, { position: 'absolute', display: 'block', width: `${d.w}px`, height: `${d.h}px` });
    }
    // Shapes in headers and footers: each rendered header or footer is matched to its part by its paragraphs' text,
    // and gets its own copy of the part's shapes (marked data-dd-hf="part:drawing" for place).
    for (const hf of root.querySelectorAll('section.docx > header, section.docx > footer')) {
      const hps = [...hf.querySelectorAll('p')];
      // Digits are left out: page numbers are filled in per page, so they differ from the number saved in the file.
      const sig = hps.map((p) => p.textContent.replace(/[\s\u200b\ue000-\uf8ff\d]+/g, ''));
      const k = (info.hf || []).findIndex((x) => x.sig.length === sig.length && x.sig.every((t, i) => t.replace(/\d+/g, '') === sig[i]));
      if (k < 0) continue;
      info.hf[k].drawings.forEach((d, j) => {
        const p = hps[d.pi];
        if (d.kind !== 'shape' || !p) return;
        const el = shapeElement(d);
        el.dataset.ddHf = `${k}:${j}`;
        if (d.anchor) p.prepend(el); else p.append(el);
        if (d.anchor && d.wrap === 'wrapNone') Object.assign(el.style, { position: 'absolute', display: 'block', width: `${d.w}px`, height: `${d.h}px` });
      });
    }
  }

  // ---------------------------------------------------------------- charts
  //
  // docx-preview leaves a chart's box empty. Word keeps each chart's last values in the chart part (the numbers
  // and labels it drew, as a cache next to the embedded spreadsheet), so pie, doughnut, bar/column, line and area
  // charts are drawn here from those, in the theme's colours, as an SVG the size of the box.
  const CH = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  const CHART_TYPES = ['pieChart', 'pie3DChart', 'ofPieChart', 'doughnutChart', 'barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart'];
  const cv = (n, name) => { const e = n && ch(n, CH, name); return e ? e.getAttribute('val') : null; };
  const cbool = (n, name) => { const v = cv(n, name); return v != null && !/^(0|false)$/.test(v); };
  // The text style of a chart part's txPr (size in points, colour, bold).
  function chartText(txPr, fallback) {
    const def = txPr && deep(txPr, A, 'defRPr');
    const fill = def && ch(def, A, 'solidFill');
    return {
      size: def && def.getAttribute('sz') ? +def.getAttribute('sz') / 100 : fallback.size,
      colour: (fill && colourIn(fill)) || fallback.colour,
      bold: def && def.getAttribute('b') != null ? def.getAttribute('b') === '1' : fallback.bold,
    };
  }
  function cachePoints(ref) {
    const cache = ref && (deep(ref, CH, 'strCache') || deep(ref, CH, 'numCache') || deep(ref, CH, 'strLit') || deep(ref, CH, 'numLit'));
    if (!cache) return [];
    const out = [];
    for (const pt of cache.getElementsByTagNameNS(CH, 'pt')) { const v = ch(pt, CH, 'v'); out[+pt.getAttribute('idx') || 0] = v ? v.textContent : ''; }
    const n = +(cv(cache, 'ptCount') || out.length);
    return Array.from({ length: Math.max(n, out.length) }, (_, i) => (out[i] == null ? '' : out[i]));
  }
  function readChart(xml) {
    const doc = new DOMParser().parseFromString(xml, 'application/xml');
    const chart = deep(doc, CH, 'chart');
    const plot = chart && ch(chart, CH, 'plotArea');
    const node = plot && kids(plot).find((k) => k.namespaceURI === CH && CHART_TYPES.includes(k.localName));
    if (!node) return null;
    const type = node.localName.replace(/3D|ofPie/, (m) => (m === 'ofPie' ? 'pie' : '')).replace(/Chart$/, '');
    const space = doc.documentElement;
    const base = chartText(ch(space, CH, 'txPr'), { size: 10, colour: '#595959', bold: false });
    const lbls = (n) => { const d = n && ch(n, CH, 'dLbls'); return d && !cbool(d, 'delete') ? { pct: cbool(d, 'showPercent'), val: cbool(d, 'showVal'), cat: cbool(d, 'showCatName'), text: chartText(ch(d, CH, 'txPr'), base), pos: cv(d, 'dLblPos') } : null; };
    const chartLabels = lbls(node);
    const series = [...node.getElementsByTagNameNS(CH, 'ser')].filter((s) => s.parentNode === node).map((s) => {
      const sp = ch(s, CH, 'spPr');
      const points = {};
      for (const dp of s.getElementsByTagNameNS(CH, 'dPt')) {
        const dsp = ch(dp, CH, 'spPr');
        points[+cv(dp, 'idx')] = { fill: dsp && colourOf(dsp), line: dsp && ch(dsp, A, 'ln') && colourOf(ch(dsp, A, 'ln')), lineW: dsp && ch(dsp, A, 'ln') ? (+ch(dsp, A, 'ln').getAttribute('w') || 9525) / EMU : 0 };
      }
      const ln = sp && ch(sp, A, 'ln');
      const sl = lbls(s);
      return {
        name: cachePoints(ch(s, CH, 'tx'))[0] || '',
        cats: cachePoints(ch(s, CH, 'cat')),
        vals: cachePoints(ch(s, CH, 'val')).map((v) => +v || 0),
        fill: sp && colourOf(sp), line: ln && colourOf(ln), lineW: ln && ln.getAttribute('w') ? +ln.getAttribute('w') / EMU : null,
        points, labels: sl || chartLabels,
      };
    });
    if (!series.length) return null;
    const legend = ch(chart, CH, 'legend');
    const bg = ch(space, CH, 'spPr');
    const title = ch(chart, CH, 'title');
    const titleText = title && !cbool(chart, 'autoTitleDeleted') ? [...title.getElementsByTagNameNS(A, 't')].map((t) => t.textContent).join('') : '';
    return {
      type, series, barDir: cv(node, 'barDir') || 'col', grouping: cv(node, 'grouping') || 'clustered',
      vary: cbool(node, 'varyColors') || type === 'pie' || type === 'doughnut',
      hole: type === 'doughnut' ? (+(cv(node, 'holeSize') || 50)) / 100 : 0, start: +(cv(node, 'firstSliceAng') || 0),
      gap: +(cv(node, 'gapWidth') || 150) / 100,
      legend: legend ? { pos: cv(legend, 'legendPos') || 'r', text: chartText(ch(legend, CH, 'txPr'), base) } : null,
      title: titleText ? { text: titleText, style: chartText(ch(title, CH, 'txPr'), { ...base, size: 14 }) } : null,
      bg: bg ? colourOf(bg) : '#ffffff', base, font: theme.majorFont || null,
    };
  }
  // Charts' parts (from each drawing's relationship in the part at `partPath`), read into d.chart.
  async function loadCharts(drawings, zip, partPath) {
    const want = (drawings || []).filter((d) => d.chartRel);
    if (!want.length) return;
    const rf = zip.file(partPath.replace(/([^/]+)$/, '_rels/$1.rels'));
    if (!rf) return;
    const rels = new DOMParser().parseFromString(await rf.async('string'), 'application/xml');
    for (const d of want) {
      const r = [...rels.getElementsByTagName('Relationship')].find((x) => x.getAttribute('Id') === d.chartRel);
      if (!r) continue;
      const parts = partPath.split('/').slice(0, -1);
      for (const seg of (r.getAttribute('Target') || '').replace(/^\//, '').split('/')) { if (seg === '..') parts.pop(); else if (seg && seg !== '.') parts.push(seg); }
      const f = zip.file(parts.join('/'));
      try { if (f) d.chart = readChart(await f.async('string')); } catch { d.chart = null; }
    }
  }
  const SVGNS = 'http://www.w3.org/2000/svg';
  function svgEl(name, attrs, text) {
    const el = document.createElementNS(SVGNS, name);
    for (const [k, v] of Object.entries(attrs || {})) if (v != null) el.setAttribute(k, v);
    if (text != null) el.textContent = text;
    return el;
  }
  const ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
  // Word's automatic colours: the six accents, then the same darker and lighter.
  function autoColour(i) {
    const hex = theme[ACCENTS[i % 6]] || OFFICE[ACCENTS[i % 6]];
    const round = Math.floor(i / 6);
    if (!round) return `#${hex}`;
    const el = document.createElementNS(A, 'a:srgbClr');
    el.setAttribute('val', hex);
    const m = document.createElementNS(A, round % 2 ? 'a:shade' : 'a:tint');
    m.setAttribute('val', String(round % 2 ? 60000 : 80000));
    el.append(m);
    return colourEl(el) || `#${hex}`;
  }
  const solid = (c, i) => (typeof c === 'string' && c !== 'none' ? c : c && c.stops ? c.stops[0].colour : autoColour(i));
  function chartSvg(d) {
    const c = d.chart, w = d.w, h = d.h;
    const svg = svgEl('svg', { width: w, height: h, viewBox: `0 0 ${w} ${h}`, class: 'dd-chart' });
    if (c.font) svg.style.fontFamily = `"${c.font}"`;
    if (c.bg && c.bg !== 'none') svg.append(svgEl('rect', { x: 0, y: 0, width: w, height: h, fill: solid(c.bg, 0) }));
    const pt = (n) => n * 4 / 3;
    const text = (x, y, s, style, anchor = 'middle') => svgEl('text', { x, y, 'text-anchor': anchor, 'dominant-baseline': 'central', 'font-size': pt(style.size), fill: style.colour, 'font-weight': style.bold ? 'bold' : null }, s);
    let box = { x: 8, y: 8, w: w - 16, h: h - 16 };
    if (c.title) { svg.append(text(w / 2, box.y + pt(c.title.style.size) * 0.7, c.title.text, c.title.style)); const th = pt(c.title.style.size) * 1.6; box.y += th; box.h -= th; }
    const pie = c.type === 'pie' || c.type === 'doughnut';
    const s0 = c.series[0];
    const entries = pie || (c.vary && c.series.length === 1)
      ? s0.vals.map((_, i) => ({ name: s0.cats[i] || String(i + 1), colour: solid((s0.points[i] || {}).fill, i) }))
      : c.series.map((s, i) => ({ name: s.name || `Series ${i + 1}`, colour: solid(c.type === 'line' ? s.line || s.fill : s.fill, i), line: c.type === 'line' }));
    if (c.legend && entries.length) {
      const ls = c.legend.text, fs = pt(ls.size), sq = fs * 0.45;
      const widths = entries.map((e) => sq + 6 + e.name.length * fs * 0.55 + 18);
      if (c.legend.pos === 't' || c.legend.pos === 'b') {
        const total = widths.reduce((a, b) => a + b, 0);
        let x = box.x + Math.max(0, (box.w - total) / 2);
        const y = c.legend.pos === 't' ? box.y + fs * 0.8 : box.y + box.h - fs * 0.8;
        entries.forEach((e, i) => {
          svg.append(svgEl('rect', { x, y: y - sq / 2, width: sq, height: sq, fill: e.colour }));
          svg.append(text(x + sq + 5, y, e.name, ls, 'start'));
          x += widths[i];
        });
        if (c.legend.pos === 't') box.y += fs * 2;
        box.h -= fs * 2;
      } else {
        const lw = Math.max(...widths);
        const x0 = c.legend.pos === 'l' ? box.x : box.x + box.w - lw;
        let y = box.y + box.h / 2 - (entries.length * fs * 1.5) / 2 + fs * 0.75;
        for (const e of entries) {
          svg.append(svgEl('rect', { x: x0, y: y - sq / 2, width: sq, height: sq, fill: e.colour }));
          svg.append(text(x0 + sq + 5, y, e.name, ls, 'start'));
          y += fs * 1.5;
        }
        if (c.legend.pos === 'l') box.x += lw;
        box.w -= lw;
      }
    }
    if (pie) {
      const total = s0.vals.reduce((a, b) => a + Math.max(0, b), 0) || 1;
      const cx = box.x + box.w / 2, cy = box.y + box.h / 2, r = Math.min(box.w, box.h) / 2 * 0.84, ri = r * c.hole;
      let ang = c.start;
      const at = (a, rad) => [cx + rad * Math.sin(a * Math.PI / 180), cy - rad * Math.cos(a * Math.PI / 180)];
      s0.vals.forEach((v, i) => {
        const sweep = Math.max(0, v) / total * 360;
        if (!sweep) return;
        const p = s0.points[i] || {};
        const a1 = ang, a2 = ang + Math.min(sweep, 359.99), big = sweep > 180 ? 1 : 0;
        const [x1, y1] = at(a1, r), [x2, y2] = at(a2, r);
        let path = `M${x1},${y1} A${r},${r} 0 ${big} 1 ${x2},${y2}`;
        if (ri) { const [x3, y3] = at(a2, ri), [x4, y4] = at(a1, ri); path += ` L${x3},${y3} A${ri},${ri} 0 ${big} 0 ${x4},${y4} Z`; } else path += ` L${cx},${cy} Z`;
        const line = p.line && p.line !== 'none' ? solid(p.line, i) : s0.line && s0.line !== 'none' ? solid(s0.line, i) : null;
        svg.append(svgEl('path', { d: path, fill: solid(p.fill || s0.fill, i), stroke: line, 'stroke-width': line ? p.lineW || s0.lineW || 1 : null }));
        const l = s0.labels;
        if (l && (l.pct || l.val || l.cat)) {
          const [lx, ly] = at(a1 + sweep / 2, ri ? (r + ri) / 2 : r * 0.65);
          const parts = [l.cat ? s0.cats[i] : null, l.val ? String(v) : null, l.pct ? `${Math.round(v / total * 100)}%` : null].filter(Boolean);
          svg.append(text(lx, ly, parts.join(', '), l.text));
        }
        ang += sweep;
      });
      return svg;
    }
    // Bars, lines and areas: a value axis with gridlines and the categories along the bottom (or the side).
    const horizontal = c.type === 'bar' && c.barDir === 'bar';
    const stacked = /stacked/i.test(c.grouping), pct100 = c.grouping === 'percentStacked';
    const n = Math.max(...c.series.map((s) => s.vals.length));
    const cats = (c.series.find((s) => s.cats.some(Boolean)) || s0).cats;
    const sums = Array.from({ length: n }, (_, i) => c.series.reduce((a, s) => a + (s.vals[i] || 0), 0));
    let max = stacked ? Math.max(...sums, 0) : Math.max(...c.series.flatMap((s) => s.vals), 0);
    let min = stacked ? 0 : Math.min(0, ...c.series.flatMap((s) => s.vals));
    if (pct100) { max = 1; min = 0; }
    const raw = (max - min) / 5 || 1, mag = 10 ** Math.floor(Math.log10(raw)), step = [1, 2, 2.5, 5, 10].map((m) => m * mag).find((m) => m >= raw);
    max = Math.ceil(max / step) * step; min = Math.floor(min / step) * step;
    const fs = pt(c.base.size);
    const label = (v) => (pct100 ? `${Math.round(v * 100)}%` : Math.abs(v) >= 1000 ? v.toLocaleString() : String(+v.toFixed(2)));
    const axisW = Math.max(...[max, min].map((v) => label(v).length)) * fs * 0.6 + 6;
    const plot = horizontal
      ? { x: box.x + Math.max(...cats.map((s) => String(s).length), 1) * fs * 0.55 + 8, y: box.y, w: 0, h: box.h - fs * 1.6 }
      : { x: box.x + axisW, y: box.y + fs / 2, w: 0, h: box.h - fs * 2.2 };
    plot.w = box.x + box.w - plot.x;
    const grid = '#d9d9d9';
    const valPos = (v) => (horizontal ? plot.x + (v - min) / (max - min) * plot.w : plot.y + plot.h - (v - min) / (max - min) * plot.h);
    for (let v = min; v <= max + step / 2; v += step) {
      const p = valPos(v);
      if (horizontal) { svg.append(svgEl('line', { x1: p, y1: plot.y, x2: p, y2: plot.y + plot.h, stroke: grid })); svg.append(text(p, plot.y + plot.h + fs * 0.8, label(v), c.base)); }
      else { svg.append(svgEl('line', { x1: plot.x, y1: p, x2: plot.x + plot.w, y2: p, stroke: grid })); svg.append(text(plot.x - 4, p, label(v), c.base, 'end')); }
    }
    const band = (horizontal ? plot.h : plot.w) / (n || 1);
    for (let i = 0; i < n; i++) {
      const mid = (horizontal ? plot.y : plot.x) + band * (i + 0.5);
      if (horizontal) svg.append(text(plot.x - 4, plot.y + plot.h - (mid - plot.y), cats[i] || '', c.base, 'end'));
      else svg.append(text(mid, plot.y + plot.h + fs * 0.8, cats[i] || '', c.base));
    }
    if (c.type === 'bar') {
      const groups = stacked ? 1 : c.series.length;
      const inner = band / (groups + c.gap), offset = inner * c.gap / 2;
      const base = valPos(Math.max(min, 0));
      const tops = new Array(n).fill(0);
      c.series.forEach((s, k) => s.vals.forEach((v0, i) => {
        const v = pct100 ? (sums[i] ? v0 / sums[i] : 0) : v0;
        const from = stacked ? tops[i] : 0, to = from + v;
        if (stacked) tops[i] = to;
        const a = valPos(from), b = valPos(to);
        const slot = (horizontal ? plot.y + plot.h - band * (i + 1) : plot.x + band * i) + offset + (stacked ? 0 : inner * k);
        const p = s.points[i] || {};
        const fill = solid(p.fill || s.fill, c.vary && c.series.length === 1 ? i : k);
        svg.append(horizontal
          ? svgEl('rect', { x: Math.min(a, b), y: slot, width: Math.abs(b - a), height: inner, fill })
          : svgEl('rect', { x: slot, y: Math.min(a, b), width: inner, height: Math.abs(b - a), fill }));
        if (s.labels && s.labels.val) svg.append(horizontal ? text(Math.max(a, b) + 4, slot + inner / 2, label(v0), s.labels.text, 'start') : text(slot + inner / 2, Math.min(a, b) - fs * 0.6, label(v0), s.labels.text));
        void base;
      }));
      svg.append(svgEl('line', horizontal ? { x1: valPos(Math.max(min, 0)), y1: plot.y, x2: valPos(Math.max(min, 0)), y2: plot.y + plot.h, stroke: '#bfbfbf' } : { x1: plot.x, y1: valPos(Math.max(min, 0)), x2: plot.x + plot.w, y2: valPos(Math.max(min, 0)), stroke: '#bfbfbf' }));
      return svg;
    }
    const tops = new Array(n).fill(0);
    c.series.forEach((s, k) => {
      const pts = s.vals.map((v0, i) => {
        const v = (pct100 ? (sums[i] ? v0 / sums[i] : 0) : v0) + (stacked ? tops[i] : 0);
        if (stacked) tops[i] = v;
        return [plot.x + band * (i + 0.5), valPos(v)];
      });
      const colour = solid(c.type === 'line' ? s.line || s.fill : s.fill, k);
      if (c.type === 'area') svg.append(svgEl('path', { d: `M${pts[0][0]},${valPos(Math.max(min, 0))} ${pts.map(([x, y]) => `L${x},${y}`).join(' ')} L${pts[pts.length - 1][0]},${valPos(Math.max(min, 0))} Z`, fill: colour, 'fill-opacity': 0.85 }));
      else svg.append(svgEl('polyline', { points: pts.map((p) => p.join(',')).join(' '), fill: 'none', stroke: colour, 'stroke-width': s.lineW || 2.25, 'stroke-linejoin': 'round' }));
    });
    return svg;
  }
  // The chart's box on the page: an inline chart replaces docx-preview's empty box of the same size.
  function chartElement(d) {
    const box = document.createElement('span');
    box.className = 'dd-shape dd-chart-box';
    box.contentEditable = 'false';
    box.dataset.ddShape = d.id || '';
    Object.assign(box.style, { width: `${d.w}px`, height: `${d.h}px` });
    box.append(chartSvg(d));
    return box;
  }

  // ---------------------------------------------------------------- placing what floats

  // pageOf(el) -> { container, top }: the positioned element the page is drawn in and the page's top inside it.
  function place(root, info, pageOf) {
    if (!info || !info.drawings) return;
    const ps = [...root.querySelectorAll('section.docx > article p')];
    mapPictures(root, info);
    const items = info.drawings.map((d) => [d, d.el]);
    // Header and footer shapes (every page's copy in View; Edit copies the first page's, see layoutPages).
    for (const el of root.querySelectorAll('.dd-shape[data-dd-hf]')) {
      const [k, j] = el.dataset.ddHf.split(':').map(Number);
      const d = info.hf && info.hf[k] && info.hf[k].drawings[j];
      if (d) items.push([d, el]);
    }
    for (const [d, el] of items) {
      if (!el || !el.isConnected || !d.anchor) continue;
      const p = el.closest('p') || ps[d.pi];
      if (!p) continue;
      el.classList.add('dd-float');
      el.classList.toggle('dd-behind', !!d.behind);
      Object.assign(el.style, { position: '', left: '', top: '', float: '', margin: '', display: '', zIndex: '' });
      if (d.wrap === 'wrapTopAndBottom') {
        Object.assign(el.style, { display: 'block', width: `${d.w}px`, height: `${d.h}px` });
        continue;
      }
      const { container, top: pageTop, pageH: givenH } = pageOf(p);
      if (!container) continue;
      const cr = container.getBoundingClientRect();
      const scale = cr.width / (container.offsetWidth || cr.width) || 1;
      const cs = getComputedStyle(container);
      const pageW = container.offsetWidth;
      const pageH = givenH || parseFloat(cs.minHeight) || container.offsetHeight;
      const padL = parseFloat(cs.paddingLeft) || 0, padR = parseFloat(cs.paddingRight) || 0, padT = parseFloat(cs.paddingTop) || 0, padB = parseFloat(cs.paddingBottom) || 0;
      const pr = p.getBoundingClientRect();
      const paraTop = (pr.top - cr.top) / scale;
      // Horizontal: the box it is measured from, then aligned in it or offset from its start.
      const hRef = { page: [0, pageW], margin: [padL, pageW - padL - padR], column: [padL, pageW - padL - padR], character: [padL, pageW - padL - padR], leftMargin: [0, padL], rightMargin: [pageW - padR, padR], insideMargin: [0, padL], outsideMargin: [pageW - padR, padR] }[d.ph.rel] || [padL, pageW - padL - padR];
      let x = hRef[0] + d.ph.off;
      if (d.ph.align === 'center') x = hRef[0] + (hRef[1] - d.w) / 2;
      else if (d.ph.align === 'right' || d.ph.align === 'outside') x = hRef[0] + hRef[1] - d.w;
      else if (d.ph.align === 'left' || d.ph.align === 'inside') x = hRef[0];
      const vRef = { page: [pageTop, pageH], margin: [pageTop + padT, pageH - padT - padB], topMargin: [pageTop, padT], bottomMargin: [pageTop + pageH - padB, padB], paragraph: [paraTop, pr.height / scale], line: [paraTop, pr.height / scale] }[d.pv.rel] || [paraTop, pr.height / scale];
      let y = vRef[0] + d.pv.off;
      if (d.pv.align === 'center') y = vRef[0] + (vRef[1] - d.h) / 2;
      else if (d.pv.align === 'bottom') y = vRef[0] + vRef[1] - d.h;
      else if (d.pv.align === 'top') y = vRef[0];
      if (d.wrap === 'wrapSquare' || d.wrap === 'wrapTight' || d.wrap === 'wrapThrough') {
        // Text wraps around it: a float on the side it is on, at its place across the page.
        const left = x + d.w / 2 < pageW / 2;
        Object.assign(el.style, { float: left ? 'left' : 'right', width: `${d.w}px`, height: `${d.h}px`, display: 'block' });
        const er = el.getBoundingClientRect();
        const now = (er.left - cr.left) / scale;
        if (left) el.style.marginLeft = `${Math.max(0, x - now)}px`; else el.style.marginRight = `${Math.max(0, (now + d.w) - (x + d.w))}px`;
        el.style.marginTop = `${Math.max(0, y - paraTop)}px`;
        continue;
      }
      // In front of or behind the text: exactly where Word puts it on the page.
      Object.assign(el.style, { position: 'absolute', display: 'block', width: `${d.w}px`, height: `${d.h}px`, zIndex: d.behind || el.dataset.ddHf ? '-1' : '3' });
      const op = el.offsetParent || container;
      const or = op.getBoundingClientRect();
      const dx = (or.left - cr.left) / scale + (op === container ? 0 : op.clientLeft);
      const dy = (or.top - cr.top) / scale + (op === container ? 0 : op.clientTop);
      el.style.left = `${x - dx}px`;
      el.style.top = `${y - dy}px`;
    }
  }

  return { readDrawings, loadPictures, dropShapeFallbacks, prepareCopy, spacingCss, runSpacingCss, viewBytes, viewCopy, headerSheet, pageHeaders, fontFallbackCss, layoutTabs, drawShapes, place, shapeSvg, EMU, editHeaders, tabKeyer, pageFieldRuns, pageLabel, plainTocLinks, tableStyleOrder };
})();
