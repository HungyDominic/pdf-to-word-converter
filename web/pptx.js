/* Reads a PowerPoint (.pptx) file inside the browser and turns each slide into a "page" the converter understands:
   text laid out in lines (items), pictures (images), table lines (rules), and the slide's shapes in PowerPoint's own
   reading order (shapes). It also gives a stand-in for the PDF reader's page drawing, so slides show on screen. */
(() => {
const EMU = 12700; // EMUs per point
const NS = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
};
const kids = (el, name) => el ? [...el.children].filter(c => c.localName === name) : [];
const kid = (el, name) => el ? [...el.children].find(c => c.localName === name) || null : null;
const path = (el, ...names) => { for (const n of names) { el = kid(el, n); if (!el) return null; } return el; };
const desc = (el, name) => el ? [...el.getElementsByTagNameNS('*', name)] : [];
const num = (v, d = 0) => v === null || v === undefined || v === '' ? d : +v;
const rid = el => el && (el.getAttributeNS(NS.r, 'embed') || el.getAttributeNS(NS.r, 'id') || el.getAttribute('r:embed') || el.getAttribute('r:id'));

function joinPath(base, rel){
  if (rel.startsWith('/')) return rel.slice(1);
  const parts = base.split('/'); parts.pop();
  for (const p of rel.split('/')) { if (p === '..') parts.pop(); else if (p !== '.') parts.push(p); }
  return parts.join('/');
}

/* ---------- colours ---------- */
const hex2rgb = h => [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
const rgb2hex = c => c.map(v => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('');
function rgb2hsl([r, g, b]){ r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2; let h = 0, s = 0;
  if (mx !== mn) { const d = mx - mn; s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
    h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; } return [h, s, l]; }
function hsl2rgb([h, s, l]){ if (!s) return [l * 255, l * 255, l * 255];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q, f = t => { t = (t + 1) % 1; return t < 1/6 ? p + (q - p) * 6 * t : t < 1/2 ? q : t < 2/3 ? p + (q - p) * (2/3 - t) * 6 : p; };
  return [f(h + 1/3) * 255, f(h) * 255, f(h - 1/3) * 255]; }
const PRESET = {black: '000000', white: 'FFFFFF', red: 'FF0000', blue: '0000FF', green: '008000', yellow: 'FFFF00', gray: '808080', grey: '808080'};
const lum = h => { const [r, g, b] = hex2rgb(h).map(v => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }); return 0.2126 * r + 0.7152 * g + 0.0722 * b; };

/* ---------- a small zip reader (a .pptx is a zip of XML files), using the browser's own decompression ---------- */
async function readZip(buf){
  const u8 = new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('not a zip file');
  const count = dv.getUint16(eocd + 10, true), files = new Map();
  let p = dv.getUint32(eocd + 16, true);
  const dec = new TextDecoder();
  for (let k = 0; k < count && dv.getUint32(p, true) === 0x02014b50; k++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nlen = dv.getUint16(p + 28, true),
      xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    files.set(dec.decode(u8.subarray(p + 46, p + 46 + nlen)), {method, csize, off});
    p += 46 + nlen + xlen + clen;
  }
  const bytes = async e => {
    const start = e.off + 30 + dv.getUint16(e.off + 26, true) + dv.getUint16(e.off + 28, true), raw = u8.subarray(start, start + e.csize);
    if (e.method === 0) return raw.slice();
    if (e.method !== 8) throw new Error('unsupported zip compression');
    const out = new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(out).arrayBuffer());
  };
  return {file(name){ const e = files.get(name); return e ? {async: async type => { const b = await bytes(e); return type === 'string' ? dec.decode(b) : b; }} : null; }};
}

/* ---------- the file ---------- */
async function open(buf, say = () => {}){
  const zip = await readZip(buf);
  const xmlCache = new Map();
  const xml = async p => { if (xmlCache.has(p)) return xmlCache.get(p); const f = zip.file(p); const d = f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; xmlCache.set(p, d); return d; };
  const rels = async p => { const i = p.lastIndexOf('/'); const d = await xml(p.slice(0, i) + '/_rels/' + p.slice(i + 1) + '.rels'); const o = {};
    if (d) for (const r of desc(d, 'Relationship')) o[r.getAttribute('Id')] = {target: r.getAttribute('TargetMode') === 'External' ? null : joinPath(p, r.getAttribute('Target')), type: r.getAttribute('Type') || ''};
    return o; };
  const pres = await xml('ppt/presentation.xml');
  if (!pres) throw new Error('not a PowerPoint file');
  const sz = desc(pres, 'sldSz')[0];
  const W = num(sz?.getAttribute('cx'), 9144000) / EMU, H = num(sz?.getAttribute('cy'), 6858000) / EMU;
  const presRels = await rels('ppt/presentation.xml');
  const slidePaths = desc(pres, 'sldId').map(s => presRels[rid(s)]?.target).filter(Boolean);
  const defaultText = desc(pres, 'defaultTextStyle')[0] || null;

  let title = '';
  try { const core = await xml('docProps/core.xml'); title = (core && desc(core, 'title')[0]?.textContent || '').trim(); } catch {}

  const masters = new Map(); // master path -> {doc, theme colours, fonts, clrMap}
  async function master(p){
    if (masters.has(p)) return masters.get(p);
    const d = await xml(p), mr = await rels(p);
    const themeP = Object.values(mr).find(r => /theme$/.test(r.type))?.target;
    const th = themeP ? await xml(themeP) : null;
    const scheme = {};
    const cs = th && desc(th, 'clrScheme')[0];
    if (cs) for (const c of cs.children) { const v = kid(c, 'srgbClr')?.getAttribute('val') || kid(c, 'sysClr')?.getAttribute('lastClr'); if (v) scheme[c.localName] = v.toUpperCase(); }
    const fonts = {major: th && desc(desc(th, 'majorFont')[0] || th, 'latin')[0]?.getAttribute('typeface') || 'Calibri Light',
                   minor: th && desc(desc(th, 'minorFont')[0] || th, 'latin')[0]?.getAttribute('typeface') || 'Calibri'};
    const map = {}; const cm = d && desc(d, 'clrMap')[0];
    if (cm) for (const a of cm.attributes) map[a.name] = a.value;
    const m = {doc: d, path: p, rels: mr, scheme, fonts, map}; masters.set(p, m); return m;
  }

  const pages = [], bitmaps = new Map();
  async function bitmap(p){
    if (!p) return null;
    if (bitmaps.has(p)) return bitmaps.get(p);
    const pr = (async () => { try { const f = zip.file(p); if (!f || !/\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(p)) return null;
      const type = /\.svg$/i.test(p) ? 'image/svg+xml' : /\.png$/i.test(p) ? 'image/png' : /\.gif$/i.test(p) ? 'image/gif' : /\.bmp$/i.test(p) ? 'image/bmp' : /\.webp$/i.test(p) ? 'image/webp' : 'image/jpeg';
      const blob = new Blob([await f.async('uint8array')], {type});
      if (type === 'image/svg+xml') { const u = URL.createObjectURL(blob), im = new Image(); im.src = u; await im.decode(); return im; }
      return await createImageBitmap(blob); } catch { return null; } })();
    bitmaps.set(p, pr); return pr;
  }

  for (let si = 0; si < slidePaths.length; si++) {
    say(`Reading slide ${si + 1} of ${slidePaths.length}…`);
    const sp = slidePaths[si], sd = await xml(sp), sr = await rels(sp);
    const layoutP = Object.values(sr).find(r => /slideLayout$/.test(r.type))?.target;
    const ld = layoutP ? await xml(layoutP) : null, lr = layoutP ? await rels(layoutP) : {};
    const masterP = Object.values(lr).find(r => /slideMaster$/.test(r.type))?.target;
    const M = masterP ? await master(masterP) : {doc: null, rels: {}, scheme: {}, fonts: {major: 'Calibri Light', minor: 'Calibri'}, map: {}};
    const notesP = Object.values(sr).find(r => /notesSlide$/.test(r.type))?.target;
    pages.push(await readSlide(si, sd, sr, ld, lr, M, notesP ? await xml(notesP) : null));
  }

  /* ---------- one slide ---------- */
  async function readSlide(si, sd, sr, ld, lr, M, nd){
    const ops = [], items = [], images = [], rules = {h: [], v: []}, shapes = [];
    const schemeOf = v => { const m = M.map[v] || v; return M.scheme[m] || M.scheme[v] || null; };
    const colour = el => {
      if (!el) return null;
      let c = null, node = null;
      for (const ch of el.children) {
        if (ch.localName === 'srgbClr') c = ch.getAttribute('val');
        else if (ch.localName === 'schemeClr') c = schemeOf(ch.getAttribute('val'));
        else if (ch.localName === 'sysClr') c = ch.getAttribute('lastClr') || ch.getAttribute('val') === 'window' && 'FFFFFF' || '000000';
        else if (ch.localName === 'prstClr') c = PRESET[ch.getAttribute('val')] || '000000';
        else if (ch.localName === 'scrgbClr') c = rgb2hex(['r', 'g', 'b'].map(k => num(ch.getAttribute(k)) / 100000 * 255));
        else continue;
        node = ch; break;
      }
      if (!c) return null;
      c = c.toUpperCase();
      const lm = kid(node, 'lumMod'), lo = kid(node, 'lumOff'), sh = kid(node, 'shade'), ti = kid(node, 'tint');
      if (lm || lo) { const hsl = rgb2hsl(hex2rgb(c)); hsl[2] = Math.min(1, hsl[2] * num(lm?.getAttribute('val'), 100000) / 100000 + num(lo?.getAttribute('val')) / 100000); c = rgb2hex(hsl2rgb(hsl)); }
      if (sh) c = rgb2hex(hex2rgb(c).map(v => v * num(sh.getAttribute('val'), 100000) / 100000));
      if (ti) c = rgb2hex(hex2rgb(c).map(v => v + (255 - v) * (1 - num(ti.getAttribute('val'), 100000) / 100000)));
      return c;
    };
    const fillOf = (spPr, style) => {
      if (!spPr) return undefined;
      if (kid(spPr, 'noFill')) return null;
      const sf = kid(spPr, 'solidFill'); if (sf) return colour(sf);
      const gf = kid(spPr, 'gradFill'); if (gf) { const gs = desc(gf, 'gs')[0]; return gs ? colour(gs) : null; }
      const fr = style && kid(style, 'fillRef'); if (fr && num(fr.getAttribute('idx')) > 0) return colour(fr);
      return undefined;
    };

    /* background: slide, then layout, then master */
    let bg = 'FFFFFF', bgImg = null;
    for (const [d, rl] of [[sd, sr], [ld, lr], [M.doc, M.rels]]) {
      const b = d && path(d.documentElement, 'cSld', 'bg'); if (!b) continue;
      const pr = kid(b, 'bgPr'), ref = kid(b, 'bgRef');
      if (pr) { const bl = kid(pr, 'blipFill'); if (bl) { bgImg = rl[rid(kid(bl, 'blip'))]?.target; } const f = fillOf(pr); if (f) bg = f; }
      else if (ref) { const f = colour(ref); if (f) bg = f; }
      break;
    }
    ops.push({t: 'rect', x: 0, y: 0, w: W, h: H, fill: bg});
    if (bgImg) ops.push({t: 'img', x: 0, y: 0, w: W, h: H, src: bgImg});

    /* placeholders on the layout and master, to inherit position and text style */
    const phOf = sp => { const ph = desc(kid(sp, 'nvSpPr') || kid(sp, 'nvPicPr') || kid(sp, 'nvGraphicFramePr') || sp, 'ph')[0]; return ph ? {type: ph.getAttribute('type') || 'body', idx: ph.getAttribute('idx')} : null; };
    const findPh = (d, ph) => {
      if (!d || !ph) return null;
      const all = desc(d, 'sp').concat(desc(d, 'pic')).map(s => ({s, p: phOf(s)})).filter(o => o.p);
      const norm = t => t === 'ctrTitle' ? 'title' : t === 'subTitle' || t === 'obj' ? 'body' : t;
      return (ph.idx !== null && all.find(o => o.p.idx === ph.idx && (ph.type === 'body' || o.p.type === ph.type || norm(o.p.type) === norm(ph.type))))?.s
        || all.find(o => o.p.type === ph.type)?.s || all.find(o => norm(o.p.type) === norm(ph.type))?.s || null;
    };
    const xfrmOf = el => { const x = el && (path(el, 'spPr', 'xfrm') || kid(el, 'xfrm')); if (!x) return null;
      const off = kid(x, 'off'), ext = kid(x, 'ext'); if (!off || !ext) return null;
      return {x: num(off.getAttribute('x')) / EMU, y: num(off.getAttribute('y')) / EMU, w: num(ext.getAttribute('cx')) / EMU, h: num(ext.getAttribute('cy')) / EMU, rot: num(x.getAttribute('rot')) / 60000}; };

    const txStyles = M.doc && desc(M.doc, 'txStyles')[0];
    const lvlProps = (lst, lvl) => lst ? kid(lst, `lvl${lvl + 1}pPr`) : null;
    // the chain of level settings for a paragraph, weakest first
    function chainFor(phInfo, shapeEls, lvl){
      const out = [];
      const base = !phInfo ? (defaultText || kid(txStyles, 'otherStyle'))
        : phInfo.type === 'title' || phInfo.type === 'ctrTitle' ? kid(txStyles, 'titleStyle') : ['body', 'subTitle', 'obj'].includes(phInfo.type) ? kid(txStyles, 'bodyStyle') : kid(txStyles, 'otherStyle');
      if (base) out.push(lvlProps(base, lvl));
      for (const el of shapeEls) { const ls = el && path(el, 'txBody', 'lstStyle'); if (ls) out.push(lvlProps(ls, lvl)); }
      return out.filter(Boolean);
    }

    const measure = document.createElement('canvas').getContext('2d');
    const fontFor = (face, size, bold, ital) => `${ital ? 'italic ' : ''}${bold ? 'bold ' : ''}${size}px "${face}", Calibri, Carlito, Arial, sans-serif`;
    const faceOf = (f, fonts) => !f ? fonts.minor : f === '+mj-lt' ? fonts.major : f === '+mn-lt' ? fonts.minor : f;

    /* text body → paragraphs laid out in a box */
    function layoutText(txBody, box, phInfo, shapeEls, defColour, isTitle, cellMode){
      const bp = kid(txBody, 'bodyPr');
      const bps = [bp, ...shapeEls.map(e => e && path(e, 'txBody', 'bodyPr'))].filter(Boolean);
      const bAttr = (k, d) => { for (const b of bps) if (b.hasAttribute(k)) return b.getAttribute(k); return d; };
      const ins = cellMode || {l: num(bAttr('lIns', 91440)) / EMU, r: num(bAttr('rIns', 91440)) / EMU, t: num(bAttr('tIns', 45720)) / EMU, b: num(bAttr('bIns', 45720)) / EMU};
      const anchor = cellMode ? cellMode.anchor : bAttr('anchor', isTitle ? 'ctr' : 't');
      const noWrap = bAttr('wrap', 'square') === 'none';
      const fit = bp && kid(bp, 'normAutofit'), scale = fit ? num(fit.getAttribute('fontScale'), 100000) / 100000 : 1;
      const lnRed = fit ? num(fit.getAttribute('lnSpcReduction')) / 100000 : 0;
      const innerW = Math.max(10, box.w - ins.l - ins.r);
      const paras = [], autoCount = {};
      let y = 0;
      for (const p of kids(txBody, 'p')) {
        const pPr = kid(p, 'pPr'), lvl = num(pPr?.getAttribute('lvl'));
        const chain = [...chainFor(phInfo, shapeEls, lvl), pPr].filter(Boolean);
        const get = (k, d) => { let v = d; for (const c of chain) if (c.hasAttribute(k)) v = c.getAttribute(k); return v; };
        const getKid = names => { let v = null; for (const c of chain) for (const ch of c.children) if (names.includes(ch.localName)) v = ch; return v; };
        const defR = (() => { const o = {}; for (const c of chain) { const d = kid(c, 'defRPr'); if (d) o.list = [...(o.list || []), d]; } return o.list || []; })();
        const bu = getKid(['buNone', 'buChar', 'buAutoNum', 'buBlip']);
        const buFont = getKid(['buFont'])?.getAttribute('typeface') || '';
        const marL = num(get('marL', 0)) / EMU, indent = num(get('indent', 0)) / EMU, algn = get('algn', 'l');
        const spc = (name, size) => { const el = getKid([name]); if (!el) return 0; const pts = kid(el, 'spcPts'), pct = kid(el, 'spcPct');
          return pts ? num(pts.getAttribute('val')) / 100 : pct ? num(pct.getAttribute('val')) / 100000 * size : 0; };
        const lnEl = getKid(['lnSpc']), lnPct = lnEl && kid(lnEl, 'spcPct') ? num(kid(lnEl, 'spcPct').getAttribute('val'), 100000) / 100000 : 1;
        const lnPts = lnEl && kid(lnEl, 'spcPts') ? num(kid(lnEl, 'spcPts').getAttribute('val')) / 100 : 0;
        // runs
        const runs = [];
        const rProps = rPr => {
          const all = [...defR, rPr].filter(Boolean);
          const at = (k, d) => { let v = d; for (const r of all) if (r.hasAttribute(k)) v = r.getAttribute(k); return v; };
          let col = null; for (const r of all) { const sf = kid(r, 'solidFill'); if (sf) col = colour(sf) || col; }
          let face = null; for (const r of all) { const l = kid(r, 'latin'); if (l) face = l.getAttribute('typeface'); }
          return {size: num(at('sz', cellMode ? 1800 : 1800)) / 100 * scale, bold: at('b', '0') === '1' || at('b') === 'true', ital: at('i', '0') === '1',
            base: num(at('baseline', 0)) / 1000, colour: col || defColour, face: faceOf(face, isTitle && !face ? {minor: M.fonts.major} : M.fonts),
            cap: at('cap', 'none'), link: !!kid(rPr, 'hlinkClick')};
        };
        for (const ch of p.children) {
          if (ch.localName === 'r' || ch.localName === 'fld') { const t = kid(ch, 't')?.textContent || ''; if (t) { const pr = rProps(kid(ch, 'rPr')); runs.push({t: pr.cap === 'all' ? t.toUpperCase() : t, ...pr}); } }
          else if (ch.localName === 'br') runs.push({t: '\n', ...rProps(kid(ch, 'rPr'))});
        }
        const endSize = num((kid(p, 'endParaRPr') || defR[defR.length - 1])?.getAttribute('sz'), 1800) / 100 * scale;
        const text = runs.map(r => r.t).join('');
        const size0 = runs.length ? Math.max(...runs.filter(r => r.t.trim()).map(r => r.size).concat([runs[0].size])) : endSize;
        // bullet
        let bullet = null;
        if (text.trim() && bu && bu.localName !== 'buNone' && !cellMode) {
          if (bu.localName === 'buAutoNum') { const type = bu.getAttribute('type') || 'arabicPeriod', start = num(bu.getAttribute('startAt'), 1), key = lvl + type;
            for (const k of Object.keys(autoCount)) if (+k[0] > lvl) delete autoCount[k];
            autoCount[key] = (autoCount[key] ?? start - 1) + 1; bullet = {type: 'auto', scheme: type, start, n: autoCount[key]}; }
          else { let ch = bu.getAttribute('char') || '•'; if (/wingdings|symbol/i.test(buFont) || /[-]/.test(ch)) ch = ch === '§' || ch === '' ? '▪' : ch === 'Ø' || ch === '' ? '➢' : ch === 'ü' || ch === '' ? '✓' : '•';
            bullet = {type: 'char', ch}; }
        } else if (!bullet) for (const k of Object.keys(autoCount)) if (+k[0] >= lvl) delete autoCount[k];
        const lineH = s => lnPts || s * 1.2 * Math.max(0.5, lnPct - lnRed);
        y += paras.length ? spc('spcBef', size0) : 0;
        // wrap into lines of pieces
        const avail = Math.max(10, innerW - marL), lines = [];
        let line = {pieces: [], w: 0, size: 0};
        const push = () => { lines.push(line); line = {pieces: [], w: 0, size: 0}; };
        for (const r of runs) {
          if (r.t === '\n') { if (!line.size) line.size = r.size; push(); continue; }
          measure.font = fontFor(r.face, r.size, r.bold, r.ital);
          for (const tok of r.t.split(/(\s+)/)) {
            if (!tok) continue;
            const w = measure.measureText(tok).width;
            const firstLine = !lines.length, room = avail - (firstLine && !(bu && bu.localName !== 'buNone' && text.trim() && !cellMode) ? indent : 0);
            if (!noWrap && line.w + w > room && line.pieces.length && /\S/.test(tok)) push();
            if (!line.pieces.length && !/\S/.test(tok)) continue;
            const last = line.pieces[line.pieces.length - 1];
            if (last && last.r === r) { last.t += tok; last.w += w; } else line.pieces.push({r, t: tok, x: line.w, w});
            line.w += w; line.size = Math.max(line.size, r.size);
          }
        }
        if (line.pieces.length || !lines.length) { if (!line.size) line.size = endSize; push(); }
        const laid = [];
        lines.forEach((ln, li) => {
          const s = ln.size || endSize, lh = lineH(s);
          const hang = li === 0 && !bullet ? indent : 0; // with a bullet, the bullet hangs in the indent and the text starts at the margin
          const startX = marL + hang;
          const room = avail - hang;
          const w = ln.pieces.reduce((m, pc) => Math.max(m, pc.x + pc.w), 0);
          const shift = algn === 'ctr' ? (room - w) / 2 : algn === 'r' ? room - w : 0;
          laid.push({y: y + s * 0.95, size: s, x: startX + Math.max(0, shift), pieces: ln.pieces});
          y += lh;
        });
        y += spc('spcAft', size0);
        paras.push({text, runs, lvl, bullet, lines: laid, marL, indent, size: size0, buX: marL + indent});
      }
      const totalH = y;
      const innerH = box.h - ins.t - ins.b;
      const dy = box.y + ins.t + (anchor === 'ctr' ? (innerH - totalH) / 2 : anchor === 'b' ? innerH - totalH : 0);
      const dx = box.x + ins.l;
      // place on the slide
      for (const p of paras) {
        p.box = null;
        p.lines.forEach((ln, li) => {
          const base = dy + ln.y;
          if (li === 0 && p.bullet) {
            const s = p.runs.find(r => r.t.trim())?.size || ln.size;
            const mk = p.bullet.type === 'char' ? p.bullet.ch : autoMarker(p.bullet.scheme, p.bullet.n);
            const r0 = p.runs.find(r => r.t.trim()) || {};
            measure.font = fontFor(r0.face || M.fonts.minor, s, false, false);
            const mw = measure.measureText(mk).width;
            const mx = dx + Math.max(0, p.buX);
            ops.push({t: 'text', str: mk, x: mx, base, size: s, bold: false, face: r0.face || M.fonts.minor, colour: r0.colour || defColour});
            items.push({str: mk, x: mx, base, y: base - s * 0.88, w: mw, h: s * 1.12, size: s, bold: false, ang: 0, ox: mx, oy: base});
          }
          for (const pc of ln.pieces) {
            const r = pc.r, raise = r.base ? -r.base / 100 * r.size : 0, sz = r.base ? r.size * 0.66 : r.size;
            const x = dx + ln.x + pc.x, b = base + raise;
            ops.push({t: 'text', str: pc.t, x, base: b, size: sz, bold: r.bold, ital: r.ital, face: r.face, colour: r.colour, link: r.link, w: pc.w});
            if (/\S/.test(pc.t)) {
              const lead = pc.t.match(/^\s*/)[0].length ? measureLead(pc, r) : 0;
              items.push({str: pc.t.trim(), x: x + lead, base: b, y: b - sz * 0.88, w: pc.w - lead, h: sz * 1.12, size: sz, bold: r.bold, ang: 0, ox: x, oy: b});
            }
            const bx = {x, y: b - sz, w: pc.w, h: sz * 1.25};
            p.box = p.box ? uni(p.box, bx) : bx;
          }
          if (li === 0 && p.bullet && p.box) p.box = uni(p.box, {x: dx + p.buX, y: p.box.y, w: 1, h: p.box.h});
        });
      }
      return {paras, height: totalH + ins.t + ins.b};
    }
    const measureLead = (pc, r) => { measure.font = fontFor(r.face, r.size, r.bold, r.ital); return measure.measureText(pc.t.match(/^\s*/)[0]).width; };
    const uni = (a, b) => { const x = Math.min(a.x, b.x), y = Math.min(a.y, b.y); return {x, y, w: Math.max(a.x + a.w, b.x + b.w) - x, h: Math.max(a.y + a.h, b.y + b.h) - y}; };

    const altOf = nv => { const c = kid(nv, 'cNvPr'); if (!c) return {alt: '', name: '', deco: false, hidden: false};
      const deco = desc(c, 'decorative').some(d => d.getAttribute('val') === '1' || d.getAttribute('val') === 'true');
      let alt = (c.getAttribute('descr') || c.getAttribute('title') || '').trim();
      if (/^[^\s\\/]*\.(png|jpe?g|gif|bmp|emf|wmf|tiff?|svg|webp)$/i.test(alt) || /^[A-Z]:\\|^\//.test(alt)) alt = ''; // a file name is not alt text
      return {alt, name: c.getAttribute('name') || '', deco, hidden: c.getAttribute('hidden') === '1'}; };

    /* walk the shape tree in order: this is the reading order PowerPoint gives screen readers */
    async function walk(tree, tf){
      for (const el of tree.children) {
        const ln = el.localName;
        if (ln === 'grpSp') {
          const x = path(el, 'grpSpPr', 'xfrm');
          let t2 = tf;
          if (x) { const g = k => { const e = kid(x, k); return e ? [num(e.getAttribute('x') ?? e.getAttribute('cx')), num(e.getAttribute('y') ?? e.getAttribute('cy'))] : null; };
            const off = g('off'), ext = g('ext'), co = g('chOff'), ce = g('chExt');
            if (off && ext && co && ce) { const sx = ce[0] ? ext[0] / ce[0] : 1, sy = ce[1] ? ext[1] / ce[1] : 1;
              t2 = b => tf({x: (off[0] + (b.x * EMU - co[0]) * sx) / EMU, y: (off[1] + (b.y * EMU - co[1]) * sy) / EMU, w: b.w * sx, h: b.h * sy, rot: b.rot}); } }
          await walk(el, t2);
        } else if (ln === 'sp' || ln === 'cxnSp') await shape(el, tf);
        else if (ln === 'pic') await picture(el, tf);
        else if (ln === 'graphicFrame') await frame(el, tf);
        else if (ln === 'AlternateContent') { const ch = kid(el, 'Choice') || kid(el, 'Fallback'); if (ch) await walk(ch, tf); }
      }
    }
    const geomOf = (el, ph) => { let g = xfrmOf(el); const lp = findPh(ld, ph), mp = findPh(M.doc, ph);
      if (!g && ph) g = xfrmOf(lp) || xfrmOf(mp); return {g, lp, mp}; };

    async function shape(el, tf){
      const ph = phOf(el);
      if (ph && ['sldNum', 'dt', 'ftr', 'hdr'].includes(ph.type) && !desc(el, 't').some(t => t.textContent.trim())) return;
      const {g, lp, mp} = geomOf(el, ph); if (!g) return;
      const box = tf(g), info = altOf(kid(el, 'nvSpPr')), spPr = kid(el, 'spPr'), style = kid(el, 'style');
      if (info.hidden) return;
      // picture fill inside a shape: treat as a picture
      const bf = kid(spPr, 'blipFill');
      let fill = fillOf(spPr, style); if (fill === undefined) fill = fillOf(kid(lp, 'spPr')) ?? fillOf(kid(mp, 'spPr')) ?? null;
      const geom = kid(spPr, 'prstGeom')?.getAttribute('prst') || 'rect';
      const lnEl = kid(spPr, 'ln'); let stroke = null;
      if (lnEl && !kid(lnEl, 'noFill')) stroke = colour(kid(lnEl, 'solidFill')) || null;
      if (!lnEl && style && num(kid(style, 'lnRef')?.getAttribute('idx')) > 0) stroke = colour(kid(style, 'lnRef'));
      if (el.localName === 'cxnSp' || geom === 'line') { ops.push({t: 'line', x: box.x, y: box.y, w: box.w, h: box.h, stroke: stroke || '808080'}); return; }
      if (fill || stroke) ops.push({t: 'shape', geom, ...box, fill, stroke});
      if (bf) { const src = (await rels_of())[rid(kid(bf, 'blip'))]?.target; ops.push({t: 'img', ...box, src, crop: cropOf(bf)});
        images.push({x: box.x, y: box.y, w: box.w, h: box.h}); shapes.push({type: 'pic', box, ...info}); }
      const tx = kid(el, 'txBody');
      if (!tx || !desc(tx, 't').some(t => t.textContent.trim())) return;
      let defColour = null;
      const fr = style && kid(style, 'fontRef'); if (fr) defColour = colour(fr);
      if (!defColour) defColour = schemeOf('tx1') || '000000';
      if (fill && lum(fill) < 0.25 && lum(defColour) < 0.25 && !fr) defColour = 'FFFFFF';
      const isTitle = !!ph && (ph.type === 'title' || ph.type === 'ctrTitle');
      const lay = layoutText(tx, box, ph, [mp, lp, el], defColour, isTitle);
      shapes.push({type: 'text', ph: ph && ph.type, box, paras: lay.paras.filter(p => p.text.trim()), name: info.name});
    }
    let slideRels = null; const rels_of = async () => slideRels || (slideRels = sr);
    const cropOf = bf => { const s = kid(bf, 'srcRect'); if (!s) return null; const g = k => num(s.getAttribute(k)) / 100000; return {l: g('l'), t: g('t'), r: g('r'), b: g('b')}; };

    async function picture(el, tf){
      const ph = phOf(el), {g} = geomOf(el, ph); if (!g) return;
      const box = tf(g), info = altOf(kid(el, 'nvPicPr')); if (info.hidden) return;
      const bf = kid(el, 'blipFill'), src = sr[rid(kid(bf, 'blip'))]?.target;
      ops.push({t: 'img', ...box, src, crop: cropOf(bf), name: info.name});
      images.push({x: box.x, y: box.y, w: box.w, h: box.h});
      shapes.push({type: 'pic', box, ...info, unreadable: src && !/\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(src)});
    }

    async function frame(el, tf){
      const g0 = xfrmOf(el); if (!g0) return;
      const box = tf(g0), info = altOf(kid(el, 'nvGraphicFramePr')); if (info.hidden) return;
      const gd = path(el, 'graphic', 'graphicData'), uri = gd?.getAttribute('uri') || '';
      const tbl = kid(gd, 'tbl');
      if (tbl) { table(tbl, box, info); return; }
      let kind = 'object', words = [], chartData = null;
      if (/chart/.test(uri)) { kind = 'chart'; const c = desc(gd, 'chart')[0], p = c && sr[rid(c)]?.target, cd = p ? await xml(p) : null;
        if (cd) { const t = desc(cd, 'title')[0]; words = t ? desc(t, 't').map(x => x.textContent) : [];
          // the numbers behind the chart, kept in the file: they become a data table
          const pts = el => { const o = []; if (el) for (const pt of desc(el, 'pt')) o[num(pt.getAttribute('idx'))] = desc(pt, 'v')[0]?.textContent ?? ''; return o; };
          const sers = desc(cd, 'ser').map(se => ({name: desc(kid(se, 'tx'), 'v')[0]?.textContent || '', cats: pts(kid(se, 'cat') || kid(se, 'xVal')), vals: pts(kid(se, 'val') || kid(se, 'yVal'))}));
          if (sers.length && sers.some(x => x.vals.length)) {
            const n = Math.max(...sers.map(x => Math.max(x.vals.length, x.cats.length)));
            const cats = sers.find(x => x.cats.length)?.cats || [];
            const rows = [['', ...sers.map((x, i) => x.name || 'Series ' + (i + 1))]];
            for (let i = 0; i < n; i++) rows.push([cats[i] ?? String(i + 1), ...sers.map(x => x.vals[i] ?? '')]);
            chartData = rows;
          } } }
      else if (/diagram/.test(uri)) { kind = 'diagram'; const rel = desc(gd, 'relIds')[0], p = rel && sr[rel.getAttributeNS(NS.r, 'dm') || rel.getAttribute('r:dm')]?.target, dd = p ? await xml(p) : null;
        if (dd) words = desc(dd, 't').map(x => x.textContent.trim()).filter(Boolean); }
      ops.push({t: 'placeholder', ...box, label: kind === 'chart' ? 'Chart' : kind === 'diagram' ? 'SmartArt' : 'Object'});
      // SmartArt keeps a drawn copy with its text: draw that text too, so you can see it
      images.push({x: box.x, y: box.y, w: box.w, h: box.h});
      shapes.push({type: 'object', kind, box, ...info, words, chartData});
    }

    function table(tbl, box, info){
      const tp = kid(tbl, 'tblPr');
      const firstRow = tp?.getAttribute('firstRow') === '1', firstCol = tp?.getAttribute('firstCol') === '1';
      const cols = kids(kid(tbl, 'tblGrid'), 'gridCol').map(c => num(c.getAttribute('w')) / EMU);
      const trs = kids(tbl, 'tr');
      const xs = [box.x]; cols.forEach(w => xs.push(xs[xs.length - 1] + w));
      const defCol = schemeOf('tx1') || '000000';
      // lay out each cell to find row heights
      const cellsTxt = [], laidRows = [];
      let y = box.y;
      trs.forEach((tr, i) => {
        const h0 = num(tr.getAttribute('h')) / EMU; let rowH = h0;
        const row = [];
        kids(tr, 'tc').forEach((tc, j) => {
          const span = num(tc.getAttribute('gridSpan'), 1), merged = tc.getAttribute('hMerge') === '1' || tc.getAttribute('vMerge') === '1';
          const tcPr = kid(tc, 'tcPr');
          const cm = {l: num(tcPr?.getAttribute('marL'), 91440) / EMU, r: num(tcPr?.getAttribute('marR'), 91440) / EMU, t: num(tcPr?.getAttribute('marT'), 45720) / EMU, b: num(tcPr?.getAttribute('marB'), 45720) / EMU, anchor: tcPr?.getAttribute('anchor') || 't'};
          const fill = tcPr ? fillOf(tcPr) : undefined;
          row.push({tc, j, span, merged, cm, fill, text: merged ? '' : desc(tc, 'p').map(p => desc(p, 't').map(t => t.textContent).join('')).join(' ').trim()});
        });
        laidRows.push({row, y, h: rowH});
        cellsTxt.push(row);
      });
      // measure text heights (dry run) then place
      const opsBefore = ops.length, itemsBefore = items.length;
      laidRows.forEach((lr, i) => {
        lr.y = i ? laidRows[i - 1].y + laidRows[i - 1].h : box.y;
        for (const c of lr.row) {
          if (c.merged) continue;
          const tx = kid(c.tc, 'txBody'); if (!tx) continue;
          const w = xs[Math.min(xs.length - 1, c.j + c.span)] - xs[c.j];
          const tmpOps = ops.length, tmpItems = items.length;
          const lay = layoutText(tx, {x: xs[c.j], y: lr.y, w, h: lr.h}, null, [], defCol, false, c.cm);
          ops.length = tmpOps; items.length = tmpItems;
          lr.h = Math.max(lr.h, lay.height);
        }
      });
      ops.length = opsBefore; items.length = itemsBefore;
      const bottom = laidRows.length ? laidRows[laidRows.length - 1].y + laidRows[laidRows.length - 1].h : box.y + box.h;
      laidRows.forEach((lr, i) => {
        lr.row.forEach(c => {
          const w = xs[Math.min(xs.length - 1, c.j + c.span)] - xs[c.j];
          const shaded = c.fill || (firstRow && i === 0 ? schemeOf('accent1') : null);
          if (shaded) ops.push({t: 'rect', x: xs[c.j], y: lr.y, w, h: lr.h, fill: shaded});
          if (c.merged) return;
          const tx = kid(c.tc, 'txBody'); if (!tx) return;
          const col = shaded && lum(shaded) < 0.3 ? 'FFFFFF' : defCol;
          layoutText(tx, {x: xs[c.j], y: lr.y, w, h: lr.h}, null, [], col, false, c.cm);
        });
      });
      // grid lines: the drawn lines and the rules the table finder reads
      const ys = [box.y, ...laidRows.map(lr => lr.y + lr.h)];
      for (const yy of ys) { ops.push({t: 'line', x: xs[0], y: yy, w: xs[xs.length - 1] - xs[0], h: 0, stroke: '7f7f7f'}); rules.h.push({y: yy, x0: xs[0], x1: xs[xs.length - 1]}); }
      for (const xx of xs) { ops.push({t: 'line', x: xx, y: box.y, w: 0, h: bottom - box.y, stroke: '7f7f7f'}); rules.v.push({x: xx, y0: box.y, y1: bottom}); }
      shapes.push({type: 'table', box: {x: box.x, y: box.y, w: xs[xs.length - 1] - xs[0], h: bottom - box.y}, ...info, firstRow, firstCol,
        xs, ys, rows: laidRows.map(lr => { const out = []; lr.row.forEach(c => { out.push(c.text); for (let k = 1; k < c.span; k++) out.push(''); }); return out; })});
    }

    const tree = path(sd.documentElement, 'cSld', 'spTree');
    if (tree) await walk(tree, b => b);
    // speaker notes: the body placeholder of the notes page
    let notes = '';
    if (nd) { const body = desc(nd, 'sp').find(s => phOf(s)?.type === 'body');
      if (body) notes = kids(kid(body, 'txBody'), 'p').map(p => desc(p, 't').map(t => t.textContent).join('')).filter(t => t.trim()).join('\n'); }
    const hidden = sd.documentElement.getAttribute('show') === '0';
    return {n: si, w: W, h: H, items, images, rules, regions: [], shapes, ops, notes, hidden, slide: true};
  }

  /* ---------- drawing a slide, shaped like the PDF reader's page so the rest of the tool can use it ---------- */
  await Promise.all(pages.flatMap(pg => pg.ops.filter(o => o.t === 'img' && o.src).map(o => bitmap(o.src))));
  function draw(ctx, pg, vp){
    ctx.save();
    ctx.setTransform(vp.scale, 0, 0, vp.scale, vp.offsetX || 0, vp.offsetY || 0);
    for (const o of pg.ops) {
      if (o.t === 'rect') { ctx.fillStyle = '#' + o.fill; ctx.fillRect(o.x, o.y, o.w, o.h); }
      else if (o.t === 'shape') {
        ctx.beginPath();
        if (o.geom === 'ellipse') ctx.ellipse(o.x + o.w / 2, o.y + o.h / 2, Math.abs(o.w / 2), Math.abs(o.h / 2), 0, 0, Math.PI * 2);
        else if (/roundRect/.test(o.geom) && ctx.roundRect) ctx.roundRect(o.x, o.y, o.w, o.h, Math.min(o.w, o.h) * 0.16);
        else ctx.rect(o.x, o.y, o.w, o.h);
        if (o.fill) { ctx.fillStyle = '#' + o.fill; ctx.fill(); }
        if (o.stroke) { ctx.strokeStyle = '#' + o.stroke; ctx.lineWidth = 0.75; ctx.stroke(); }
      } else if (o.t === 'line') { ctx.beginPath(); ctx.moveTo(o.x, o.y); ctx.lineTo(o.x + o.w, o.y + o.h); ctx.strokeStyle = '#' + o.stroke; ctx.lineWidth = 0.75; ctx.stroke(); }
      else if (o.t === 'img') {
        const bm = o.src && bitmapNow.get(o.src);
        if (bm) { const c = o.crop || {l: 0, t: 0, r: 0, b: 0}, iw = bm.width, ih = bm.height;
          try { ctx.drawImage(bm, iw * c.l, ih * c.t, Math.max(1, iw * (1 - c.l - c.r)), Math.max(1, ih * (1 - c.t - c.b)), o.x, o.y, o.w, o.h); } catch {} }
        else placeholder(ctx, o, 'Picture');
      } else if (o.t === 'placeholder') placeholder(ctx, o, o.label);
      else if (o.t === 'text') {
        ctx.font = `${o.ital ? 'italic ' : ''}${o.bold ? 'bold ' : ''}${o.size}px "${o.face}", Calibri, Carlito, Arial, sans-serif`;
        let c = o.colour || '000000';
        ctx.fillStyle = '#' + c; ctx.fillText(o.str, o.x, o.base);
        if (o.link && o.w) { ctx.fillRect(o.x, o.base + o.size * 0.12, o.w, Math.max(0.5, o.size * 0.06)); }
      }
    }
    ctx.restore();
  }
  function placeholder(ctx, o, label){
    ctx.fillStyle = '#eef1f5'; ctx.fillRect(o.x, o.y, o.w, o.h); ctx.strokeStyle = '#9aa5b1'; ctx.lineWidth = 1; ctx.strokeRect(o.x, o.y, o.w, o.h);
    ctx.fillStyle = '#52606d'; ctx.font = `${Math.max(10, Math.min(24, o.h / 6))}px sans-serif`; ctx.textAlign = 'center'; ctx.fillText(label, o.x + o.w / 2, o.y + o.h / 2); ctx.textAlign = 'start';
  }
  const bitmapNow = new Map();
  for (const [k, p] of bitmaps) bitmapNow.set(k, await p);

  // text that matches its background (white on white) would vanish: darken it on screen
  for (const pg of pages) pg.ops.forEach((o, k) => {
    if (o.t !== 'text') return;
    const px = o.x + 1, py = o.base - o.size * 0.4;
    let under = 'FFFFFF';
    for (let m = k - 1; m >= 0; m--) { const f = pg.ops[m]; if ((f.t === 'rect' || f.t === 'shape') && f.fill && px >= f.x && px <= f.x + f.w && py >= f.y && py <= f.y + f.h) { under = f.fill; break; } }
    if (Math.abs(lum(o.colour || '000000') - lum(under)) < 0.08) o.colour = lum(under) > 0.5 ? '000000' : 'FFFFFF';
  });

  const doc = {
    numPages: pages.length, pptx: true, pages, title,
    async getPage(i){ const pg = pages[i - 1]; return {
      getViewport: ({scale = 1, offsetX = 0, offsetY = 0} = {}) => ({width: pg.w * scale, height: pg.h * scale, scale, offsetX, offsetY}),
      render: ({canvasContext, viewport}) => { let cancelled = false; const promise = Promise.resolve().then(() => { if (!cancelled) draw(canvasContext, pg, viewport); });
        return {promise, cancel(){ cancelled = true; }}; },
    }; },
    async getMetadata(){ return {info: {Title: title}}; },
  };
  return doc;
}
function autoMarker(type, n){
  const letter = (k, up) => { let s = ''; while (k > 0) { k--; s = String.fromCharCode(97 + k % 26) + s; k = Math.floor(k / 26); } return up ? s.toUpperCase() : s; };
  const roman = k => { const t = [[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']]; let s = ''; for (const [v, r] of t) while (k >= v) { s += r; k -= v; } return s; };
  const v = /alphaLc/.test(type) ? letter(n) : /alphaUc/.test(type) ? letter(n, true) : /romanLc/.test(type) ? roman(n) : /romanUc/.test(type) ? roman(n).toUpperCase() : String(n);
  return /ParenBoth/.test(type) ? `(${v})` : /ParenR/.test(type) ? `${v})` : /Plain/.test(type) ? v : `${v}.`;
}
// Word list styles for PowerPoint numbering schemes
function listStyle(bullet){
  if (!bullet || bullet.type === 'char') return 'bullet';
  const t = bullet.scheme;
  return /alphaLc/.test(t) ? 'lowerLetter' : /alphaUc/.test(t) ? 'upperLetter' : /romanLc/.test(t) ? 'lowerRoman' : /romanUc/.test(t) ? 'upperRoman' : 'decimal';
}
window.PPTX = {open, listStyle};
})();
