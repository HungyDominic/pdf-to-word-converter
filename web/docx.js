/* Word (.docx) reader for DocuA11y.
   It lays the document out on Letter or A4 pages (from the file's own page size), and gives each page the same shape as a
   PDF or PowerPoint page: items (text pieces), images, rules, ops to draw, and "blocks" that say what each part is in Word
   (heading, list, table, picture...), with where it came from in the file so the original can be fixed in place. */
(() => {
const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU = 12700;
const kids = (el, name) => el ? [...el.children].filter(c => c.localName === name) : [];
const kid = (el, name) => el ? [...el.children].find(c => c.localName === name) || null : null;
const path = (el, ...names) => { for (const n of names) { el = kid(el, n); if (!el) return null; } return el; };
const desc = (el, name) => el ? [...el.getElementsByTagNameNS('*', name)] : [];
const wa = (el, name) => el ? (el.getAttributeNS(W_NS, name) ?? el.getAttribute('w:' + name)) : null;
const ra = (el, name) => el ? (el.getAttributeNS(R_NS, name) || el.getAttribute('r:' + name)) : null;
const onOff = el => !!el && !['0', 'false', 'off'].includes(String(wa(el, 'val')));
function joinPath(base, rel){ if (rel.startsWith('/')) return rel.slice(1); const parts = base.split('/'); parts.pop(); for (const s of rel.split('/')) { if (s === '..') parts.pop(); else if (s && s !== '.') parts.push(s); } return parts.join('/'); }

async function readZip(buf){
  const u8 = new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('not a zip file');
  const count = dv.getUint16(eocd + 10, true), files = new Map(); let p = dv.getUint32(eocd + 16, true); const dec = new TextDecoder();
  for (let k = 0; k < count && dv.getUint32(p, true) === 0x02014b50; k++) {
    const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true), off = dv.getUint32(p + 42, true);
    files.set(dec.decode(u8.subarray(p + 46, p + 46 + nlen)), {method, csize, off}); p += 46 + nlen + xlen + clen;
  }
  const bytes = async e => { const start = e.off + 30 + dv.getUint16(e.off + 26, true) + dv.getUint16(e.off + 28, true), raw = u8.subarray(start, start + e.csize);
    if (e.method === 0) return raw.slice(); if (e.method !== 8) throw new Error('unsupported zip compression');
    return new Uint8Array(await new Response(new Blob([raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer()); };
  return {names: () => [...files.keys()], file(name){ const e = files.get(name); return e ? {async: async type => { const b = await bytes(e); return type === 'string' ? dec.decode(b) : b; }} : null; }};
}

const measure = document.createElement('canvas').getContext('2d');
const FONTSTACK = '"Calibri", "Carlito", "Segoe UI", Arial, sans-serif';

async function open(buf, say = () => {}){
  const zip = await readZip(buf);
  const xml = async p => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
  const relsOf = async p => { const i = p.lastIndexOf('/'); const d = await xml(p.slice(0, i) + '/_rels/' + p.slice(i + 1) + '.rels'); const o = {};
    if (d) for (const r of desc(d, 'Relationship')) o[r.getAttribute('Id')] = {ext: r.getAttribute('TargetMode') === 'External', target: r.getAttribute('TargetMode') === 'External' ? r.getAttribute('Target') : joinPath(p, r.getAttribute('Target')), type: r.getAttribute('Type') || ''};
    return o; };
  const docXml = await xml('word/document.xml');
  if (!docXml) throw new Error('not a Word file');
  const rels = await relsOf('word/document.xml');
  const stylesXml = await xml('word/styles.xml'), numXml = await xml('word/numbering.xml'), fnXml = await xml('word/footnotes.xml');
  let title = '', lang = '';
  try { const core = await xml('docProps/core.xml'); title = (core && desc(core, 'title')[0]?.textContent || '').trim(); } catch {}

  /* ---------- styles ---------- */
  const styles = {}; let defSize = 11, defFont = 'Calibri', defAfter = 8, defLine = 1.08, defStyle = 'Normal';
  if (stylesXml) {
    const rd = path(stylesXml.documentElement, 'docDefaults', 'rPrDefault', 'rPr'), pd = path(stylesXml.documentElement, 'docDefaults', 'pPrDefault', 'pPr');
    if (kid(rd, 'sz')) defSize = +wa(kid(rd, 'sz'), 'val') / 2;
    const rf = kid(rd, 'rFonts'); if (rf && wa(rf, 'ascii')) defFont = wa(rf, 'ascii');
    const ln = kid(rd, 'lang'); if (ln && wa(ln, 'val')) lang = wa(ln, 'val');
    const sp = kid(pd, 'spacing'); if (sp) { if (wa(sp, 'after') != null) defAfter = +wa(sp, 'after') / 20; if (wa(sp, 'line') != null && (wa(sp, 'lineRule') || 'auto') === 'auto') defLine = +wa(sp, 'line') / 240; }
    for (const s of kids(stylesXml.documentElement, 'style')) {
      const id = wa(s, 'styleId'), pPr = kid(s, 'pPr'), rPr = kid(s, 'rPr');
      if (wa(s, 'type') === 'paragraph' && wa(s, 'default') === '1') defStyle = id;
      styles[id] = {id, type: wa(s, 'type'), name: wa(kid(s, 'name'), 'val') || id, basedOn: wa(kid(s, 'basedOn'), 'val'),
        outline: kid(pPr, 'outlineLvl') ? +wa(kid(pPr, 'outlineLvl'), 'val') : null,
        numId: wa(path(pPr, 'numPr', 'numId'), 'val'), ilvl: wa(path(pPr, 'numPr', 'ilvl'), 'val'),
        size: kid(rPr, 'sz') ? +wa(kid(rPr, 'sz'), 'val') / 2 : null, bold: kid(rPr, 'b') ? onOff(kid(rPr, 'b')) : null, ital: kid(rPr, 'i') ? onOff(kid(rPr, 'i')) : null,
        color: wa(kid(rPr, 'color'), 'val'), font: wa(kid(rPr, 'rFonts'), 'ascii'), caps: kid(rPr, 'caps') ? onOff(kid(rPr, 'caps')) : null,
        after: wa(kid(pPr, 'spacing'), 'after') != null ? +wa(kid(pPr, 'spacing'), 'after') / 20 : null, before: wa(kid(pPr, 'spacing'), 'before') != null ? +wa(kid(pPr, 'spacing'), 'before') / 20 : null,
        align: wa(kid(pPr, 'jc'), 'val')};
    }
  }
  const sty = (id, k) => { let s = styles[id], n = 0; while (s && n++ < 20) { if (s[k] != null) return s[k]; s = styles[s.basedOn]; } return null; };
  // what a paragraph style means: title, heading level 1-9, list paragraph, caption...
  const role = id => { let s = styles[id], n = 0; while (s && n++ < 20) { const nm = s.name.toLowerCase();
      if (nm === 'title') return {k: 'title'}; if (nm === 'subtitle') return {k: 'subtitle'}; const m = nm.match(/^heading (\d)$/); if (m) return {k: 'h', lvl: +m[1]};
      if (s.outline != null && s.outline < 9) return {k: 'h', lvl: s.outline + 1}; if (nm === 'caption') return {k: 'caption'}; s = styles[s.basedOn]; } return {k: 'p'}; };

  /* ---------- numbering ---------- */
  const nums = {}, abstracts = {};
  if (numXml) {
    for (const a of kids(numXml.documentElement, 'abstractNum')) { const lv = {};
      for (const l of kids(a, 'lvl')) lv[+wa(l, 'ilvl')] = {fmt: wa(kid(l, 'numFmt'), 'val') || 'decimal', text: wa(kid(l, 'lvlText'), 'val') || '', start: +(wa(kid(l, 'start'), 'val') || 1), ind: +(wa(path(l, 'pPr', 'ind'), 'left') || wa(path(l, 'pPr', 'ind'), 'start') || 0) / 20};
      abstracts[wa(a, 'abstractNumId')] = lv; }
    for (const n of kids(numXml.documentElement, 'num')) nums[wa(n, 'numId')] = abstracts[wa(kid(n, 'abstractNumId'), 'val')] || null;
  }
  const listFmt = (numId, ilvl) => { const a = nums[numId]; return a && (a[ilvl] || a[0]) || null; };

  /* ---------- footnotes ---------- */
  const footnotes = [];
  const fnText = id => { const f = fnXml && kids(fnXml.documentElement, 'footnote').find(x => wa(x, 'id') === id); return f ? desc(f, 't').map(t => t.textContent).join('').trim() : ''; };

  /* ---------- page size ---------- */
  const sect = path(docXml.documentElement, 'body', 'sectPr');
  const pgSz = kid(sect, 'pgSz'), pgMar = kid(sect, 'pgMar');
  const PW = pgSz ? +wa(pgSz, 'w') / 20 : 612, PH = pgSz ? +wa(pgSz, 'h') / 20 : 792;
  const M = {t: pgMar ? +wa(pgMar, 'top') / 20 : 72, b: pgMar ? +wa(pgMar, 'bottom') / 20 : 72, l: pgMar ? +(wa(pgMar, 'left') || wa(pgMar, 'start')) / 20 : 72, r: pgMar ? +(wa(pgMar, 'right') || wa(pgMar, 'end')) / 20 : 72};
  const CW = PW - M.l - M.r;

  /* ---------- reading the body: one entry per paragraph, picture or table, with where it is in the file ---------- */
  const body = kid(docXml.documentElement, 'body');
  const flow = []; // {type, el, idx, ...}
  const counters = {}; // list numbering as Word would show it
  function runsOf(p, out, link){
    for (const c of p.children) {
      const n = c.localName;
      if (n === 'r') readRun(c, out, link);
      else if (n === 'hyperlink') { const rel = rels[ra(c, 'id')]; readRunsIn(c, out, rel && rel.ext ? rel.target : (wa(c, 'anchor') ? '#' + wa(c, 'anchor') : link)); }
      else if (n === 'ins' || n === 'smartTag' || n === 'customXml' || n === 'fldSimple' || n === 'bdo' || n === 'dir') readRunsIn(c, out, link);
      else if (n === 'sdt') readRunsIn(kid(c, 'sdtContent'), out, link);
    }
  }
  function readRunsIn(el, out, link){ if (el) runsOf(el, out, link); }
  function readRun(r, out, link){
    const rPr = kid(r, 'rPr');
    const st = wa(kid(rPr, 'rStyle'), 'val');
    const fmt = {bold: kid(rPr, 'b') ? onOff(kid(rPr, 'b')) : sty(st, 'bold'), ital: kid(rPr, 'i') ? onOff(kid(rPr, 'i')) : sty(st, 'ital'),
      size: kid(rPr, 'sz') ? +wa(kid(rPr, 'sz'), 'val') / 2 : sty(st, 'size'), color: wa(kid(rPr, 'color'), 'val') || sty(st, 'color'), font: wa(kid(rPr, 'rFonts'), 'ascii') || sty(st, 'font'),
      sup: wa(kid(rPr, 'vertAlign'), 'val') === 'superscript', caps: kid(rPr, 'caps') ? onOff(kid(rPr, 'caps')) : null, link};
    for (const c of r.children) {
      const n = c.localName;
      if (n === 't') out.push({t: c.textContent, ...fmt});
      else if (n === 'tab' || n === 'ptab') out.push({t: '\t', ...fmt});
      else if (n === 'br') out.push(wa(c, 'type') === 'page' ? {pageBreak: true} : {t: '\n', ...fmt});
      else if (n === 'cr') out.push({t: '\n', ...fmt});
      else if (n === 'noBreakHyphen') out.push({t: '-', ...fmt});
      else if (n === 'sym') out.push({t: String.fromCharCode(parseInt(wa(c, 'char') || '20', 16)), ...fmt});
      else if (n === 'footnoteReference') { const id = wa(c, 'id'); footnotes.push({id, n: footnotes.length + 1, text: fnText(id)}); out.push({t: `[^${footnotes.length}]`, note: true, ...fmt, sup: true}); }
      else if (n === 'drawing' || n === 'pict' || n === 'object') out.push({pic: readPic(c)});
      else if (n === 'lastRenderedPageBreak') {}
    }
  }
  function readPic(d){
    const inl = kid(d, 'inline') || kid(d, 'anchor');
    if (!inl) return {w: 120, h: 80, alt: '', deco: false, src: null, vml: true, el: d};
    const ext = kid(inl, 'extent'), doc = kid(inl, 'docPr');
    const blip = desc(inl, 'blip')[0], rel = blip ? rels[ra(blip, 'embed')] : null;
    const decoEl = desc(doc, 'decorative')[0];
    const chart = desc(inl, 'chart')[0], dgm = desc(inl, 'relIds')[0];
    return {w: ext ? +ext.getAttribute('cx') / EMU : 120, h: ext ? +ext.getAttribute('cy') / EMU : 80, alt: (doc && (doc.getAttribute('descr') || doc.getAttribute('title')) || '').trim(),
      deco: !!decoEl && decoEl.getAttribute('val') !== '0', src: rel && !rel.ext ? rel.target : null, chart: !!chart, diagram: !!dgm, words: chart || dgm ? '' : '', el: d, docPr: doc, anchor: inl.localName === 'anchor'};
  }
  function readPara(p, ctx){
    const pPr = kid(p, 'pPr'); const st = wa(kid(pPr, 'pStyle'), 'val') || defStyle;
    const numPr = kid(pPr, 'numPr');
    let numId = numPr ? wa(kid(numPr, 'numId'), 'val') : sty(st, 'numId'), ilvl = numPr && kid(numPr, 'ilvl') ? +wa(kid(numPr, 'ilvl'), 'val') : +(sty(st, 'ilvl') || 0);
    if (numId === '0') numId = null;
    const runs = []; runsOf(p, runs);
    const ind = kid(pPr, 'ind');
    return {type: 'p', el: p, style: st, role: role(st), numId, ilvl, runs, align: wa(kid(pPr, 'jc'), 'val') || sty(st, 'align') || 'left',
      indent: ind ? +(wa(ind, 'left') || wa(ind, 'start') || 0) / 20 : 0, pageBreakBefore: kid(pPr, 'pageBreakBefore') ? onOff(kid(pPr, 'pageBreakBefore')) : false,
      before: wa(kid(pPr, 'spacing'), 'before') != null ? +wa(kid(pPr, 'spacing'), 'before') / 20 : sty(st, 'before') ?? 0,
      after: wa(kid(pPr, 'spacing'), 'after') != null ? +wa(kid(pPr, 'spacing'), 'after') / 20 : sty(st, 'after') ?? defAfter, ctx};
  }
  function readTable(t){
    const tblPr = kid(t, 'tblPr'), look = kid(tblPr, 'tblLook');
    const lookVal = look ? parseInt(wa(look, 'val') || '0', 16) : 0;
    const firstRow = look ? (wa(look, 'firstRow') != null ? wa(look, 'firstRow') === '1' : !!(lookVal & 0x20)) : false;
    const firstCol = look ? (wa(look, 'firstColumn') != null ? wa(look, 'firstColumn') === '1' : !!(lookVal & 0x80)) : false;
    const grid = kids(kid(t, 'tblGrid'), 'gridCol').map(g => +wa(g, 'w') / 20);
    const rows = [];
    for (const tr of kids(t, 'tr')) {
      const hdr = onOff(path(tr, 'trPr', 'tblHeader')), cells = [];
      let col = 0;
      for (const tc of [...kids(tr, 'tc'), ...kids(tr, 'sdt').flatMap(s => kids(kid(s, 'sdtContent'), 'tc'))]) {
        const tcPr = kid(tc, 'tcPr'), span = +(wa(kid(tcPr, 'gridSpan'), 'val') || 1), vm = kid(tcPr, 'vMerge');
        const paras = kids(tc, 'p').map(p => readPara(p, 'cell'));
        cells.push({tc, col, span, vmerge: vm ? (wa(vm, 'val') === 'restart' ? 'start' : 'cont') : null, paras, text: paras.map(p => p.runs.filter(r => r.t).map(r => r.t).join('')).join('\n').trim()});
        col += span;
      }
      rows.push({tr, hdr, cells});
    }
    const ncol = Math.max(grid.length, ...rows.map(r => r.cells.reduce((n, c) => n + c.span, 0)));
    let widths = grid.length >= ncol ? grid.slice(0, ncol) : Array(ncol).fill(CW / ncol);
    const tot = widths.reduce((a, b) => a + b, 0) || CW; if (tot > CW) widths = widths.map(w => w * CW / tot);
    return {type: 'tbl', el: t, rows, widths, firstRow, firstCol, caption: wa(kid(tblPr, 'tblCaption'), 'val') || '', descr: wa(kid(tblPr, 'tblDescription'), 'val') || ''};
  }
  let idx = 0;
  function walkBody(el){
    for (const c of el.children) {
      const n = c.localName;
      if (n === 'p') { const p = readPara(c); p.idx = idx++; flow.push(p); }
      else if (n === 'tbl') { const t = readTable(c); t.idx = idx++; flow.push(t); }
      else if (n === 'sdt') walkBody(kid(c, 'sdtContent') || c);
      else if (n === 'customXml') walkBody(c);
    }
  }
  walkBody(body);

  /* ---------- pictures ---------- */
  const bitmaps = new Map();
  async function bitmap(p){ if (!p) return null; if (bitmaps.has(p)) return bitmaps.get(p);
    const pr = (async () => { try { const f = zip.file(p); if (!f || !/\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(p)) return null;
      const type = /\.svg$/i.test(p) ? 'image/svg+xml' : /\.png$/i.test(p) ? 'image/png' : /\.gif$/i.test(p) ? 'image/gif' : /\.bmp$/i.test(p) ? 'image/bmp' : /\.webp$/i.test(p) ? 'image/webp' : 'image/jpeg';
      const blob = new Blob([await f.async('uint8array')], {type});
      if (type === 'image/svg+xml') { const u = URL.createObjectURL(blob), im = new Image(); im.src = u; await im.decode(); return im; }
      return await createImageBitmap(blob); } catch { return null; } })();
    bitmaps.set(p, pr); return pr; }

  /* ---------- layout onto pages ---------- */
  const pages = []; let pg, y;
  const newPage = () => { pg = {n: pages.length, w: PW, h: PH, items: [], images: [], rules: {h: [], v: []}, regions: [], shapes: [], ops: [], notes: '', docx: true}; pages.push(pg); y = M.t; };
  newPage();
  const fontOf = (r, base) => `${r.ital ? 'italic ' : ''}${r.bold ?? base.bold ? 'bold ' : ''}${(r.size || base.size) * (r.sup ? 0.65 : 1)}px "${r.font || base.font || defFont}", ${FONTSTACK}`;
  const marker = (f, n) => { if (!f) return '•'; if (f.fmt === 'bullet') return /[·•]/.test(f.text) || !f.text ? '•' : /o/.test(f.text) ? '◦' : /[▪■]/.test(f.text) ? '▪' : '•';
    const v = fmtNum(f.fmt, n); return f.text.replace(/%\d/g, v) || v + '.'; };
  function fmtNum(fmt, n){ const letter = (k, up) => { let s = ''; while (k > 0) { k--; s = String.fromCharCode(97 + k % 26) + s; k = Math.floor(k / 26); } return up ? s.toUpperCase() : s; };
    const roman = k => { const t = [[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']]; let s = ''; for (const [v, r] of t) while (k >= v) { s += r; k -= v; } return s; };
    return fmt === 'lowerLetter' ? letter(n) : fmt === 'upperLetter' ? letter(n, true) : fmt === 'lowerRoman' ? roman(n) : fmt === 'upperRoman' ? roman(n).toUpperCase() : String(n); }

  // one paragraph: words wrapped into lines inside [x0, x0+w]; returns the laid-out lines; draws when 'draw' is set
  function layPara(p, x0, w, base, yTop, draw, opsOut, itemsOut){
    const lines = []; let line = [], lw = 0;
    const pieces = [];
    for (const r of p.runs) { if (r.pic || r.pageBreak) continue; const text = r.caps ? r.t.toUpperCase() : r.t;
      for (const part of text.split(/(\s+|\n)/)) if (part) pieces.push({r, t: part}); }
    const flush = () => { lines.push({pieces: line, w: lw}); line = []; lw = 0; };
    for (const pc of pieces) {
      if (pc.t === '\n') { flush(); continue; }
      measure.font = fontOf(pc.r, base); const t = pc.t.replace(/\t/g, '    '); const pw = measure.measureText(t).width;
      if (lw + pw > w && line.length && !/^\s+$/.test(t)) flush();
      if (!line.length && /^\s+$/.test(t)) continue;
      line.push({...pc, t, w: pw}); lw += pw;
    }
    if (line.length || !lines.length) flush();
    let yy = yTop; const out = [];
    for (const ln of lines) {
      const sz = Math.max(base.size, ...ln.pieces.map(pc => pc.r.size || base.size));
      const lh = sz * 1.17 * (base.line || defLine), bl = yy + sz * 0.95;
      let x = x0 + (base.align === 'center' ? (w - ln.w) / 2 : base.align === 'right' || base.align === 'end' ? w - ln.w : 0);
      if (draw) for (const pc of ln.pieces) {
        const s = (pc.r.size || base.size) * (pc.r.sup ? 0.65 : 1), b = pc.r.sup ? bl - s * 0.6 : bl;
        if (!/^\s+$/.test(pc.t)) { opsOut.push({t: 'text', str: pc.t, x, base: b, size: s, bold: pc.r.bold ?? base.bold, ital: pc.r.ital ?? base.ital, face: pc.r.font || base.font || defFont, colour: (pc.r.link ? '0563C1' : (pc.r.color && pc.r.color !== 'auto' ? pc.r.color : base.color || '000000')), link: !!pc.r.link, w: pc.w});
          itemsOut.push({str: pc.t, x, base: b, y: b - s * 0.88, w: pc.w, h: s * 1.12, size: s, bold: !!(pc.r.bold ?? base.bold), ang: 0, ox: x, oy: b}); }
        x += pc.w;
      }
      out.push({y: yy, h: lh}); yy += lh;
    }
    return {height: yy - yTop, lines: out};
  }
  const baseOf = p => { const r = p.role;
    const hs = {1: 16, 2: 13, 3: 12, 4: 11, 5: 11, 6: 11}, hc = '2F5496';
    return {size: sty(p.style, 'size') || (r.k === 'title' ? 28 : r.k === 'h' ? hs[r.lvl] || 11 : defSize), bold: sty(p.style, 'bold') ?? (r.k === 'h' && r.lvl >= 3 ? false : false),
      ital: sty(p.style, 'ital'), color: sty(p.style, 'color') || (r.k === 'h' || r.k === 'title' ? hc : null), font: sty(p.style, 'font'), align: p.align, line: defLine}; };
  const blocks = []; // laid-out parts, for detection and for fixing the file later
  for (const it of flow) {
    if (it.type === 'p') {
      if (it.pageBreakBefore && pg.items.length) newPage();
      const base = baseOf(it); const pics = it.runs.filter(r => r.pic).map(r => r.pic);
      // list marker
      let mk = '', fmt = null;
      if (it.numId) { fmt = listFmt(it.numId, it.ilvl); const key = it.numId + ':' + it.ilvl;
        for (const k of Object.keys(counters)) if (k.startsWith(it.numId + ':') && +k.split(':')[1] > it.ilvl) delete counters[k];
        counters[key] = (counters[key] || (fmt ? fmt.start : 1) - 1) + 1; mk = marker(fmt, counters[key]); }
      const indent = it.numId ? (fmt && fmt.ind ? fmt.ind : 36 * (it.ilvl + 1)) : it.indent;
      const x0 = M.l + indent, w = CW - indent;
      const hasText = it.runs.some(r => r.t && r.t.trim());
      y += it.before;
      if (hasText || !pics.length) {
        const h = layPara(it, x0, w, base, 0, false).height;
        if (y + h > PH - M.b && pg.items.length) newPage();
        const i0 = pg.items.length, top = y;
        if (mk) { measure.font = fontOf({}, base); const mw = measure.measureText(mk).width; pg.ops.push({t: 'text', str: mk, x: x0 - mw - 6, base: y + base.size * 0.95, size: base.size, face: base.font || defFont, colour: base.color || '000000'});
          pg.items.push({str: mk, x: x0 - mw - 6, base: y + base.size * 0.95, y: y + base.size * 0.07, w: mw, h: base.size * 1.12, size: base.size, bold: false, ang: 0, ox: x0 - mw - 6, oy: y + base.size * 0.95, marker: true}); }
        const lay = layPara(it, x0, w, base, y, true, pg.ops, pg.items);
        const text = it.runs.filter(r => r.t).map(r => r.t).join('');
        blocks.push({pg, type: 'p', src: it.idx, el: it.el, role: it.role, style: it.style, styleName: styles[it.style]?.name || it.style, numId: it.numId, ilvl: it.ilvl, fmt, marker: mk, count: it.numId ? counters[it.numId + ':' + it.ilvl] : 0,
          text, empty: !text.trim(), box: {x: (mk ? x0 - 24 : x0), y: top, w: w + (mk ? 24 : 0), h: Math.max(lay.height, base.size)}, size: base.size, bold: it.runs.filter(r => r.t && r.t.trim()).every(r => r.bold ?? base.bold), runs: it.runs});
        y += lay.height;
      }
      for (const pic of pics) {
        let w2 = Math.min(pic.w, CW), h2 = pic.h * w2 / pic.w; const room = PH - M.b - M.t;
        if (h2 > room) { w2 *= room / h2; h2 = room; }
        if (y + h2 > PH - M.b && (pg.items.length || pg.images.length)) newPage();
        const x = M.l + (base.align === 'center' ? (CW - w2) / 2 : 0);
        pg.ops.push(pic.src ? {t: 'img', x, y, w: w2, h: h2, src: pic.src} : {t: 'placeholder', x, y, w: w2, h: h2, label: pic.chart ? 'Chart' : pic.diagram ? 'SmartArt' : 'Picture'});
        pg.images.push({x, y, w: w2, h: h2});
        blocks.push({pg, type: 'pic', src: it.idx, el: it.el, pic, box: {x, y, w: w2, h: h2}});
        y += h2 + 4;
      }
      y += it.after;
      if (it.runs.some(r => r.pageBreak)) newPage();
    } else {
      // tables stay whole: one block each. A table taller than the page makes that page longer.
      const xs = [M.l]; for (const w of it.widths) xs.push(xs[xs.length - 1] + w);
      const rhs = it.rows.map(row => { let rh = 0;
        for (const c of row.cells) { const cw = xs[Math.min(xs.length - 1, c.col + c.span)] - xs[c.col] - 10;
          let hh = 0; for (const p of c.paras) hh += layPara(p, 0, cw, baseOf(p), 0, false).height + Math.min(p.after, 4); rh = Math.max(rh, hh + 6); }
        return Math.max(rh, defSize * 1.6); });
      const total = rhs.reduce((a, b) => a + b, 0);
      if (y + total > PH - M.b && (pg.items.length || pg.images.length)) newPage();
      const part = {pg, type: 'tbl', src: it.idx, el: it.el, tbl: it, top: y, ys: [y], xs};
      it.rows.forEach((row, ri) => {
        const rh = rhs[ri], head = row.hdr || (ri === 0 && it.firstRow);
        for (const c of row.cells) {
          if (c.vmerge === 'cont') continue;
          const x = xs[c.col] + 5, cw = xs[Math.min(xs.length - 1, c.col + c.span)] - xs[c.col] - 10; let yy = y + 3;
          if (head) pg.ops.push({t: 'rect', x: xs[c.col], y, w: cw + 10, h: rh, fill: 'F2F2F2'});
          for (const p of c.paras) { const base = baseOf(p); if (head) base.bold = true; yy += layPara(p, x, cw, base, yy, true, pg.ops, pg.items).height + Math.min(p.after, 4); }
        }
        y += rh; part.ys.push(y);
      });
      for (const yy of part.ys) { pg.ops.push({t: 'line', x: xs[0], y: yy, w: xs[xs.length - 1] - xs[0], h: 0, stroke: '7f7f7f'}); pg.rules.h.push({y: yy, x0: xs[0], x1: xs[xs.length - 1]}); }
      for (const xx of xs) { pg.ops.push({t: 'line', x: xx, y: part.top, w: 0, h: y - part.top, stroke: '7f7f7f'}); pg.rules.v.push({x: xx, y0: part.top, y1: y}); }
      part.box = {x: xs[0], y: part.top, w: xs[xs.length - 1] - xs[0], h: y - part.top};
      blocks.push(part);
      if (y > pg.h - M.b) pg.h = y + M.b;
      y += 8;
    }
  }
  // footnotes become a notes list at the end, so links between references and notes work like in a PDF
  if (footnotes.length) {
    const base = {size: defSize * 0.85, align: 'left', line: 1}; y += 12;
    const top = y, text = footnotes.map(f => `${f.n}. ${f.text}`).join('\n');
    const lay = layPara({runs: [{t: text}]}, M.l, CW, base, 0, false); if (y + lay.height > PH - M.b) newPage();
    pg.rules.h.push({y: y - 6, x0: M.l, x1: M.l + 144}); pg.ops.push({t: 'line', x: M.l, y: y - 6, w: 144, h: 0, stroke: '000000'});
    const l2 = layPara({runs: [{t: text}]}, M.l, CW, base, y, true, pg.ops, pg.items);
    blocks.push({pg, type: 'notes', src: null, text, box: {x: M.l, y, w: CW, h: l2.height}, footnotes});
    y += l2.height;
  }
  for (const b of blocks) b.pg.shapes.push(b);

  /* ---------- drawing ---------- */
  await Promise.all([...new Set(pages.flatMap(p => p.ops.filter(o => o.t === 'img').map(o => o.src)))].map(bitmap));
  const bitmapNow = new Map(); for (const [k, p] of bitmaps) bitmapNow.set(k, await p);
  function draw(ctx, pg, vp){
    ctx.save(); ctx.setTransform(vp.scale, 0, 0, vp.scale, vp.offsetX || 0, vp.offsetY || 0);
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, pg.w, pg.h);
    for (const o of pg.ops) {
      if (o.t === 'rect') { ctx.fillStyle = '#' + o.fill; ctx.fillRect(o.x, o.y, o.w, o.h); }
      else if (o.t === 'line') { ctx.beginPath(); ctx.moveTo(o.x, o.y); ctx.lineTo(o.x + o.w, o.y + o.h); ctx.strokeStyle = '#' + o.stroke; ctx.lineWidth = 0.6; ctx.stroke(); }
      else if (o.t === 'img') { const bm = bitmapNow.get(o.src); if (bm) { try { ctx.drawImage(bm, o.x, o.y, o.w, o.h); } catch {} } else ph(ctx, o, 'Picture'); }
      else if (o.t === 'placeholder') ph(ctx, o, o.label);
      else if (o.t === 'text') { ctx.font = `${o.ital ? 'italic ' : ''}${o.bold ? 'bold ' : ''}${o.size}px "${o.face}", ${FONTSTACK}`; ctx.fillStyle = '#' + (o.colour || '000000'); ctx.fillText(o.str, o.x, o.base);
        if (o.link && o.w) ctx.fillRect(o.x, o.base + o.size * 0.12, o.w, Math.max(0.5, o.size * 0.06)); }
    }
    ctx.restore();
  }
  function ph(ctx, o, label){ ctx.fillStyle = '#eef1f5'; ctx.fillRect(o.x, o.y, o.w, o.h); ctx.strokeStyle = '#9aa5b1'; ctx.lineWidth = 1; ctx.strokeRect(o.x, o.y, o.w, o.h);
    ctx.fillStyle = '#52606d'; ctx.font = `${Math.max(10, Math.min(24, o.h / 6))}px sans-serif`; ctx.textAlign = 'center'; ctx.fillText(label, o.x + o.w / 2, o.y + o.h / 2); ctx.textAlign = 'start'; }

  return {
    numPages: pages.length, docx: true, pages, title, lang, styles, nums, zip, buf, flowCount: idx,
    async getPage(i){ const p = pages[i - 1]; return {
      getViewport: ({scale = 1, offsetX = 0, offsetY = 0} = {}) => ({width: p.w * scale, height: p.h * scale, scale, offsetX, offsetY}),
      render: ({canvasContext, viewport}) => { let cancelled = false; const promise = Promise.resolve().then(() => { if (!cancelled) draw(canvasContext, p, viewport); }); return {promise, cancel(){ cancelled = true; }}; }}; },
    async getMetadata(){ return {info: {Title: title, Language: lang}}; },
  };
}
window.DOCX = {open, readZip};
})();
