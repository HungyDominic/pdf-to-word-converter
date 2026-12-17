{
const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const P = window.pdfjsLib;
P.GlobalWorkerOptions.workerSrc = 'lib/pdf.worker.min.js';

/* Block types. To add PowerPoint later, a new "source" only has to fill state.pages
   with {w,h,items,images} and a render() function; everything below stays the same. */
const KINDS = {
  h1:{label:'Heading 1', short:'H1', c:'#c0392b'},
  h2:{label:'Heading 2', short:'H2', c:'#b84a00'},
  h3:{label:'Heading 3', short:'H3', c:'#9a6b00'},
  p:{label:'Paragraph', short:'P', c:'#1f6fb2'},
  ul:{label:'Bulleted list', short:'List', c:'#6c3fb5'},
  ol:{label:'Numbered list', short:'1. List', c:'#8e2f8e'},
  table:{label:'Table', short:'TABLE', c:'#00796b'},
  img:{label:'Image', short:'IMG', c:'#1e7a46'},
  notes:{label:'Notes (footnotes or endnotes)', short:'NOTES', c:'#795548'},
  poem:{label:'Poem (keeps lines and stanzas)', short:'POEM', c:'#ad1457'},
  math:{label:'Math formula', short:'MATH', c:'#0d47a1'},
  field:{label:'Form field (fillable)', short:'FIELD', c:'#e8590c'},
};
const BULLET = /^\s*([•◦▪▫●○■□‣⁃∙·\-–—*]||||)\s*/;
const NUMBER = /^\s*(\(?\d{1,3}[.)]|\(?[a-zA-Z][.)]|\(?[ivxIVX]{1,4}[.)])\s+/;

const MARKER = /^\s*([•◦▪▫●○■□‣⁃∙·\-–—*]|\uf0b7|\uf0a7|\uf076|\uf0d8|\(?\d{1,3}[.)]|\(?[a-zA-Z][.)])\s*$/;
const state = {doc:null, name:'', title:'', pages:[], cur:0, sel:null, mode:'select', ordering:null, zoom:1, body:11};
if (/[?&]debug/.test(location.search)) window.__st = state; // for testing only
const hist = {undo:[], redo:[]};
let uid = 1;

/* ---------- loading ---------- */
const fileIn = $('#file');
$('#openBtn').onclick = $('#dropOpen').onclick = () => fileIn.click();
fileIn.onchange = () => { const fs = [...fileIn.files]; if (fs.length) openFiles(fs); fileIn.value=''; };
// picture files become a scanned PDF first (one page per picture); several pictures chosen together make one document
function openFiles(fs){
  state.srcPath = fs.length === 1 && desk && desk.pathFor ? desk.pathFor(fs[0]) : '';
  const pics = fs.filter(f => ImgPDF.isImage(f.name, f.type));
  if (pics.length && pics.length === fs.length) return loadImages(pics);
  const f = fs.find(f => /pdf$/i.test(f.type) || /\.(pdf|pptx?|docx?)$/i.test(f.name)) || (pics.length ? null : fs[0]);
  if (f) loadFile(f); else loadImages(pics);
}
async function loadImages(fs){
  $('#drop').hidden = false; $('#pageArea').hidden = true;
  try { const r = await ImgPDF.make(fs, setLoad); await loadBuffer(r.bytes.buffer, r.name, true); }
  catch (e) { console.error(e); setLoad('This picture could not be opened. It may be damaged, or in a kind of picture file the browser cannot read. PNG, JPEG, GIF, WebP, BMP and TIFF files work.'); }
}
$('#sampleBtn').onclick = async () => { state.srcPath = '';
  try { const r = await fetch('sample.pdf'); if(!r.ok) throw 0; loadBuffer(await r.arrayBuffer(), 'Sample report.pdf'); }
  catch { setLoad('The sample could not be loaded here. Choose your own PDF instead.'); }
};
$('#sampleDeckBtn').onclick = async () => { state.srcPath = '';
  try { const r = await fetch('sample-pptx.txt'); if(!r.ok) throw 0; // the sample deck, stored as base64 text
    const b = atob((await r.text()).trim()), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i);
    loadBuffer(u.buffer, 'Sample slides.pptx'); }
  catch { setLoad('The sample could not be loaded here. Choose your own file instead.'); }
};
let dragDepth = 0;
addEventListener('dragenter', e => { if ([...(e.dataTransfer?.types||[])].includes('Files')) { e.preventDefault(); dragDepth++; document.body.classList.add('dragging'); } });
addEventListener('dragleave', () => { if (--dragDepth <= 0) { dragDepth = 0; document.body.classList.remove('dragging'); } });
addEventListener('dragover', e => e.preventDefault());
addEventListener('drop', e => {
  e.preventDefault(); dragDepth = 0; document.body.classList.remove('dragging');
  const fs = [...(e.dataTransfer?.files||[])], ok = fs.filter(f => /pdf$/i.test(f.type) || /\.(pdf|pptx?|docx)$/i.test(f.name) || ImgPDF.isImage(f.name, f.type));
  if (ok.length) openFiles(ok); else setLoad('That file is not a PDF, a Word (.docx) file, a PowerPoint (.pptx) file or a picture. Older .ppt and .doc files need saving as .pptx or .docx first.');
});
function setLoad(t, frac){ $('#loadStatus').textContent = t;
  const bar = $('#loadBar'); if (!bar) return; bar.hidden = !t || /could not|not a PDF|older \.ppt|damaged|password/i.test(t);
  bar.classList.toggle('ind', frac == null); $('#loadFill').style.width = frac == null ? '' : Math.round(frac * 100) + '%'; }
async function loadFile(f){ loadBuffer(await f.arrayBuffer(), f.name); }

async function loadBuffer(buf, name, fromPics = false){
  $('#drop').hidden = false; $('#pageArea').hidden = true;
  setLoad('Opening ' + name + '…');
  // pdf.js takes the bytes away, so Recent files keeps its own copy (a browser only; the installed app reopens from disk)
  const size0 = buf.byteLength, copy0 = !state.srcPath && size0 <= 60e6 && !/^Sample (report|slides)/.test(name) ? buf.slice(0) : null;
  try {
    const head = new Uint8Array(buf.slice(0, 4)), isZip = head[0] === 0x50 && head[1] === 0x4b;
    if (/\.ppt$/i.test(name) && !isZip) throw new Error('old ppt');
    if (/\.doc$/i.test(name) && !isZip) throw new Error('old doc');
    const isDocx = isZip && (/\.docx$/i.test(name) || !!(await DOCX.readZip(buf.slice(0))).file('word/document.xml'));
    const doc = isDocx ? await DOCX.open(buf.slice(0), setLoad) : isZip ? await PPTX.open(buf, setLoad) : await P.getDocument({data: new Uint8Array(buf), fontExtraProperties: true}).promise;
    wvImgs.forEach(u => URL.revokeObjectURL(u)); wvImgs.clear();
    state.doc = doc; state.name = name; state.pages = []; state.cur = 0; state.sel = null; state.ordering = null; state.slides = !!doc.pptx; state.docx = !!doc.docx;
    hist.undo = []; hist.redo = []; pn.segs = []; pn.first = 1; pn.broken = false;
    let title = '';
    let pdfLang = null;
    try { const m = await doc.getMetadata(); title = (m.info && m.info.Title) || ''; pdfLang = langFromPdf(m.info && m.info.Language); } catch {}
    if (pdfLang) setDocLang(pdfLang, false);
    if (doc.docx) state.pages = doc.pages;
    else if (doc.pptx) { // no title in the file: the first slide's title is the best guess
      const t = doc.pages[0]?.shapes.find(s => s.type === 'text' && /title/i.test(s.ph || ''));
      if (!title.trim() && t) title = t.paras.map(p => p.text).join(' ');
      state.pages = doc.pages;
    } else for (let i = 0; i < doc.numPages; i++) {
      setLoad(`Reading page ${i+1} of ${doc.numPages}…`, i / doc.numPages);
      state.pages.push(await parsePage(i));
    }
    state.title = title.trim() || name.replace(/ and \d+ more$/, '').replace(/\.(pdf|pptx|docx|png|jpe?g|jfif|gif|webp|bmp|tiff?)$/i, '');
    document.body.classList.toggle('slides', state.slides);
    $('#fileName').textContent = name; $('#fileName').title = name; $('#fileName').hidden = false;
    $('#spkRow').hidden = !state.slides;
    $('#pageBreaksTxt').textContent = state.slides ? 'Start each slide on a new Word page' : state.docx ? 'Start each page on a new Word page' : 'Start each PDF page on a new Word page';
    state.body = bodySize();
    // Pages open with no blocks: tag them by hand, or with Auto tag page / Auto tag all pages.
    state.pages.forEach(pg => { pg.regions = []; pg.scanned = pg.items.length < 3 && pg.images.some(im => area(im) > pg.w * pg.h * 0.6); });
    $('#drop').hidden = true; $('#pageArea').hidden = false; $('#toolbar').hidden = false; $('#side').hidden = false;
    $('#exportBtn').disabled = false;
    setLoad('');
    if (fromPics) say(`Opened as ${state.pages.length} scanned page${state.pages.length > 1 ? 's' : ''}. Use Read text (OCR) to turn the picture into text.`);
    offerRestore('pdf2word:' + name + ':' + buf.byteLength);
    ocrRestore('pdf2word:' + name + ':' + buf.byteLength);
    await showPage(0);
    saveMark(false);
    recentAdd(name, size0, copy0, state.srcPath || '', 'pdf2word:' + name + ':' + buf.byteLength).catch(e => console.warn('recent', e));
    if (!tourDone() && (!/[?&]debug/.test(location.search) || /[?&]tour/.test(location.search))) setTimeout(() => startTour(), 700); // tests use ?debug and skip the tour
  } catch (err) {
    console.error(err);
    setLoad(/\.docx?$/i.test(name) ? (err && err.message === 'old doc' ? 'This is an older .doc file. Open it in Word and use Save As, Word Document (.docx), then drop the .docx here.'
      : 'This Word file could not be opened. It may be damaged or protected with a password.') : /\.pptx?$/i.test(name) ? (err && err.message === 'old ppt' ? 'This is an older .ppt file. Open it in PowerPoint and use Save As, PowerPoint Presentation (.pptx), then drop the .pptx here.'
      : 'This PowerPoint file could not be opened. It may be damaged or protected with a password.') : 'This PDF could not be opened. It may be damaged or password protected.');
  }
}

/* ---------- reading one page ---------- */
async function parsePage(n){
  const page = await state.doc.getPage(n+1);
  const vp = page.getViewport({scale:1});
  const ops = await page.getOperatorList();
  const tc = await page.getTextContent({disableCombineTextItems: true});
  const bold = {};
  const isBold = fn => {
    if (fn in bold) return bold[fn];
    let b = false;
    try { const f = page.commonObjs.get(fn); b = !!(f && (f.bold || f.black || /bold|black|heavy|semibold|demi/i.test(f.name||''))); } catch {}
    return bold[fn] = b;
  };
  // math fonts: symbols with no text mapping get their real character from the font's glyph names (′, ≠, ∗ …)
  const fonts = {}, fontOf = fn => fn in fonts ? fonts[fn] : (fonts[fn] = (() => { try { return page.commonObjs.get(fn); } catch { return null; } })());
  const items = [];
  for (const it of tc.items) {
    if (it.str && window.MathRead) it.str = MathRead.fixText(it.str, fontOf(it.fontName));
    if (!it.str || !it.str.trim()) continue;
    const t = P.Util.transform(vp.transform, it.transform);
    const size = Math.hypot(t[2], t[3]) || it.height || 10;
    const w = it.width * vp.scale;
    const dl = Math.hypot(t[0], t[1]) || 1, dx = t[0] / dl, dy = t[1] / dl, ang = Math.atan2(dy, dx);
    const item = {str: it.str, x: t[4], base: t[5], y: t[5] - size*0.88, w, h: size*1.12, size, bold: isBold(it.fontName), ang, ox: t[4], oy: t[5], fn: it.fontName};
    { const f = fontOf(it.fontName); if (window.MathRead && MathRead.isMathFont(f?.name)) item.mf = true; if (f && (f.italic || /Ital|Oblique|-It\b/i.test(f.name || ''))) item.it = true; }
    if (it.dir === 'rtl') item.rtl = true;
    if (Math.abs(ang) > 0.03) { // angled text: its box is the bounds of the turned rectangle
      const ux = t[2] / size, uy = t[3] / size, cs = [];
      for (const a of [0, w]) for (const b of [-0.2 * size, 0.9 * size]) cs.push([t[4] + dx * a + ux * b, t[5] + dy * a + uy * b]);
      item.x = Math.min(...cs.map(c => c[0])); item.y = Math.min(...cs.map(c => c[1]));
      item.w = Math.max(...cs.map(c => c[0])) - item.x; item.h = Math.max(...cs.map(c => c[1])) - item.y;
    }
    items.push(item);
  }
  // display formulas, found from the fonts and layout of the glyphs (mathread.js)
  let mathZones = [];
  try { if (window.MathRead) { const md = await MathRead.pageData(page, ops); mathZones = MathRead.zones(md); if (mathCache.doc !== state.doc) { mathCache.clear(); mathCache.doc = state.doc; } mathCache.set(n, Promise.resolve(md)); } } catch (e) { console.warn('math zones', e); }
  return {n, w: vp.width, h: vp.height, items, images: findImages(ops, vp), rules: findRules(ops, vp), regions: [], fields: await readFields(page, vp), mathZones};
}

/* Ruling lines (table borders and cell dividers) drawn as vector paths. */
function findRules(ops, vp){
  const O = P.OPS, U = P.Util;
  let ctm = [1,0,0,1,0,0]; const stack = []; const h = [], v = [], circ = [];
  const strokes = new Set([O.stroke, O.closeStroke, O.fillStroke, O.eoFillStroke, O.closeFillStroke, O.closeEOFillStroke]);
  const pt = (x, y) => { const m = U.transform(vp.transform, ctm); return [m[0]*x + m[2]*y + m[4], m[1]*x + m[3]*y + m[5]]; };
  const seg = (a, b) => {
    if (Math.abs(a[1] - b[1]) < 1.5 && Math.abs(a[0] - b[0]) > 8) h.push({y: (a[1] + b[1]) / 2, x0: Math.min(a[0], b[0]), x1: Math.max(a[0], b[0])});
    else if (Math.abs(a[0] - b[0]) < 1.5 && Math.abs(a[1] - b[1]) > 8) v.push({x: (a[0] + b[0]) / 2, y0: Math.min(a[1], b[1]), y1: Math.max(a[1], b[1])});
  };
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i], a = ops.argsArray[i];
    if (fn === O.save) stack.push(ctm.slice());
    else if (fn === O.restore) ctm = stack.pop() || [1,0,0,1,0,0];
    else if (fn === O.transform) ctm = U.transform(ctm, a);
    else if (fn === O.paintFormXObjectBegin) { stack.push(ctm.slice()); if (a && a[0]) ctm = U.transform(ctm, a[0]); }
    else if (fn === O.paintFormXObjectEnd) ctm = stack.pop() || ctm;
    else if (fn === O.constructPath) {
      const sub = a[0], args = a[1]; let k = 0, curP = null, start = null;
      { // small round shapes (circles drawn with curves) are radio buttons on printed forms
        let curves = 0, q = 0; const xs = [], ys = []; for (const op of sub) { const n = op === O.rectangle ? 4 : op === O.moveTo || op === O.lineTo ? 2 : op === O.curveTo ? 6 : op === O.curveTo2 || op === O.curveTo3 ? 4 : 0; if (op === O.curveTo || op === O.curveTo2 || op === O.curveTo3) curves++;
          if (op !== O.rectangle) for (let j = 0; j < n; j += 2) { const pp = pt(args[q + j], args[q + j + 1]); xs.push(pp[0]); ys.push(pp[1]); } q += n; }
        if (curves >= 3 && xs.length) { const bx = Math.min(...xs), by = Math.min(...ys), bw = Math.max(...xs) - bx, bh = Math.max(...ys) - by; if (bw >= 5 && bw <= 22 && Math.abs(bw - bh) < 2.5 && !circ.some(c => Math.abs(c.x - bx) < 1 && Math.abs(c.y - by) < 1)) circ.push({x: bx, y: by, w: bw, h: bh}); }
      }
      const stroked = strokes.has(ops.fnArray[i + 1]);
      // a clipping box (re W n) is never drawn, so it is not a table line
      if ([O.clip, O.eoClip, O.endPath].includes(ops.fnArray[i + 1])) continue;
      for (const op of sub) {
        if (op === O.rectangle) {
          const x = args[k++], y = args[k++], w = args[k++], hh = args[k++];
          const c = [pt(x, y), pt(x + w, y), pt(x + w, y + hh), pt(x, y + hh)];
          const xs = c.map(q => q[0]), ys = c.map(q => q[1]);
          const bw = Math.max(...xs) - Math.min(...xs), bh = Math.max(...ys) - Math.min(...ys);
          if (bh < 2.5 && bw > 8) h.push({y: (Math.max(...ys) + Math.min(...ys)) / 2, x0: Math.min(...xs), x1: Math.max(...xs)});
          else if (bw < 2.5 && bh > 8) v.push({x: (Math.max(...xs) + Math.min(...xs)) / 2, y0: Math.min(...ys), y1: Math.max(...ys)});
          else if (bw > 8 && bh > 8 && (stroked || bw < vp.width * 0.95)) { seg(c[0], c[1]); seg(c[1], c[2]); seg(c[2], c[3]); seg(c[3], c[0]); }
        } else if (op === O.moveTo) { curP = start = pt(args[k], args[k+1]); k += 2; }
        else if (op === O.lineTo) { const q = pt(args[k], args[k+1]); k += 2; if (curP) seg(curP, q); curP = q; }
        else if (op === O.curveTo) { curP = pt(args[k+4], args[k+5]); k += 6; }
        else if (op === O.curveTo2 || op === O.curveTo3) { curP = pt(args[k+2], args[k+3]); k += 4; }
        else if (op === O.closePath) { if (curP && start) seg(curP, start); curP = start; }
      }
    }
  }
  return {h, v, c: circ};
}

function findImages(ops, vp){
  const O = P.OPS, U = P.Util;
  let ctm = [1,0,0,1,0,0]; const stack = []; const out = [];
  const paint = new Set([O.paintImageXObject, O.paintInlineImageXObject, O.paintImageMaskXObject, O.paintJpegXObject].filter(v => v !== undefined));
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i], a = ops.argsArray[i];
    if (fn === O.save) stack.push(ctm.slice());
    else if (fn === O.restore) ctm = stack.pop() || [1,0,0,1,0,0];
    else if (fn === O.transform) ctm = U.transform(ctm, a);
    else if (fn === O.paintFormXObjectBegin) { stack.push(ctm.slice()); if (a && a[0]) ctm = U.transform(ctm, a[0]); }
    else if (fn === O.paintFormXObjectEnd) ctm = stack.pop() || ctm;
    else if (paint.has(fn)) {
      const m = U.transform(vp.transform, ctm);
      const xs = [m[4], m[0]+m[4], m[2]+m[4], m[0]+m[2]+m[4]], ys = [m[5], m[1]+m[5], m[3]+m[5], m[1]+m[3]+m[5]];
      const b = {x: Math.min(...xs), y: Math.min(...ys)}; b.w = Math.max(...xs) - b.x; b.h = Math.max(...ys) - b.y;
      // clip to page
      const x2 = Math.min(vp.width, b.x + b.w), y2 = Math.min(vp.height, b.y + b.h);
      b.x = Math.max(0, b.x); b.y = Math.max(0, b.y); b.w = x2 - b.x; b.h = y2 - b.y;
      if (b.w > 14 && b.h > 14) out.push(b);
    }
  }
  // merge overlapping pieces (tiled or masked images)
  for (let again = true; again;) {
    again = false;
    for (let i = 0; i < out.length && !again; i++) for (let j = i+1; j < out.length; j++) {
      if (overlapArea(out[i], out[j]) > 0.5 * Math.min(area(out[i]), area(out[j])) || touching(out[i], out[j])) {
        out[i] = union(out[i], out[j]); out.splice(j, 1); again = true; break;
      }
    }
  }
  return out;
}

/* ---------- geometry ---------- */
const area = b => b.w * b.h;
const union = (a, b) => { const x = Math.min(a.x, b.x), y = Math.min(a.y, b.y); return {x, y, w: Math.max(a.x+a.w, b.x+b.w) - x, h: Math.max(a.y+a.h, b.y+b.h) - y}; };
const overlapArea = (a, b) => Math.max(0, Math.min(a.x+a.w, b.x+b.w) - Math.max(a.x, b.x)) * Math.max(0, Math.min(a.y+a.h, b.y+b.h) - Math.max(a.y, b.y));
const touching = (a, b) => { const g = 1.5; return a.x <= b.x+b.w+g && b.x <= a.x+a.w+g && a.y <= b.y+b.h+g && b.y <= a.y+a.h+g && overlapArea({x:a.x-g,y:a.y-g,w:a.w+2*g,h:a.h+2*g}, b) > 0 && (Math.abs(a.x-b.x) < g && Math.abs(a.w-b.w) < g || Math.abs(a.y-b.y) < g && Math.abs(a.h-b.h) < g); };
const center = b => [b.x + b.w/2, b.y + b.h/2];
const inPoly = (p, poly) => { let c = false; for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) { const [xi, yi] = poly[i], [xj, yj] = poly[j]; if ((yi > p[1]) !== (yj > p[1]) && p[0] < (xj - xi) * (p[1] - yi) / (yj - yi) + xi) c = !c; } return c; };
const inShape = (p, r) => r.poly ? inPoly(p, r.poly) : (p[0] >= r.x && p[0] <= r.x + r.w && p[1] >= r.y && p[1] <= r.y + r.h);
const polyBox = poly => { const xs = poly.map(p => p[0]), ys = poly.map(p => p[1]), x = Math.min(...xs), y = Math.min(...ys); return {x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y}; };
/* Text in reading order. Angled text is turned level first, so its lines still read in order. */
function orderedText(its){
  const rot = its.filter(i => Math.abs(i.ang || 0) > 0.05);
  if (rot.length > its.length / 2) {
    const a = rot.map(i => i.ang).sort((p, q) => p - q)[rot.length >> 1], c = Math.cos(-a), s = Math.sin(-a);
    its = its.map(i => { const x = i.ox * c - i.oy * s, base = i.ox * s + i.oy * c; return {...i, x, base, y: base - i.size * 0.88, h: i.size * 1.12}; });
  }
  return cut(toBlocks(toLines(its))).map(b => joinLines(b.lines)).join('\n\n');
}
const inside = (pt, b) => pt[0] >= b.x && pt[0] <= b.x+b.w && pt[1] >= b.y && pt[1] <= b.y+b.h;

/* ---------- text into lines and blocks ---------- */
/* superscript note numbers (raised, smaller) belong to the line below them, not to a line of their own */
const SUPRE = /^\s*[\d,\-–*∗†‡§.;:]+\s*$/; // a raised full stop can come with the number
/* math scripts: a small piece raised or lowered right after a letter in a formula (τᵢ, x², U′, τ*) is written with Unicode
   script characters, so the text keeps it and the Word export can turn it into a real equation */
const SCRIPTRE = /^[\p{L}\d′″‴*∗+\-−=()]{1,6}$/u;
const SUPCH = {'0':'⁰','1':'¹','2':'²','3':'³','4':'⁴','5':'⁵','6':'⁶','7':'⁷','8':'⁸','9':'⁹','+':'⁺','-':'⁻','−':'⁻','=':'⁼','(':'⁽',')':'⁾',
  a:'ᵃ',b:'ᵇ',c:'ᶜ',d:'ᵈ',e:'ᵉ',f:'ᶠ',g:'ᵍ',h:'ʰ',i:'ⁱ',j:'ʲ',k:'ᵏ',l:'ˡ',m:'ᵐ',n:'ⁿ',o:'ᵒ',p:'ᵖ',r:'ʳ',s:'ˢ',t:'ᵗ',u:'ᵘ',v:'ᵛ',w:'ʷ',x:'ˣ',y:'ʸ',z:'ᶻ',
  A:'ᴬ',B:'ᴮ',D:'ᴰ',E:'ᴱ',G:'ᴳ',H:'ᴴ',I:'ᴵ',J:'ᴶ',K:'ᴷ',L:'ᴸ',M:'ᴹ',N:'ᴺ',O:'ᴼ',P:'ᴾ',R:'ᴿ',T:'ᵀ',U:'ᵁ',V:'ⱽ',W:'ᵂ',α:'ᵅ',β:'ᵝ',γ:'ᵞ',δ:'ᵟ',ε:'ᵋ',θ:'ᶿ',φ:'ᵠ',χ:'ᵡ',
  '′':'′','″':'″','‴':'‴','*':'∗','∗':'∗'};
const SUBCH = {'0':'₀','1':'₁','2':'₂','3':'₃','4':'₄','5':'₅','6':'₆','7':'₇','8':'₈','9':'₉','+':'₊','-':'₋','−':'₋','=':'₌','(':'₍',')':'₎',
  a:'ₐ',e:'ₑ',h:'ₕ',i:'ᵢ',j:'ⱼ',k:'ₖ',l:'ₗ',m:'ₘ',n:'ₙ',o:'ₒ',p:'ₚ',r:'ᵣ',s:'ₛ',t:'ₜ',u:'ᵤ',v:'ᵥ',x:'ₓ',β:'ᵦ',γ:'ᵧ',ρ:'ᵨ',φ:'ᵩ',χ:'ᵪ'};
// back from a script character to what it stands for (a prime stays a prime)
const SUPBACK = {}, SUBBACK = {};
for (const [k, v] of Object.entries(SUPCH)) if (!/[′″‴∗]/.test(v) && !(v in SUPBACK)) SUPBACK[v] = k;
for (const [k, v] of Object.entries(SUBCH)) if (!(v in SUBBACK)) SUBBACK[v] = k;
const SUPCLS = Object.keys(SUPBACK).join(''), SUBCLS = Object.keys(SUBBACK).join('');
const scriptOf = (str, map) => { let o = ''; for (const c of str) { if (map[c] == null) return null; o += map[c]; } return o; };
// is this piece the end of a formula a script can hang on? (a letter, Greek letter, closing bracket or prime, in a math or italic font)
// a short name in capitals (MVP) only takes letters, or a power stacked over a subscript (MVP⁰ᵢ), so a note number after an italic word stays a note
const mathHost = (h, s, items) => { const end = h.str.trimEnd(), last = [...end].pop() || '';
  if (!/[\p{L})′″∗]/u.test(last) || /^[.;:,]/.test(s.str.trim())) return false;
  if (h.mf || s.mf || h.it && /(^|[^\p{L}])\p{L}$|[)′″]$/u.test(end)) return true;
  if (!h.it || !/(^|[^\p{L}])[A-Z]{2,4}$/.test(end)) return false;
  return !/\d/.test(s.str) || items.some(o => o !== s && o.size < h.size * 0.85 && Math.abs(o.x - s.x) < s.size * 0.6 && Math.abs(o.base - s.base) > s.size * 0.5); };
function markSups(items){
  const small = items.filter(s => !s.ang && (SUPRE.test(s.str) || s.str.trim().length <= 8));
  if (!small.length) return items;
  const out = items.slice();
  for (const s of small) {
    let best = null, bd = 1e9, low = null, ld = 1e9;
    for (const h of items) {
      if (h === s || h.size < s.size * 1.15 || !/\S/.test(h.str)) continue;
      const after = s.x - (h.x + h.w), before = h.x - (s.x + s.w), lift = h.base - s.base;
      if (lift >= h.size * 0.15 && lift <= h.size * 0.75) {
        const d = after >= -h.size * 0.3 && after <= h.size * 1.2 ? Math.abs(after) : before >= -1 && before <= h.size * 1.5 ? Math.abs(before) + 0.5 : null;
        if (d !== null && d < bd) { bd = d; best = h; }
      } else if (-lift >= h.size * 0.06 && -lift <= h.size * 0.5 && after >= -h.size * 0.5 && after <= h.size * 0.35 && Math.abs(after) < ld) { ld = Math.abs(after); low = h; }
    }
    const t = s.str.trim(), k = out.indexOf(s);
    // a power, prime or star on a formula: a script character (x², U′, τ∗), not a note number
    if (best && best.x < s.x && mathHost(best, s, items)) { const sc = scriptOf(t, SUPCH); if (sc) { out[k] = {...s, base: best.base, msc: sc, hostSize: best.size, host: best}; continue; } }
    if (best && SUPRE.test(s.str)) { out[k] = {...s, base: best.base, sup: true, hostSize: best.size, host: best, before: !(s.x >= best.x + best.w - best.size * 0.3)}; continue; }
    // a subscript: lowered and smaller, right after a letter of a formula (τᵢ, x₁)
    if (low && mathHost(low, s, items)) { const sc = scriptOf(t, SUBCH); if (sc) { out[k] = {...s, base: low.base, msc: sc, hostSize: low.size, host: low}; continue; } }
    // a limit or other small piece set under the end of a word in a sentence (lim with MVP↓0 under it) stays on that word's line
    if (!SUPRE.test(s.str)) { const under = items.find(h => h !== s && h.size >= s.size * 1.2 && /\S/.test(h.str) && s.base - h.base > h.size * 0.15 && s.base - h.base < h.size * 0.9 && s.x >= h.x + h.w - h.size * 1.5 && s.x <= h.x + h.w + h.size * 2.5);
      if (under) out[k] = {...s, base: under.base, hostSize: under.size, host: under}; }
  }
  return out;
}
// "3,4" → [^3][^4], "5–7" → [^5][^6][^7]: one token per note
const supTokens = str => str.trim().split(/\s*,\s*/).filter(Boolean).flatMap(p => { const m = p.match(/^(\d+)[\-–](\d+)$/);
  if (m && +m[2] > +m[1] && +m[2] - +m[1] < 30) { const o = []; for (let n = +m[1]; n <= +m[2]; n++) o.push(n); return o; } return [p]; }).map(n => `[^${n}]`).join('');
function toLines(items, gs = []){
  items = markSups(items);
  const sorted = items.slice().sort((a, b) => a.base - b.base);
  const rows = [];
  for (const it of sorted) {
    const r = rows[rows.length-1];
    if (r && Math.abs(it.base - r.base) < Math.max(2, Math.min(it.hostSize || it.size, r.size) * 0.45)) r.items.push(it); // a raised or lowered script goes by the size of what it hangs on
    else rows.push({base: it.base, size: it.size, items: [it]});
  }
  const lines = [];
  for (const r of rows) {
    r.items.sort((a, b) => a.x - b.x);
    let cur = null;
    for (const it of r.items) {
      const gap = cur ? it.x - cur.right : 0;
      const markerOnly = cur && MARKER.test(cur.items.map(i => i.str).join(''));
      if (!cur || (gap > Math.max(it.size, cur.size) * 1.1 && !(markerOnly && gap < it.size * 4)) || gs.length && acrossGutter(gs, cur.right, it.x, r.items)) { cur = {items: [], right: it.x, size: it.size}; lines.push(cur); }
      cur.items.push(it); cur.right = Math.max(cur.right, it.x + it.w);
    }
  }
  return lines.map(l => {
    let text = '', prev = null;
    // right-to-left text (Arabic, Hebrew) reads from the right edge
    const rtl = l.items.filter(i => i.rtl || (i.ocr && i.ocr.rtl)).length > l.items.length / 2;
    for (const it of rtl ? l.items.slice().reverse() : l.items) {
      if (prev) {
        const gap = rtl ? prev.x - (it.x + it.w) : it.x - (prev.x + prev.w);
        if ((gap > it.size * 0.12 && !(it.ocr && it.ocr.cjk)) || (it.ocr && prev.ocr && it.ocr.ln === prev.ocr.ln && !it.ocr.cjk)) { if (!/\s$/.test(text) && !/^\s/.test(it.str)) text += ' '; }
      }
      if (it.msc) { text = text.replace(/\s+$/, '') + it.msc; prev = it; continue; }
      if (it.sup) { text = text.replace(/\s+$/, ''); const m = it.str.trim().match(/^([.;:,]*)(.*?)([.;:,]*)$/); text += m[1] + (/[\d*†‡§]/.test(m[2]) ? supTokens(m[2]) : m[2]) + m[3]; prev = it; continue; }
      text += it.str; prev = it;
    }
    const main = l.items.some(i => !i.sup && !i.msc) ? l.items.filter(i => !i.sup && !i.msc) : l.items; // raised note numbers do not count towards the line's size
    const sizes = main.map(i => i.size), chars = main.reduce((s, i) => s + i.str.length, 0);
    const size = main.reduce((s, i) => s + i.size * i.str.length, 0) / Math.max(1, chars);
    const x = Math.min(...l.items.map(i => i.x)), y = Math.min(...main.map(i => i.y));
    const bottom = Math.max(...main.map(i => i.y + i.h));
    if (window.MathRead) text = MathRead.fixNot(text);
    text = fixAccents(text);
    return {text: text.replace(/\s+/g, ' ').trim(), x, y, w: l.right - x, h: bottom - y, size, maxSize: Math.max(...sizes),
      bold: main.filter(i => i.bold).reduce((s, i) => s + i.str.length, 0) > chars * 0.6};
  }).filter(l => l.text);
}

/* Justified text can stretch the spaces in a line so far that its words look like separate pieces.
   Pieces on the same row are joined again when a nearby line of the same size spans all of them. */
function mergeJustified(lines, gs = []){
  lines = lines.slice().sort((a, b) => a.y - b.y || a.x - b.x);
  const out = [];
  for (const ln of lines) {
    const prev = out[out.length - 1];
    if (prev && Math.abs(ln.y - prev.y) < Math.min(ln.h, prev.h) * 0.4 && Math.abs(ln.size - prev.size) < prev.size * 0.12) {
      const gap = ln.x - (prev.x + prev.w), x0 = prev.x, x1 = ln.x + ln.w;
      const covered = gap > 0 && gap < ln.size * 2.2 && !acrossGutter(gs, prev.x + prev.w, ln.x) && lines.some(o => o !== ln && o !== prev && Math.abs(o.size - ln.size) < ln.size * 0.12
        && Math.abs(o.y - ln.y) < ln.size * 3.5 && Math.abs(o.y - ln.y) > ln.h * 0.4 && o.x <= x0 + ln.size && o.x + o.w >= x1 - ln.size);
      if (covered) {
        out[out.length - 1] = {...prev, text: prev.text + ' ' + ln.text, w: x1 - x0, h: Math.max(prev.y + prev.h, ln.y + ln.h) - Math.min(prev.y, ln.y),
          maxSize: Math.max(prev.maxSize, ln.maxSize), bold: prev.bold && ln.bold || (prev.bold || ln.bold) && (prev.bold ? prev.w : ln.w) > (x1 - x0) * 0.6};
        continue;
      }
    }
    out.push(ln);
  }
  return out;
}
/* ---------- page layout: columns, big first letters, repeated page clutter ---------- */
/* The blank strip between two columns of text: few rows of text cross it, and there is text on both sides.
   Lines are never joined across it (a full-width line, such as a title or abstract, crosses it and is left alone). */
function gutters(pg){
  if (pg.gutters && pg.gutters.n === pg.items.length) return pg.gutters.list;
  const its = pg.items.filter(i => !i.ang && i.str.trim());
  let list = [];
  if (its.length >= 40) {
    const W = Math.ceil(pg.w), rows = new Map();
    for (const i of its) { const k = Math.round(i.base); if (!rows.has(k)) rows.set(k, []); rows.get(k).push(i); }
    const cov = new Uint16Array(W + 1);
    for (const r of rows.values()) { const hit = new Uint8Array(W + 1); for (const i of r) for (let x = Math.max(0, Math.floor(i.x)); x <= Math.min(W, Math.ceil(i.x + i.w)); x++) hit[x] = 1; for (let x = 0; x <= W; x++) cov[x] += hit[x]; }
    const top = Math.max(...cov.slice(Math.floor(W * 0.1), Math.ceil(W * 0.9)));
    let s = -1;
    for (let x = Math.floor(W * 0.25); x <= Math.ceil(W * 0.75) + 1; x++) {
      const low = x <= Math.ceil(W * 0.75) && cov[x] <= top * 0.3;
      if (low && s < 0) s = x;
      else if (!low && s >= 0) { if (x - s >= 6) list.push({x0: s, x1: x}); s = -1; }
    }
    // real text on both sides, and the strip is emptier than a word space anywhere in a column
    list = list.filter(g => { const L = its.filter(i => i.x + i.w <= g.x0 + 1).length, R = its.filter(i => i.x >= g.x1 - 1).length; return L > its.length * 0.2 && R > its.length * 0.2; });
    if (list.length > 1) list = [list.sort((a, b) => (b.x1 - b.x0) - (a.x1 - a.x0))[0]];
  }
  pg.gutters = {n: pg.items.length, list};
  return list;
}
// is there a column gap between x0 and x1 on this row? (a piece that covers the gap means the row runs across both columns)
const acrossGutter = (gs, x0, x1, row) => gs.some(g => x0 <= g.x0 + 2 && x1 >= g.x1 - 2 && !(row && row.some(i => i.x < g.x1 - 1 && i.x + i.w > g.x0 + 1)));
/* A big first letter (a drop cap) set beside the first lines of a paragraph joins the word it starts: "T" + "his article" = "This article" */
function joinDropCaps(items){
  const sizes = items.filter(i => i.str.trim().length > 3).map(i => i.size).sort((a, b) => a - b), body = sizes[sizes.length >> 1] || 10;
  const caps = items.filter(i => !i.ang && /^\p{Lu}$/u.test(i.str.trim()) && i.size >= body * 1.8);
  if (!caps.length) return items;
  let out = items.slice();
  for (const c of caps) {
    const right = c.x + c.w;
    const t = out.filter(i => i !== c && !i.ang && i.size < c.size * 0.7 && i.x >= right - 2 && i.x - right < body * 1.5 && i.y >= c.y - body * 0.6 && i.y < c.y + body * 0.9)
      .sort((a, b) => a.y - b.y || a.x - b.x)[0];
    if (!t) continue;
    out = out.filter(i => i !== c);
    out[out.indexOf(t)] = {...t, str: c.str.trim() + t.str.replace(/^\s+/, ''), x: c.x, w: t.x + t.w - c.x, ox: c.x};
  }
  return out;
}
/* Text that comes back at the same place on many pages (journal name, running title, page numbers, a "Downloaded from…"
   line in the margin) is page clutter: screen readers skip it. Worked out once per document from every page's text. */
function pageClutter(){
  const doc = state.doc; if (state.clutter && state.clutter.doc === doc) return state.clutter.keys;
  const seen = new Map(), N = state.pages.length;
  const key = s => s.toLowerCase().replace(/\d+/g, '#').replace(/\s+/g, ' ').trim();
  state.pages.forEach((pg, pi) => { for (const i of pg.items) { if (!i.str.trim()) continue;
    const edge = i.ang || i.y < pg.h * 0.1 || i.y + i.h > pg.h * 0.9 || i.x + i.w < pg.w * 0.1 || i.x > pg.w * 0.9;
    if (!edge) continue; const k = key(i.str); if (!seen.has(k)) seen.set(k, new Set()); seen.get(k).add(pi); } });
  const keys = new Set(); for (const [k, ps] of seen) if (ps.size >= Math.max(3, N * 0.3)) keys.add(k);
  state.clutter = {doc, keys, key};
  return keys;
}
function isClutter(pg, r){
  if (!/^(p|h1|h2|h3)$/.test(r.kind) || N_PAGES() < 3) return false;
  const keys = pageClutter(), key = state.clutter.key;
  const its = pg.items.filter(i => i.str.trim() && inside(center(i), r));
  return its.length > 0 && its.every(i => keys.has(key(i.str)) || /^\d{1,4}$/.test(i.str.trim()));
}
const N_PAGES = () => state.pages.length;
/* Headings by look across the whole document: a bigger or capitalised style outranks a bold or italic one of the same size.
   The title stays Heading 1; the first style below it is Heading 2, the next Heading 3. */
function rankHeadings(pages){
  const hs = []; pages.forEach(pg => pg.regions.forEach(r => { if ((r.kind === 'h2' || r.kind === 'h3') && r.hs) hs.push(r); }));
  // a document that already has bigger Heading 2 text keeps the levels its sizes give
  if (!hs.length || hs.some(r => r.kind === 'h2')) return;
  const sig = r => `${Math.round(r.hs.size * 2) / 2}|${r.hs.caps ? 1 : 0}|${r.hs.bold ? 1 : 0}`;
  const styles = [...new Set(hs.map(sig))].map(s => { const [size, caps, bold] = s.split('|').map(Number); return {s, size, caps, bold}; })
    .sort((a, b) => b.size - a.size || b.caps - a.caps || b.bold - a.bold);
  const level = new Map(styles.map((st, i) => [st.s, i === 0 ? 'h2' : 'h3']));
  for (const r of hs) r.kind = level.get(sig(r));
}
/* A paragraph cut by the end of a column or page carries on in the next paragraph block: it ends mid-sentence and the
   next one starts with a small letter. The Word export joins them back into one paragraph. Notes, pictures, tables and
   skipped clutter in between do not stop it; a heading, list or formula does. */
function joinNoteCarry(pages){
  let notes = null;
  for (const pg of state.pages) { if (!pages.includes(pg)) { notes = null; continue; }
    for (const r of pg.regions) {
      if (r.skip) continue;
      if (r.kind === 'notes') { notes = r; continue; }
      const t = (r.text || '').trim();
      if (notes && r.kind === 'p' && r.hs && r.hs.size < state.body * 0.88 && /^[a-z(]/.test(t) && !/[.!?]["”’)\]]?$/.test(notes.text.trim())) {
        const base = notes.text.replace(/\s+$/, ''); notes.text = /[A-Za-z]-$/.test(base) && /^[a-z]/.test(t) ? base.slice(0, -1) + t : base + ' ' + t;
        r.skip = true; r.note = 'The rest of a note from the column or page before: joined to that note in the notes block.'; continue; }
    }
  }
}
function markCarryOn(pages){
  let last = null;
  for (const pg of state.pages) { if (!pages.includes(pg)) { last = null; continue; }
    for (const r of pg.regions) {
      if (r.skip || r.kind === 'notes' || r.kind === 'img' || r.kind === 'table' || r.kind === 'field') continue;
      if (r.kind !== 'p') { last = null; continue; }
      // a paragraph in smaller print (a footnote or author note at the foot of a column) sits beside the text, like a note
      if (last && r.hs && r.hs.size < Math.min(state.body, last.hs ? last.hs.size : state.body) * 0.88) continue;
      const t = (r.text || '').trim();
      if (last && /^[a-z(]/.test(t) && !/[.!?:]["”’)\]]?$|\[\^[^\]]+\]$/.test((last.text || '').trim())) r.carry = true; else delete r.carry;
      last = r;
    }
  }
}

function toBlocks(lines, gs = []){
  lines = mergeJustified(lines, gs);
  lines.sort((a, b) => a.y - b.y || a.x - b.x);
  const blocks = [];
  for (const ln of lines) {
    const startsItem = BULLET.test(ln.text) || NUMBER.test(ln.text), noteStart = /^\[\^[^\]]+\]/.test(ln.text);
    let home = null;
    for (let i = blocks.length - 1; i >= 0; i--) {
      const b = blocks[i], last = b.lines[b.lines.length-1];
      if (noteStart && !/^\[\^[^\]]+\]/.test(b.lines[0].text)) continue;
      const gap = ln.y - (last.y + last.h);
      const hOverlap = Math.min(ln.x + ln.w, b.x + b.w) - Math.max(ln.x, b.x);
      const sameSize = Math.abs(ln.size - last.size) < last.size * 0.12;
      // bold words in the middle of a paragraph: the sentence runs on from a full line, so it is still the same paragraph
      const runOn = sameSize && b.lines.length && !/[.:!?]["”’)]?$/.test(last.text) && last.w > b.w * 0.85 && !(last.bold && b.lines.length === 1 && last.w < 300);
      const sameStyle = sameSize && (ln.bold === last.bold || runOn);
      const listy = b.list && (startsItem || ln.x > b.lines[0].x - 2);
      if (gap < last.size * 0.75 && gap > -last.size * 0.5 && hOverlap > 0 && (sameStyle || listy) && (!startsItem || b.list || b.lines.length === 0)) { home = b; break; }
      if (gap > last.size * 3) continue;
    }
    if (!home) { home = {lines: [], x: ln.x, y: ln.y, w: ln.w, h: ln.h, list: startsItem}; blocks.push(home); }
    home.lines.push(ln);
    const u = union(home, ln); Object.assign(home, u);
  }
  // a list block that started with a bullet keeps absorbing bullet lines; plain blocks never take bullets (handled above)
  return blocks;
}

function joinLines(lines){
  let out = '';
  for (const l of lines) {
    if (!out) out = l.text;
    else if (/[A-Za-z]-$/.test(out) && /^[a-z]/.test(l.text)) out = out.slice(0, -1) + l.text;
    else out += ' ' + l.text;
  }
  return out;
}
/* ---------- notes: footnotes and endnotes, and the references that point to them ---------- */
// In text, [^12] marks a reference to note 12. Raised (superscript) numbers in the PDF become these automatically.
const REFTOK = /\[\^([^\]\s>]{1,6})(?:>p(\d{1,4}))?\]/g; // [^4] or, pointed at the notes on PDF page 16, [^4>p16]
const NOTELINE = /^\s*(?:\[\^([^\]\s]{1,6})\]|(\d{1,4})[.)]?(?=\s)|([*†‡§]{1,3}))\s*(.*)$/;
function notesFromLines(lines, plain = true){ // each note starts on a line that begins with its number
  const notes = [];
  for (const l of lines) {
    const m = l.text.match(NOTELINE), num = m && (m[1] || (plain ? m[2] : null) || m[3]);
    if (num && m[4] !== undefined) notes.push({n: num, lines: [m[4]]});
    else if (notes.length) notes[notes.length - 1].lines.push(l.text);
    else notes.push({n: '?', lines: [l.text]});
  }
  return notes.map(x => ({n: x.n, t: joinLines(x.lines.map(t => ({text: t}))).trim()})).filter(x => x.t || x.n !== '?');
}
const noteLine = x => (/^\d+$/.test(x.n) ? x.n + '.' : x.n) + ' ' + x.t;
function notesOf(r){ // notes are kept as text, one note per line starting with its number, so you can edit them freely
  return notesFromLines(r.text.split('\n').filter(t => t.trim()).map(t => ({text: t})));
}
function setNotes(r, notes){ r.text = notes.map(noteLine).join('\n'); }
function noteRange(notes){
  const ns = notes.map(x => x.n);
  const nums = ns.filter(n => /^\d+$/.test(n)).map(Number);
  if (nums.length === ns.length && nums.length && nums.every((n, i) => !i || n === nums[i - 1] + 1)) return nums.length > 1 ? `${nums[0]}–${nums[nums.length - 1]}` : String(nums[0]);
  return ns.slice(0, 8).join(', ') + (ns.length > 8 ? '…' : '');
}
/* the whole document in reading order, so a reference can find "its" notes list: the next one after it that has that number */
function docFlow(){
  const flow = [];
  state.pages.forEach((pg, pi) => pg.regions.forEach(r => { if (!r.skip && !(r.kind === 'img') && r.kind !== 'field') flow.push({r, pi}); }));
  return flow;
}
function noteTargets(flow){
  const lists = flow.map((f, i) => f.r.kind === 'notes' ? {i, notes: notesOf(f.r)} : null).filter(Boolean);
  lists.forEach(L => L.page = state.pages[flow[L.i].pi].n + 1);
  return (n, pos, page) => {
    if (page) return lists.find(L => L.page === +page && L.notes.some(x => x.n === n)) || null;
    for (const L of lists) if (L.i > pos && L.notes.some(x => x.n === n)) return L;
    for (let k = lists.length - 1; k >= 0; k--) if (lists[k].i < pos && lists[k].notes.some(x => x.n === n)) return lists[k];
    return null;
  };
}
const textsOf = r => r.kind === 'math' ? [] : r.kind === 'table' ? [r.title || '', ...r.grid.flat().map(c => c.t)] : r.kind === 'ul' || r.kind === 'ol' ? ensureList(r).items.map(i => i.t) : r.kind === 'img' || r.kind === 'notes' ? [] : [r.text || ''];
function refCheck(){ // which references have a note, which do not, and which notes are never referred to
  const flow = docFlow(), find = noteTargets(flow), used = new Set(), missing = []; let count = 0;
  flow.forEach((f, i) => textsOf(f.r).forEach(t => { for (const m of t.matchAll(REFTOK)) { count++; const L = find(m[1], i, m[2]); if (L) used.add(L.i + '|' + m[1]); else missing.push({n: m[1], page: f.r && state.pages[f.pi].n + 1}); } }));
  const lists = flow.map((f, i) => f.r.kind === 'notes' ? {i, f, notes: notesOf(f.r)} : null).filter(Boolean);
  const unused = lists.flatMap(L => L.notes.filter(x => !used.has(L.i + '|' + x.n)).map(x => ({n: x.n, page: state.pages[L.f.pi].n + 1})));
  return {count, missing, unused, lists};
}

/* ---------- lists: items with levels, and a numbering style per level ---------- */
const LSTY = {bullet: 'Bullet', decimal: '1, 2, 3', lowerLetter: 'a, b, c', upperLetter: 'A, B, C', lowerRoman: 'i, ii, iii', upperRoman: 'I, II, III'};
const BCH = ['•', '◦', '▪'];
const defLevels = kind => kind === 'ol' ? ['decimal', 'lowerLetter', 'lowerRoman', 'decimal', 'lowerLetter', 'lowerRoman'] : ['bullet', 'bullet', 'bullet', 'bullet', 'bullet', 'bullet'];
const MK = /^\s*(?:([•◦▪▫●○■□‣⁃∙·\-–—*]||||||)|\(?(\d{1,3})[.)]|\(?([a-zA-Z])[.)]|\(?([ivxlcIVXLC]{2,6})[.)])\s*/;
const romanVal = t => { const v = {i: 1, v: 5, x: 10, l: 50, c: 100}; let n = 0; t = t.toLowerCase(); for (let i = 0; i < t.length; i++) { const a = v[t[i]], b = v[t[i + 1]] || 0; n += a < b ? -a : a; } return n; };
const BARE = /^\s*(\d{1,3})\s+(?=[A-Z"“‘'(])/; // a number with no full stop, like "2 Woman-Centered…", used only when the numbers count up
function parseList(lines){
  // numbers without a full stop count as markers only when they run in order (1, 2, 3…), so ordinary text like "12 people" stays text
  let want = null; const bare = new Set();
  lines.forEach((l, i) => { if (MK.test(l.text) && l.text.match(MK)[0].trim()) return; const m = l.text.match(BARE); if (!m) return;
    const n = +m[1]; if (want === null || n === want) { bare.add(i); want = n + 1; } });
  if (bare.size < 2 && !(bare.size === 1 && lines.length > 1)) bare.clear();
  const raw = []; let prev = null;
  lines.forEach((l, li) => {
    const m = l.text.match(MK);
    if (m && m[0].trim() || bare.has(li)) {
      let type, val = 1; const mm = m && m[0].trim() ? m : null;
      if (!mm) { const b = l.text.match(BARE); type = 'decimal'; val = +b[1]; raw.push({x: l.x, type, val, paras: [[l.text.slice(b[0].length)]]}); prev = {l, marked: true}; return; }
      if (mm[1]) type = 'bullet';
      else if (mm[2]) { type = 'decimal'; val = +mm[2]; }
      else if (mm[4]) { type = mm[4] === mm[4].toLowerCase() ? 'lowerRoman' : 'upperRoman'; val = romanVal(mm[4]); }
      else { const c = mm[3]; type = c === c.toLowerCase() ? 'lowerLetter' : 'upperLetter'; val = c.toLowerCase().charCodeAt(0) - 96; }
      raw.push({x: l.x, type, val, paras: [[l.text.slice(mm[0].length)]]}); prev = {l, marked: true}; return;
    }
    if (!raw.length) { raw.push({x: l.x, type: null, val: 1, lead: true, paras: [[l.text]]}); prev = {l, marked: false}; return; }
    const it = raw[raw.length - 1], sameRow = prev && Math.abs(l.y - prev.l.y) < l.h * 0.5;
    // a new paragraph inside the item: extra space above it, or a first-line indent under an ordinary line
    const gap = prev && !sameRow && l.y - prev.l.y > Math.max(l.size, prev.l.size) * 1.55;
    const indent = prev && !sameRow && !prev.marked && l.x > prev.l.x + l.size * 0.8;
    if (gap || indent) it.paras.push([l.text]); else it.paras[it.paras.length - 1].push(l.text);
    if (!sameRow) prev = {l, marked: false};
  });
  const xs = clusterPos(raw.filter(r => r.type).map(r => r.x), 6);
  const firstTyped = raw.find(r => r.type);
  const levels = defLevels(firstTyped && firstTyped.type !== 'bullet' ? 'ol' : 'ul').slice();
  const seen = new Set(), items = [];
  const clean = ls => ls.map(x => x.trim()).filter(Boolean).join(' ').replace(/([A-Za-z])- ([a-z])/g, '$1$2').trim();
  let lastLvl = 0;
  for (const r of raw) {
    let lvl = 0;
    if (r.type) {
      lvl = xs.findIndex(x => Math.abs(x - r.x) < 6); if (lvl < 0) lvl = 0; lvl = Math.min(5, lvl);
      if (!seen.has(lvl)) { seen.add(lvl); levels[lvl] = r.type === 'lowerLetter' && r.val === 9 ? 'lowerRoman' : r.type; }
    }
    r.paras.forEach((ps, k) => { const t = clean(ps); if (!t) return;
      if (k === 0 && r.type) items.push({t, lvl, val: r.val});
      else items.push({t, lvl: r.type ? lvl : lastLvl, cont: true}); });
    if (r.type) lastLvl = lvl;
  }
  // no level may jump more than one step deeper than the item before it
  let pl = -1; items.forEach(it => { if (it.cont) { it.lvl = Math.max(0, pl); return; } if (it.lvl > pl + 1) it.lvl = pl + 1; pl = it.lvl; });
  const first = items.find(i => !i.cont);
  return {items: items.map(({t, lvl, cont}) => cont ? {t, lvl, cont: true} : {t, lvl}), levels, start: first && levels[0] !== 'bullet' ? Math.max(1, first.val || 1) : 1};
}
function applyList(r, L){
  if (!L.items.length) return;
  r.items = L.items; r.levels = L.levels; r.start = L.start;
  r.kind = L.levels[0] === 'bullet' ? 'ul' : 'ol'; r.text = L.items.map(i => i.t).join('\n');
}
function ensureList(r){
  if (!r.items) r.items = r.text.split('\n').map(t => t.trim()).filter(Boolean).map(t => ({t, lvl: 0}));
  if (!r.levels) r.levels = defLevels(r.kind);
  if (!r.start) r.start = 1;
  return r;
}
const letter = (n, up) => { let s = ''; while (n > 0) { n--; s = String.fromCharCode(97 + n % 26) + s; n = Math.floor(n / 26); } return up ? s.toUpperCase() : s; };
function markerFor(sty, n, lvl){
  if (sty === 'bullet') return BCH[lvl % 3];
  const t = sty === 'decimal' ? n : sty === 'lowerLetter' ? letter(n) : sty === 'upperLetter' ? letter(n, true) : sty === 'lowerRoman' ? roman(n) : roman(n).toUpperCase();
  return t + '.';
}
function listMarkers(r){
  const cnt = []; return r.items.map(it => {
    if (it.cont) return '';
    cnt.length = it.lvl + 1; cnt[it.lvl] = (cnt[it.lvl] || (it.lvl === 0 ? r.start - 1 : 0)) + 1;
    return markerFor(r.levels[it.lvl] || 'bullet', cnt[it.lvl], it.lvl);
  });
}
/* a list can carry on from the list before it (usually on the previous page): Word numbering then continues */
function prevList(r, kind = r.kind){ // the last list of the same kind (numbered or bulleted) before this one
  let last = null;
  for (const pg of state.pages) for (const x of pg.regions) {
    if (x === r) return last ? {r: last, page: state.pages.find(q => q.regions.includes(last)).n + 1} : null;
    if (!x.skip && x.kind === kind) last = x;
  }
  return null;
}
function looksContinued(r){ // starts with text that has no number, and that text reads as the rest of a sentence from the list before
  const lead = r.items?.[0], p = lead?.cont && prevList(r); if (!p) return false;
  return /^[a-z(,;]/.test(lead.t.trim()); // a capital letter could be a new sentence, so that case is left for you to tick
}
function chainBefore(r){ // every item of the lists this one continues, oldest first
  const out = []; let p = r.cont ? prevList(r.r || r, r.r ? (r.levels[0] === 'bullet' ? 'ul' : 'ol') : r.kind) : null, guard = 0; // r can be the list editor's state, which points at its block
  while (p && guard++ < 500) { out.unshift(...ensureList(p.r).items.filter(it => it.t.trim())); if (!p.r.cont) { out.root = p.r; break; } p = prevList(p.r); }
  if (p && !out.root) out.root = p.r;
  return out;
}
function contMarkers(r, items, levels, start){ // markers as Word will number them, counting the earlier lists
  const before = r.cont ? chainBefore(r) : [];
  if (!before.length) return listMarkers({items, levels, start});
  const root = before.root; ensureList(root);
  return listMarkers({items: [...before, ...items], levels: root.levels, start: root.start || 1}).slice(before.length);
}
const CSSLS = {bullet: ['disc', 'circle', 'square'], decimal: 'decimal', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha', lowerRoman: 'lower-roman', upperRoman: 'upper-roman'};
function listHTML(r){ // real nested lists, so the preview reads like the Word list will
  const its = r.items; let i = 0;
  const build = lvl => {
    const sty = r.levels[lvl] || 'bullet', tag = sty === 'bullet' ? 'ul' : 'ol', ls = sty === 'bullet' ? CSSLS.bullet[lvl % 3] : CSSLS[sty];
    let h = `<${tag} style="list-style-type:${ls}"${tag === 'ol' && lvl === 0 && r.start > 1 ? ` start="${r.start}"` : ''}>`;
    while (i < its.length && its[i].lvl >= lvl) {
      if (its[i].cont) { h += `<li style="list-style:none"><p style="margin:4px 0">${esc(its[i].t)}</p></li>`; i++; continue; }
      if (its[i].lvl > lvl) { h += `<li style="list-style:none">${build(lvl + 1)}</li>`; continue; }
      h += `<li>${esc(its[i].t) || '<i>(empty)</i>'}`; i++;
      while (i < its.length && its[i].cont) { h += `<p style="margin:4px 0">${esc(its[i].t)}</p>`; i++; }
      if (i < its.length && its[i].lvl > lvl) h += build(lvl + 1);
      h += '</li>';
    }
    return h + `</${tag}>`;
  };
  let lead = ''; while (i < its.length && its[i].cont) { lead += `<p style="margin:0 0 4px;padding-inline-start:${24 * (its[i].lvl + 1)}px"><span class="hint">(carries on from the item before) </span>${esc(its[i].t)}</p>`; i++; }
  return its.length ? lead + (i < its.length ? build(0) : '') : '<p class="hint">No items.</p>';
}

function listItems(lines){
  const items = [];
  for (const l of lines) {
    if (BULLET.test(l.text) || NUMBER.test(l.text) || !items.length) items.push([l]);
    else items[items.length-1].push(l);
  }
  return items.map(ls => joinLines(ls).replace(BULLET, '').replace(NUMBER, '').trim()).filter(Boolean);
}

function bodySize(){
  const counts = {};
  for (const pg of state.pages) for (const it of pg.items) { const k = Math.round(it.size * 2) / 2; counts[k] = (counts[k]||0) + it.str.length; }
  const best = Object.entries(counts).sort((a, b) => b[1] - a[1])[0];
  return best ? +best[0] : 11;
}

function classify(lines, box, pg){
  const text = joinLines(lines);
  const size = Math.max(...lines.map(l => l.size));
  const bold = lines.every(l => l.bold);
  const body = state.body;
  const nearEdge = box.y + box.h < pg.h * 0.075 || box.y > pg.h * 0.925;
  const r = {kind: 'p', text, skip: false, note: ''};
  if (/^(page\s*)?\d{1,4}(\s*(of|\/)\s*\d{1,4})?$/i.test(text) || (nearEdge && lines.length <= 2 && text.length < 120)) {
    r.skip = true; r.note = 'Guessed to be a running header, footer or page number, so it is left out.';
  }
  // a block that starts with a raised note number is a list of footnotes or endnotes
  if (/^\[\^[^\]]+\]/.test(lines[0].text)) { r.kind = 'notes'; r.skip = false; r.note = ''; setNotes(r, notesFromLines(lines, false)); return r; }
  const starts = lines.filter(l => BULLET.test(l.text) || NUMBER.test(l.text));
  if (starts.length && BULLET.test(lines[0].text) || starts.length >= 2 && NUMBER.test(lines[0].text)) {
    r.kind = BULLET.test(lines[0].text) && !/^\s*[-–—]\s*\d/.test(lines[0].text) ? 'ul' : 'ol';
    r.text = listItems(lines).join('\n');
    applyList(r, parseList(lines));
    return r;
  }
  if (lines.length <= 3 && looksMath(text)) { r.kind = 'math'; r.note = 'Looks like a formula. Open Edit formula to check it.'; return r; }
  const letters = text.replace(/[^\p{L}]/gu, ''), caps = letters.length >= 4 && letters === letters.toUpperCase();
  const short = lines.length <= 2 && text.length < 110 && !/[.:;,]$/.test(text);
  // "FIGURE 2. Timing of…", "TABLE 1. …" are captions, and names with a university are an author line: not headings
  const notHead = /^(fig(ure)?|table|chart|exhibit|plate)\.?\s*[\dIVX]+[.:]?/i.test(text) || /\b(University|Universit[àéä]|Institute|College|Department|School of|Laboratory)\b/.test(text);
  r.hs = {size, caps, bold};
  if (size >= body * 1.6) r.kind = 'h1';
  else if (notHead) return r;
  else if (size >= body * 1.25) r.kind = 'h2';
  else if (size >= body * 1.1 || ((bold || caps) && short)) r.kind = 'h3';
  return r;
}

function detect(pg){
  const regions = [];
  // display formulas first, so their pieces are not read as paragraphs or tables
  const mz = (pg.mathZones || []).map(z => ({x: z.x - 2, y: z.y - 2, w: z.w + 4, h: z.h + 4, pts: z.pts || []}));
  const inZone = (it, z) => inside(center(it), z) || z.pts.some(p => Math.abs(p[0] - it.ox) < 0.6 && Math.abs(p[1] - it.oy) < 0.6);
  for (const z of mz) regions.push({id: uid++, x: z.x, y: z.y, w: z.w, h: z.h, kind: 'math', zone: [z.x, z.y, z.w, z.h, z.pts], text: orderedText(pg.items.filter(it => inZone(it, z))), alt: '', deco: false, skip: false, note: 'A formula. Open Edit formula to check it.'});
  const gs = gutters(pg);
  let lines = mergeJustified(toLines(joinDropCaps(mz.length ? pg.items.filter(it => !mz.some(z => inZone(it, z))) : pg.items), gs), gs);
  const addTable = (box, note) => { const reg = {id: uid++, ...box, kind: 'table', text: '', alt: '', deco: false, skip: false, note}; makeTable(pg, reg); regions.push(reg); };
  for (const f of ruledTables(pg)) {
    const box = {x: f.x - 2, y: f.y - 2, w: f.w + 4, h: f.h + 4};
    lines = lines.filter(l => !inside(center(l), box));
    addTable(box, 'Found from the table lines in the PDF. Open the table editor to check rows, columns and headers.');
  }
  for (const t of findTables(lines, pg)) {
    lines = lines.filter(l => !t.lines.includes(l));
    addTable({x: t.x - 3, y: t.y - 3, w: t.w + 6, h: t.h + 6}, 'Guessed to be a table from text lined up in columns. Open the table editor to check it.');
  }
  for (const b of toBlocks(lines, gs)) {
    const c = classify(b.lines, b, pg), prev = regions[regions.length - 1];
    if (!c.skip && isClutter(pg, {kind: c.kind, x: b.x - 2, y: b.y - 2, w: b.w + 4, h: b.h + 4})) { c.skip = true; c.note = 'Comes back at the same place on many pages (a running header, footer or margin line), so it is left out.'; }
    if (c.kind === 'notes' && prev && prev.kind === 'notes') { // one notes block per run of notes
      Object.assign(prev, union(prev, {x: b.x - 2, y: b.y - 2, w: b.w + 4, h: b.h + 4})); prev.text += '\n' + c.text; continue; }
    regions.push({id: uid++, x: b.x - 2, y: b.y - 2, w: b.w + 4, h: b.h + 4, alt: '', deco: false, ...c});
  }
  for (const im of pg.images) {
    const full = area(im) > pg.w * pg.h * 0.85;
    regions.push({id: uid++, ...im, kind: 'img', text: '', alt: '', deco: false, skip: full,
      note: full ? 'Covers the whole page, so it is treated as a background and left out. If this is a scanned page, the text needs OCR first.' : ''});
  }
  // headings: largest size in the document becomes Heading 1 only once per page title area is fine; keep simple.
  pg.scanned = pg.items.length < 3 && pg.images.some(im => area(im) > pg.w * pg.h * 0.6);
  return regions;
}

/* ---------- PowerPoint slides: one block per shape, in PowerPoint's reading order ---------- */
function detectSlide(pg){
  const regions = [], pad = 2;
  const hasCover = state.pages.some(p => p.shapes && p.shapes.some(s => s.ph === 'ctrTitle'));
  const boxOf = ps => ps.map(p => p.box).filter(Boolean).reduce((a, b) => a ? union(a, b) : b, null);
  const add = (box, r) => { if (!box) return; regions.push({id: uid++, x: box.x - pad, y: box.y - pad, w: box.w + pad * 2, h: box.h + pad * 2, alt: '', deco: false, skip: false, note: '', ...r}); };
  const runText = p => { let t = ''; for (const r of p.runs) t += r.t === '\n' ? ' ' : r.base > 0 && /^\s*[\d,\-–]+\s*$/.test(r.t) ? supTokens(r.t) : r.t; return t.replace(/\s+/g, ' ').trim(); };
  // a slide with no title placeholder: its biggest text near the top, if clearly bigger than the rest, is the slide title
  let madeTitle = null;
  if (!pg.shapes.some(s => s.type === 'text' && /title/i.test(s.ph || ''))) {
    const texts = pg.shapes.filter(s => s.type === 'text' && !s.ph && s.paras.length <= 2 && !s.paras.some(p => p.bullet));
    const sizes = pg.items.map(i => i.size).sort((a, b) => a - b), mid = sizes[sizes.length >> 1] || 18;
    const big = texts.map(s => ({s, size: Math.max(...s.paras.map(p => p.size))})).filter(o => o.size >= Math.max(24, mid * 1.3) && o.s.box.y < pg.h * 0.4)
      .sort((a, b) => b.size - a.size || a.s.box.y - b.s.box.y)[0];
    if (big) madeTitle = big.s;
  }
  for (const s of pg.shapes) {
    if (s === madeTitle) { add(boxOf(s.paras), {kind: hasCover ? 'h2' : 'h1', text: s.paras.map(runText).join(' '), note: 'A text box styled as the slide title. Check the heading level.'}); continue; }
    if (s.type === 'text') {
      if (!s.paras.length) continue;
      if (s.ph === 'title' || s.ph === 'ctrTitle') { add(boxOf(s.paras), {kind: s.ph === 'ctrTitle' || !hasCover ? 'h1' : 'h2', text: s.paras.map(runText).join(' ')}); continue; }
      const footer = ['sldNum', 'dt', 'ftr', 'hdr'].includes(s.ph);
      // runs of bulleted paragraphs become one list; the paragraphs between them stay paragraphs
      let i = 0; const ps = s.paras;
      while (i < ps.length) {
        if (ps[i].bullet) {
          // a change between bullets and numbers at the list's top level starts a new list
          const fam = p => PPTX.listStyle(p.bullet) === 'bullet', top = ps[i].lvl;
          let j = i + 1; while (j < ps.length && ps[j].bullet && !(ps[j].lvl <= top && fam(ps[j]) !== fam(ps[i]))) j++;
          const grp = ps.slice(i, j), min = Math.min(...grp.map(p => p.lvl));
          const items = grp.map(p => ({t: runText(p), lvl: Math.min(5, p.lvl - min)}));
          let pl = -1; items.forEach(it => { if (it.lvl > pl + 1) it.lvl = pl + 1; pl = it.lvl; });
          const levels = defLevels(PPTX.listStyle(grp[0].bullet) === 'bullet' ? 'ul' : 'ol').slice();
          grp.forEach((p, k) => { levels[items[k].lvl] = PPTX.listStyle(p.bullet); });
          const first = grp[0].bullet;
          const kind = levels[0] === 'bullet' ? 'ul' : 'ol';
          add(boxOf(grp), {kind, items, levels, start: first.type === 'auto' ? first.start : 1, text: items.map(x => x.t).join('\n')});
          i = j;
        } else {
          let j = i; while (j < ps.length && !ps[j].bullet) j++;
          const grp = ps.slice(i, j);
          add(boxOf(grp), {kind: 'p', text: grp.map(runText).join('\n'), ...(footer ? {skip: true, note: 'Slide footer or slide number, so it is left out.'} : {})});
          i = j;
        }
      }
    } else if (s.type === 'pic') {
      const full = area(s.box) > pg.w * pg.h * 0.85;
      add(s.box, {kind: 'img', alt: s.alt, deco: s.deco, skip: full,
        note: full ? 'Covers the whole slide, so it is treated as a background and left out.'
          : s.unreadable ? 'This picture is in a format the browser cannot show (such as EMF). It is shown as a grey box; in Word it would be a grey box too. Replace it in PowerPoint with a PNG or JPEG, or leave it out.'
          : s.deco ? 'Marked decorative in PowerPoint.' : s.alt ? 'Alt text taken from PowerPoint. Check it still makes sense in Word.' : 'No alt text in PowerPoint. Add it here, or mark the picture decorative.'});
    } else if (s.type === 'table') {
      const r = {kind: 'table', text: '', desc: s.alt, titleStyle: 'caption', title: ''};
      add(s.box, r); const reg = regions[regions.length - 1];
      reg.x = s.box.x; reg.y = s.box.y; reg.w = s.box.w; reg.h = s.box.h;
      reg.layout = {xs: s.xs.slice(1, -1), ys: s.ys.slice(1, -1), titleY: null};
      reg.grid = s.rows.map((row, ri) => row.map((t, ci) => ri === 0 && s.firstRow ? {t, h: true, s: 'col'} : ci === 0 && s.firstCol ? {t, h: true, s: 'row'} : {t, h: false}));
      reg.note = s.firstRow || s.firstCol ? 'Table from PowerPoint. Header row and first column choices come from PowerPoint\'s table settings. Check them in the table editor.'
        : 'Table from PowerPoint, which says it has no header row. Open the table editor and mark the header cells.';
    } else if (s.type === 'object' && s.chartData) {
      const g = s.chartData, cw = s.box.w / g[0].length, rh = s.box.h / g.length;
      add(s.box, {kind: 'table', text: '', title: s.words.join(' ') || 'Chart data', titleStyle: 'caption', desc: s.alt,
        layout: {xs: g[0].slice(1).map((_, k) => s.box.x + cw * (k + 1)), ys: g.slice(1).map((_, k) => s.box.y + rh * (k + 1)), titleY: null},
        grid: g.map((row, ri) => row.map((t, ci) => ri === 0 ? {t, h: true, s: 'col'} : ci === 0 ? {t, h: true, s: 'row'} : {t, h: false})),
        note: 'A chart. The file keeps the numbers behind it but no picture, so it becomes a table of its data with the chart title as the table title. Check it in the table editor. Moving its lines in the editor clears the cells, because there is no text on the slide to refill them from.'});
    } else if (s.type === 'object') {
      const what = s.kind === 'chart' ? 'chart' : s.kind === 'diagram' ? 'SmartArt graphic' : 'embedded object';
      const words = s.words.join(s.kind === 'diagram' ? '; ' : ' ');
      add(s.box, {kind: 'img', alt: s.alt || (s.kind === 'chart' && words ? 'Chart: ' + words : s.kind === 'diagram' && words ? words : ''), deco: false,
        note: `A ${what}. The file does not hold a picture of it, so Word would get a grey box. Write its content in the alt text, or rebuild it as text or a table.` + (s.kind === 'diagram' && words ? ' Its text is filled into the alt text for you.' : '')});
    }
  }
  if (pg.hidden) regions.forEach(r => { r.skip = true; r.note = 'This slide is hidden in PowerPoint, so its blocks are left out. Tick "Include in the Word file" on a block to keep it.'; });
  return regions;
}

/* ---------- Word documents: one block per paragraph, list, picture or table, using Word's own styles ---------- */
function docxText(runs, plain){ // a paragraph's words; links become [words](address) so they stay links in the new file
  let t = '', link = null, buf = '';
  const flush = () => { if (link && buf.trim() && /^(https?:|mailto:)/i.test(link) && !plain) t += `[${buf.trim()}](${link})` + (/\s$/.test(buf) ? ' ' : ''); else t += buf; buf = ''; };
  for (const r of runs) { if (!r.t) continue; const l = r.link || null; if (l !== link) { flush(); link = l; } buf += r.t; }
  flush();
  return t.replace(/[\t\n]+/g, ' ').replace(/\s+/g, ' ').trim();
}
function detectDocx(pg){
  const regions = [], pad = 2, B = pg.shapes;
  const add = (box, r) => { regions.push({id: uid++, x: box.x - pad, y: box.y - pad, w: box.w + pad * 2, h: box.h + pad * 2, alt: '', deco: false, skip: false, note: '', ...r}); return regions[regions.length - 1]; };
  const body = state.body || 11;
  const fake = b => !b.numId && b.role.k === 'p' && (BULLET.test(b.text) || NUMBER.test(b.text)) && b.text.replace(BULLET, '').replace(NUMBER, '').trim();
  const fam = b => b.fmt ? (b.fmt.fmt === 'bullet' ? 'ul' : 'ol') : BULLET.test(b.text) ? 'ul' : 'ol';
  const styleFor = b => b.fmt ? (b.fmt.fmt === 'bullet' ? 'bullet' : ['lowerLetter', 'upperLetter', 'lowerRoman', 'upperRoman'].includes(b.fmt.fmt) ? b.fmt.fmt : 'decimal')
    : BULLET.test(b.text) ? 'bullet' : /^\s*\(?[ivx]+[.)]/.test(b.text) ? 'lowerRoman' : /^\s*\(?[IVX]+[.)]/.test(b.text) ? 'upperRoman' : /^\s*\(?[a-z][.)]/.test(b.text) ? 'lowerLetter' : /^\s*\(?[A-Z][.)]/.test(b.text) ? 'upperLetter' : 'decimal';
  for (let i = 0; i < B.length; i++) {
    const b = B[i];
    if (b.type === 'p') {
      if (b.empty) continue; // empty paragraphs used for spacing are left out; the new file spaces paragraphs itself
      const text = docxText(b.runs);
      if (b.numId || fake(b)) { // a run of list paragraphs becomes one list
        let j = i; const grp = [];
        while (j < B.length && B[j].type === 'p' && (B[j].empty || ((B[j].numId || fake(B[j])) && (!!B[j].numId === !!b.numId)))) {
          if (!B[j].empty) { if (grp.length && (B[j].ilvl || 0) === 0 && (b.ilvl || 0) === 0 && fam(B[j]) !== fam(b)) break; grp.push(B[j]); } j++; }
        const min = Math.min(...grp.map(x => x.ilvl || 0));
        const items = grp.map(x => ({t: x.numId ? docxText(x.runs) : docxText(x.runs).replace(BULLET, '').replace(NUMBER, ''), lvl: Math.min(5, (x.ilvl || 0) - min)}));
        let pl = -1; items.forEach(it => { if (it.lvl > pl + 1) it.lvl = pl + 1; pl = it.lvl; });
        const kind = fam(b), levels = defLevels(kind).slice(); grp.forEach((x, k) => { levels[items[k].lvl] = styleFor(x); });
        const box = grp.map(x => x.box).reduce((a, c) => union(a, c));
        add(box, {kind, items, levels, start: b.numId && kind === 'ol' ? (b.count || 1) : (kind === 'ol' && /^\s*\(?(\d+)/.test(b.text) ? +b.text.match(/\d+/)[0] : 1), text: items.map(x => x.t).join('\n'),
          note: b.numId ? '' : 'Typed bullets or numbers, not a real Word list. They are turned into a real list.'});
        i = j - 1; continue;
      }
      const r = b.role;
      if (r.k === 'title') { add(b.box, {kind: 'h1', text, note: 'Title style in Word, so it becomes Heading 1.'}); continue; }
      if (r.k === 'h') { add(b.box, {kind: r.lvl <= 1 ? 'h1' : r.lvl === 2 ? 'h2' : 'h3', text, note: r.lvl > 3 ? `Heading ${r.lvl} in Word. Only three heading levels are offered here, so it becomes Heading 3.` : ''}); continue; }
      if (r.k === 'caption') { // a caption next to a table becomes the table's title
        const nb = B[i + 1]?.type === 'tbl' ? B[i + 1] : null, pb = B[i - 1]?.type === 'tbl' ? B[i - 1] : null;
        if (nb || pb) { (nb || pb).caption = text; continue; }
      }
      const looksHead = text.length <= 90 && !/[.:;,]$/.test(text) && !b.numId && (b.bold || b.size >= body * 1.3);
      add(b.box, {kind: 'p', text, note: looksHead ? 'Looks like a heading (bold or large text) but uses a normal paragraph style. Change the type if it is a heading.' : ''});
    } else if (b.type === 'pic') {
      const p = b.pic;
      add(b.box, {kind: 'img', alt: p.alt, deco: p.deco,
        note: p.chart || p.diagram ? `A ${p.chart ? 'chart' : 'SmartArt graphic'}. Write its content in the alt text, or rebuild it as text or a table.`
          : p.deco ? 'Marked decorative in Word.' : p.alt ? 'Alt text taken from Word. Check it.' : 'No alt text in Word. Add it here, or mark the picture decorative.'});
    } else if (b.type === 'tbl') {
      const t = b.tbl, ncol = b.xs.length - 1;
      const grid = t.rows.map((row, ri) => { const out = Array.from({length: ncol}, () => ({t: '', h: false}));
        for (const c of row.cells) if (c.col < ncol) out[c.col].t = c.vmerge === 'cont' ? '' : c.paras.map(p => docxText(p.runs)).filter(Boolean).join(' ');
        return out.map(c => (row.hdr || (ri === 0 && t.firstRow)) ? {...c, h: true, s: 'col'} : c); }); // Word turns on "first column" for every new table, so row headers are left for you to mark
      const hasHead = t.firstRow || t.rows.some(r => r.hdr), merged = t.rows.some(r => r.cells.some(c => c.span > 1 || c.vmerge));
      const reg = add(b.box, {kind: 'table', text: '', title: b.caption || '', titleStyle: 'caption', desc: [t.caption, t.descr].filter(Boolean).join('. '),
        note: (hasHead ? 'Header row from Word\'s table settings. Check it, and mark any row headers, in the table editor.' : 'Word says this table has no header row. Open the table editor and mark the header cells.')
          + (merged ? ' It had merged cells in Word; each merged cell\'s text is in its first cell.' : '')});
      reg.x = b.box.x; reg.y = b.box.y; reg.w = b.box.w; reg.h = b.box.h;
      reg.layout = {xs: b.xs.slice(1, -1), ys: b.ys.slice(1, -1), titleY: null};
      reg.grid = grid;
    } else if (b.type === 'notes') {
      add(b.box, {kind: 'notes', text: b.text, note: 'Footnotes from Word.'});
    }
  }
  return regions;
}

/* ---------- tables ---------- */
function rowsOf(lines){
  const rows = [];
  for (const l of lines.slice().sort((a, b) => a.y - b.y || a.x - b.x)) {
    const r = rows[rows.length-1];
    if (r && Math.abs(l.y - r.y) < Math.min(l.size, r.size) * 0.5) { r.segs.push(l); r.bottom = Math.max(r.bottom, l.y + l.h); }
    else rows.push({y: l.y, size: l.size, bottom: l.y + l.h, segs: [l]});
  }
  rows.forEach(r => r.segs.sort((a, b) => a.x - b.x));
  return rows;
}
function columnsOf(segs){
  const cols = [];
  for (const s of segs.slice().sort((a, b) => a.x - b.x)) {
    const c = cols.find(c => s.x < c.x1 + 2 && s.x + s.w > c.x0 - 2);
    if (c) { c.x0 = Math.min(c.x0, s.x); c.x1 = Math.max(c.x1, s.x + s.w); }
    else cols.push({x0: s.x, x1: s.x + s.w});
  }
  // merge columns that grew into each other
  cols.sort((a, b) => a.x0 - b.x0);
  for (let i = 1; i < cols.length; i++) if (cols[i].x0 < cols[i-1].x1 - 2) { cols[i-1].x1 = Math.max(cols[i-1].x1, cols[i].x1); cols.splice(i--, 1); }
  return cols;
}
function findTables(lines, pg){
  const rows = rowsOf(lines), out = [];
  let run = [];
  const flush = () => {
    const multi = run.filter(r => r.segs.length >= 2).length;
    if (multi >= 3) {
      const segs = run.flatMap(r => r.segs), cols = columnsOf(segs);
      const avgW = segs.reduce((s, l) => s + l.w, 0) / segs.length;
      // a wide column of long lines is running text next to a sidebar, not a table
      const prose = cols.some(c => { const in_ = segs.filter(l => l.x < c.x1 && l.x + l.w > c.x0 && l.text.length >= 15); /* short scraps (pieces of a formula) do not count */ const w = in_.reduce((t, l) => t + l.w, 0) / Math.max(1, in_.length), n = in_.reduce((t, l) => t + l.text.length, 0) / Math.max(1, in_.length);
        return in_.length >= 3 && w > pg.w * 0.34 && n > 45; });
      if (!prose && (cols.length >= 3 || (cols.length === 2 && avgW < pg.w * 0.3))) {
        const box = segs.reduce((b, l) => union(b, l), {x: segs[0].x, y: segs[0].y, w: segs[0].w, h: segs[0].h});
        out.push({...box, lines: segs});
      }
    }
    run = [];
  };
  for (const r of rows) {
    const prev = run[run.length-1];
    const close = prev && r.y - prev.bottom < Math.max(r.size, prev.size) * 1.6;
    if (r.segs.length >= 2) { if (!close) flush(); run.push(r); }
    else if (close && run.length && columnsOf([...run.flatMap(x => x.segs), ...r.segs]).length === columnsOf(run.flatMap(x => x.segs)).length && r.segs[0].x > run[0].segs[0].x + 4) run.push(r);
    else flush();
  }
  flush();
  return out;
}
function gridFrom(segs){
  if (!segs.length) return [['']];
  const cols = columnsOf(segs), rows = rowsOf(segs);
  const grid = [];
  for (const r of rows) {
    const cells = cols.map(() => []);
    for (const s of r.segs) {
      let best = 0, bo = -1;
      cols.forEach((c, i) => { const o = Math.min(c.x1, s.x + s.w) - Math.max(c.x0, s.x); if (o > bo) { bo = o; best = i; } });
      cells[best].push(s.text);
    }
    const row = cells.map(c => c.join(' '));
    const prev = grid[grid.length-1];
    // a row with an empty first cell right under another row is wrapped text from that row
    if (prev && !row[0] && cols.length > 1 && r.y - prev.bottom < r.size * 0.6) { row.forEach((t, i) => { if (t) prev.cells[i] = (prev.cells[i] + ' ' + t).trim(); }); prev.bottom = r.bottom; }
    else grid.push({cells: row, bottom: r.bottom});
  }
  return grid.map(g => g.cells);
}
/* Tables drawn with ruling lines: find each frame of crossing lines. */
function ruledTables(pg){
  const L = [...pg.rules.h.map(l => ({x: l.x0, y: l.y, w: l.x1 - l.x0, h: 0, hz: 1})), ...pg.rules.v.map(l => ({x: l.x, y: l.y0, w: 0, h: l.y1 - l.y0, hz: 0}))];
  const near = (a, b) => a.x <= b.x + b.w + 3 && b.x <= a.x + a.w + 3 && a.y <= b.y + b.h + 3 && b.y <= a.y + a.h + 3;
  const seen = new Set(), out = [];
  for (let i = 0; i < L.length; i++) {
    if (seen.has(i)) continue;
    const comp = [i]; seen.add(i);
    for (let q = 0; q < comp.length; q++) for (let j = 0; j < L.length; j++) if (!seen.has(j) && near(L[comp[q]], L[j])) { seen.add(j); comp.push(j); }
    const ls = comp.map(k => L[k]), nh = ls.filter(l => l.hz).length, nv = ls.length - nh;
    if (nh < 2 || nv < 2 || nh + nv < 5) continue;
    const box = ls.reduce((b, l) => union(b, l), {x: ls[0].x, y: ls[0].y, w: ls[0].w, h: ls[0].h});
    if (box.w < 60 || box.h < 30 || box.w * box.h > pg.w * pg.h * 0.92) continue;
    const its = pg.items.filter(it => inside(center(it), box));
    if (rowsOf(toLines(its)).length < 2) continue;
    out.push(box);
  }
  return out;
}
const clusterPos = (vals, tol = 3) => { const s = vals.slice().sort((a, b) => a - b), o = []; for (const v of s) { if (o.length && v - o[o.length-1].v / o[o.length-1].n < tol) { o[o.length-1].v += v; o[o.length-1].n++; } else o.push({v, n: 1}); } return o.map(c => c.v / c.n); };
/* Where the row lines, column lines and title line go, from ruling lines first, then from the text. */
function autoLayout(pg, r){
  const pad = 3, inX = x => x > r.x + pad && x < r.x + r.w - pad, inY = y => y > r.y + pad && y < r.y + r.h - pad;
  const ovX = l => Math.min(l.x1, r.x + r.w) - Math.max(l.x0, r.x), ovY = l => Math.min(l.y1, r.y + r.h) - Math.max(l.y0, r.y);
  const vs = pg.rules.v.filter(l => inX(l.x) && ovY(l) > r.h * 0.2);
  let xs = clusterPos(vs.map(l => l.x));
  let ys = clusterPos(pg.rules.h.filter(l => inY(l.y) && ovX(l) > r.w * 0.5).map(l => l.y));
  const its = pg.items.filter(it => inside(center(it), r));
  let titleY = null;
  if (vs.length) { // column lines that stop short of the top leave a title band above them
    const top = Math.min(...vs.map(l => Math.max(l.y0, r.y)));
    if (top > r.y + 8 && its.some(it => center(it)[1] < top)) titleY = ys.find(y => Math.abs(y - top) < 5) ?? top;
  }
  const below = () => its.filter(it => titleY === null || center(it)[1] > titleY);
  if (!xs.length) { const cols = columnsOf(toLines(below())); xs = cols.slice(1).map((c, i) => (cols[i].x1 + c.x0) / 2); }
  if (titleY === null && xs.length) { // one line of text across the top that crosses a column line is a title
    const rows = rowsOf(toLines(its));
    if (rows.length > 2 && rows[0].segs.length === 1) {
      const s0 = rows[0].segs[0];
      if (xs.some(x => s0.x < x && s0.x + s0.w > x)) titleY = (rows[0].bottom + rows[1].y) / 2;
    }
  }
  if (titleY !== null) ys = ys.filter(y => y > titleY + 3);
  if (!ys.length) {
    const rows = rowsOf(toLines(below())), firstX = r.x + (xs.length ? 0 : r.w), merged = [];
    for (const row of rows) { // a row with nothing in the first column, right under another, is wrapped text
      const prev = merged[merged.length-1];
      if (prev && xs.length && row.segs.every(sg => sg.x > (xs[0] ?? firstX) - 2) && row.y - prev.bottom < row.size * 0.6) prev.bottom = row.bottom;
      else merged.push({y: row.y, bottom: row.bottom});
    }
    ys = merged.slice(1).map((m, i) => (merged[i].bottom + m.y) / 2);
  }
  return {xs, ys, titleY};
}
/* Fill the cells from the PDF text that sits inside each one. */
function buildGrid(pg, r, lay, old){
  const top = lay.titleY ?? r.y;
  const yb = [top, ...lay.ys.filter(y => y > top + 2 && y < r.y + r.h - 2).sort((a, b) => a - b), r.y + r.h];
  const xb = [r.x, ...lay.xs.filter(x => x > r.x + 2 && x < r.x + r.w - 2).sort((a, b) => a - b), r.x + r.w];
  const cells = yb.slice(1).map(() => xb.slice(1).map(() => []));
  const title = [];
  for (const it of pg.items) {
    const c = center(it); if (!inShape(c, r)) continue;
    if (c[1] < top) { title.push(it); continue; }
    let i = yb.findIndex((y, k) => k < yb.length - 1 && c[1] >= y && c[1] < yb[k + 1]); if (i < 0) i = yb.length - 2;
    let j = xb.findIndex((x, k) => k < xb.length - 1 && c[0] >= x && c[0] < xb[k + 1]); if (j < 0) j = xb.length - 2;
    cells[i][j].push(it);
  }
  const txt = its => cut(toBlocks(toLines(its))).map(b => joinLines(b.lines)).join(' ');
  const grid = cells.map((row, i) => row.map((its, j) => ({t: txt(its), ...(old ? (old[i] && old[i][j] && old[i][j].h ? {h: true, s: old[i][j].s || 'col'} : {h: false}) : {h: i === 0, ...(i === 0 ? {s: 'col'} : {})})})));
  return {grid, title: txt(title)};
}
function makeTable(pg, r){
  r.layout = autoLayout(pg, r);
  const g = buildGrid(pg, r, r.layout, null);
  r.grid = g.grid; r.title = g.title; r.titleStyle = r.titleStyle || 'caption';
}
const toGrid = rows => rows.map((row, i) => row.map(t => ({t, h: i === 0})));
const cellName = c => !c.h ? 'a data cell' : c.s === 'row' ? 'a row header' : 'a column header';
const setCell = (c, m) => { if (m === 'dc') { c.h = false; delete c.s; } else { c.h = true; c.s = m === 'rh' ? 'row' : 'col'; } };
const headRows = g => { let n = 0; while (n < g.length && g[n].every(c => c.h) && g[n].some(c => c.s !== 'row')) n++; return n; };


/* ---------- reading order (recursive cuts) ---------- */
function cut(boxes){
  if (boxes.length <= 1) return boxes;
  const span = (arr, a, b) => { const lo = Math.min(...arr.map(a)), hi = Math.max(...arr.map(b)); return hi - lo; };
  // try a column split first when both sides are tall
  const byX = boxes.slice().sort((a, b) => a.x - b.x);
  const H = span(boxes, b => b.y, b => b.y + b.h);
  let right = byX[0].x + byX[0].w;
  for (let i = 1; i < byX.length; i++) {
    if (byX[i].x >= right - 1) {
      const L = byX.slice(0, i), R = byX.slice(i);
      if (span(L, b => b.y, b => b.y + b.h) > H * 0.5 && span(R, b => b.y, b => b.y + b.h) > H * 0.5) return [...cut(L), ...cut(R)];
    }
    right = Math.max(right, byX[i].x + byX[i].w);
  }
  // otherwise peel off the top band
  const byY = boxes.slice().sort((a, b) => a.y - b.y || a.x - b.x);
  let bottom = byY[0].y + byY[0].h;
  for (let i = 1; i < byY.length; i++) {
    if (byY[i].y >= bottom - 1) return [...cut(byY.slice(0, i)), ...cut(byY.slice(i))];
    bottom = Math.max(bottom, byY[i].y + byY[i].h);
  }
  // any column split
  right = byX[0].x + byX[0].w;
  for (let i = 1; i < byX.length; i++) {
    if (byX[i].x >= right - 1) return [...cut(byX.slice(0, i)), ...cut(byX.slice(i))];
    right = Math.max(right, byX[i].x + byX[i].w);
  }
  return byY;
}
function autoOrder(pg){
  const keep = pg.regions.filter(r => !r.skip), out = pg.regions.filter(r => r.skip);
  pg.regions = [...cut(keep), ...out];
}

/* ---------- history ---------- */
function snapshot(){ return JSON.stringify(state.pages.map(p => p.regions)); }
function commit(label = 'Change'){ hist.undo.push({s: snapshot(), label, page: state.cur}); if (hist.undo.length > 150) hist.undo.shift(); hist.redo = []; syncHist(); }
async function restore(h){ JSON.parse(h.s).forEach((r, i) => state.pages[i].regions = r); if (h.page !== state.cur && state.pages[h.page]) await showPage(h.page); if (!cur().regions.some(r => r.id === state.sel)) state.sel = null; render(); }
function undo(){ const h = hist.undo.pop(); if (!h) return; hist.redo.push({s: snapshot(), label: h.label, page: h.page}); restore(h); syncHist(); say('Undone: ' + h.label); }
function redo(){ const h = hist.redo.pop(); if (!h) return; hist.undo.push({s: snapshot(), label: h.label, page: h.page}); restore(h); syncHist(); say('Redone: ' + h.label); }
function syncHist(){
  const u = $('#undoBtn'), r = $('#redoBtn'), h = hist.undo[hist.undo.length - 1], f = hist.redo[hist.redo.length - 1];
  u.disabled = !h; r.disabled = !f;
  u.title = h ? `Undo: ${h.label} (Ctrl+Z)` : 'Nothing to undo'; r.title = f ? `Redo: ${f.label} (Ctrl+Y)` : 'Nothing to redo';
  u.setAttribute('aria-label', h ? 'Undo: ' + h.label : 'Undo'); r.setAttribute('aria-label', f ? 'Redo: ' + f.label : 'Redo');
  $('#mainHist').innerHTML = hist.undo.length ? hist.undo.map((x, i) => `<li><button type="button" data-hi="${i}">${esc(x.label)} <span class="hint">p. ${x.page + 1}</span></button></li>`).reverse().join('') : '<li class="now">No changes yet.</li>';
  scheduleSave();
}
$('#mainHist').addEventListener('click', e => { const b = e.target.closest('[data-hi]'); if (!b) return; const i = +b.dataset.hi; while (hist.undo.length > i) undo(); $('#mainHistBox').open = false; });
$('#undoBtn').onclick = undo; $('#redoBtn').onclick = redo;

/* ---------- page view ---------- */
const cur = () => state.pages[state.cur];
const canvas = $('#canvas'), svg = $('#overlay'), wrap = $('#pagewrap');
let renderTask = null, renderedKey = '';

async function showPage(i){
  state.cur = Math.max(0, Math.min(state.pages.length - 1, i));
  state.sel = null; state.ordering = null;
  await drawCanvas();
  render();
}
async function drawCanvas(){
  const pg = cur();
  const st = $('#stage'); lastW = st.clientWidth; lastH = st.clientHeight;
  // zoom 1 = the whole page fits in the window, so no scrolling is needed; zoom in from there
  const avail = lastW - 32, top = wrap.getBoundingClientRect().top - st.getBoundingClientRect().top + st.scrollTop;
  const availH = Math.max(200, lastH - top - 20);
  const cssW = Math.max(120, Math.min(avail, availH * pg.w / pg.h)) * state.zoom;
  wrap.style.width = cssW + 'px';
  const scale = cssW / pg.w * (window.devicePixelRatio || 1);
  const key = state.cur + ':' + scale.toFixed(3) + ':' + state.name;
  if (key === renderedKey) return;
  const page = await state.doc.getPage(pg.n + 1);
  const vp = page.getViewport({scale});
  canvas.width = Math.round(vp.width); canvas.height = Math.round(vp.height);
  if (renderTask) { try { renderTask.cancel(); } catch {} }
  renderTask = page.render({canvasContext: canvas.getContext('2d'), viewport: vp});
  try { await renderTask.promise; renderedKey = key; } catch {}
  svg.setAttribute('viewBox', `0 0 ${pg.w} ${pg.h}`);
}
// Only redraw when the space really changes. A scrollbar appearing or vanishing (about 15px) must not trigger a redraw,
// or the page grows, the scrollbar flips, and the page shakes back and forth.
let rz, lastW = 0, lastH = 0, lastTop = 0; const ro = new ResizeObserver(() => { clearTimeout(rz); rz = setTimeout(() => {
  const st = $('#stage'), w = st.clientWidth, h = st.clientHeight, t = wrap.getBoundingClientRect().top - st.getBoundingClientRect().top + st.scrollTop;
  if (Math.abs(w - lastW) < 40 && Math.abs(h - lastH) < 24 && Math.abs(t - lastTop) < 24) return; lastTop = t;
  if (state.doc && !$('#pageArea').hidden && !$('#pagewrap').closest('[hidden]')) drawCanvas();
  if (state.doc && state.view === 'word') wvFit(); }, 150); });
ro.observe($('#stage')); ['#modeBanner', '#restoreBar', '#pageWarn'].forEach(q => $(q) && ro.observe($(q)));

function render(){
  const pg = cur(); if (!pg) return;
  if (document.activeElement !== $('#goPage')) $('#goPage').value = state.cur + 1;
  $('#goPage').max = state.pages.length; $('#pageOf').textContent = `of ${state.pages.length}`;
  $('#pgNum').textContent = state.cur + 1;
  $('#prev').disabled = state.cur === 0; $('#next').disabled = state.cur === state.pages.length - 1;
  document.querySelectorAll('[data-mode]').forEach(b => b.setAttribute('aria-pressed', b.dataset.mode === state.mode));
  svg.setAttribute('class', 'mode-' + state.mode);
  const ord = state.ordering;
  // numbers
  const nums = {}; let n = 0;
  if (ord) ord.forEach((id, i) => nums[id] = i + 1);
  else pg.regions.forEach(r => { if (!r.skip) nums[r.id] = ++n; });
  svg.innerHTML = pg.regions.map(r => {
    const k = KINDS[r.kind], num = nums[r.id];
    const dim = ord ? !num : r.skip;
    const rad = Math.max(7, Math.min(10, pg.w / 60));
    return `<g style="--c:${k.c}" data-id="${r.id}">
      ${r.poly ? `<polygon class="r${dim ? ' skip' : ''}${r.id === state.sel ? ' sel' : ''}" points="${r.poly.map(p => p.join(',')).join(' ')}"></polygon>`
        : `<rect class="r${dim ? ' skip' : ''}${r.id === state.sel ? ' sel' : ''}" x="${r.x}" y="${r.y}" width="${r.w}" height="${r.h}" rx="2"></rect>`}
      ${num ? `<g class="badge"><circle cx="${Math.max(rad, r.x - rad)}" cy="${r.y + rad}" r="${rad}"></circle><text x="${Math.max(rad, r.x - rad)}" y="${r.y + rad}" style="font-size:${rad*1.1}px">${num}</text></g>` : ''}
      ${ord ? '' : `<g class="x" data-del="${r.id}"><title>Delete block</title><circle cx="${r.x + r.w}" cy="${r.y}" r="${rad * 0.85}"></circle><path d="M${r.x + r.w - rad*0.35} ${r.y - rad*0.35}l${rad*0.7} ${rad*0.7}m0 -${rad*0.7}l-${rad*0.7} ${rad*0.7}"></path></g>`}
      ${isField(r) ? fieldMarks(r) : ''}
      ${ord || isField(r) ? '' : `<g class="x sc" data-cut="${r.id}"><title>Cut this block to a shape</title><circle cx="${r.x + r.w - rad * 2}" cy="${r.y}" r="${rad * 0.85}"></circle><text x="${r.x + r.w - rad * 2}" y="${r.y}" style="font-size:${rad * 1.05}px">✂</text></g>`}
      <text class="tag" x="${r.x + r.w - rad * 3.1}" y="${r.y - 2}" text-anchor="end">${isField(r) ? esc(fieldTag(r)) : esc(k.short)}${r.kind === 'img' && !r.alt && !r.deco && !r.skip ? ' · needs alt' : ''}</text>
    </g>`;
  }).join('') + pfMarks(pg) + refMarks(pg) + ocrMarks(pg) + '<rect class="draft" id="draft" x="0" y="0" width="0" height="0" visibility="hidden"></rect><g id="cutDraft"></g>';
  drawCut();
  renderBanner(); renderWarn(); renderList(nums); renderDetail();
  scheduleSave(); wvSoon(); readySoon();
}

function renderBanner(){
  const el = $('#modeBanner');
  if (state.ordering) {
    el.innerHTML = `<div class="banner" role="status"><b>Click the blocks in the order they should be read. ${state.ordering.length} placed. Blocks you do not click will be left out.</b>
      <button type="button" id="ordUndo">Undo last click</button><button type="button" id="ordDone">Done</button><button type="button" id="ordCancel">Cancel</button></div>`;
    $('#ordUndo').onclick = () => { state.ordering.pop(); render(); };
    $('#ordDone').onclick = finishOrdering;
    $('#ordCancel').onclick = () => { state.ordering = null; setMode('select'); };
  } else if (state.mode === 'cut') {
    const t = state.cutTarget && cur().regions.find(r => r.id === state.cutTarget);
    el.innerHTML = `<div class="banner" role="status"><b>${t ? 'Cut this block: outline' : 'Cut a shape: outline'} just what you want. Click point by point, or hold and drag to trace freehand. Click the first point, double-click or press Enter to finish.</b>
      <button type="button" id="cutUndo">Undo last point</button><button type="button" id="cutDone">Finish shape</button><button type="button" id="cutCancel">${t ? 'Cancel' : 'Stop cutting'}</button></div>`;
    $('#cutUndo').onclick = () => { cutPts.pop(); drawCut(); };
    $('#cutDone').onclick = finishCut;
    $('#cutCancel').onclick = () => { cutPts = []; state.cutTarget = null; setMode('select'); };
  } else if (state.mode === 'draw') {
    el.innerHTML = `<div class="banner" role="status"><b>Drag a box around content. Anything already detected inside the box is merged into it.</b><button type="button" id="drawDone">Finish drawing</button></div>`;
    $('#drawDone').onclick = () => setMode('select');
  } else if (state.mode === 'field') {
    el.innerHTML = `<div class="banner" role="status"><b>Form fields: click a printed box or line to make it a field, or drag a box where the field goes. The type, name and tooltip come from the label next to it.</b><button type="button" id="fieldFind">Find fields on this page</button><button type="button" id="fieldDone">Done</button></div>`;
    $('#fieldDone').onclick = () => setMode('select');
    $('#fieldFind').onclick = () => { openForms(); $('#formScope').value = 'page'; $('#formFind').click(); };
  } else el.innerHTML = '';
}
function renderWarn(){
  const pg = cur();
  const nScan = state.pages.filter(p => p.scanned).length, fl = pg.ocrd ? ocrFlagged(pg).length : 0;
  $('#pageWarn').innerHTML = pg.scanned ? `<div class="warn" role="note">This page looks like a scanned image with no real text, so there is nothing to detect yet. Read its text with OCR first, then tag it like any other page.
      <div class="row" style="margin-top:8px"><button type="button" class="sm go" data-ocrgo="cur">Read text on this page</button>${nScan > 1 ? `<button type="button" class="sm" data-ocrgo="scanned">Read all ${nScan} scanned pages</button>` : ''}</div></div>`
    : pg.ocrd ? `<div class="warn ok" role="note">The text on this page was read by OCR. ${fl ? `${fl} word${fl > 1 ? 's' : ''} may be misread${ocrOpt.marks ? ' (marked in orange)' : ''}.` : 'Every word that looked doubtful has been checked.'}
      ${fl ? '<div class="row" style="margin-top:8px"><button type="button" class="sm go" data-ocrgo="verify">Verify text</button></div>' : ''}</div>` : '';
  $('#pageWarn').querySelectorAll('[data-ocrgo]').forEach(b => b.onclick = () => b.dataset.ocrgo === 'verify' ? openVerify() : openOcrRun(b.dataset.ocrgo));
}
function renderList(nums){
  const pg = cur();
  const list = state.ordering ? [...state.ordering.map(id => pg.regions.find(r => r.id === id)), ...pg.regions.filter(r => !state.ordering.includes(r.id))] : pg.regions;
  $('#orderList').innerHTML = list.map(r => {
    const k = KINDS[r.kind], num = nums[r.id];
    const label = isField(r) ? `${FTYPES[r.f.t]}${r.f.t === 'radio' ? ' (' + r.f.on + ')' : ''}: ${r.f.tu || r.f.name || 'no tooltip yet'}${r.f.req ? ', required' : ''}${r.f.remove ? ' (removed from the PDF)' : ''}` : r.kind === 'table' ? (r.title ? r.title + ' (table)' : `Table, ${r.grid.length} rows: ` + r.grid[0].map(c => c.t).join(', ')) : r.kind === 'img' ? (r.deco ? 'Decorative image' : r.alt ? 'Image: ' + r.alt : 'Image, no alt text yet') : showRefs(r.text.split('\n')[0]);
    return `<li class="${num ? '' : 'off'}${r.id === state.sel ? ' on' : ''}" data-id="${r.id}">
      <span class="num" aria-hidden="true">${num || '–'}</span>
      <button type="button" class="pick" data-id="${r.id}"><span class="sr">${num ? num + '. ' : 'Left out. '}</span><b style="--kc:${k.c}">${esc(k.short)}</b><span class="sr">${esc(k.label)}: </span>${esc(label)}</button>
      <span class="mv">${!state.ordering && !r.skip ? `<button type="button" data-up="${r.id}" aria-label="Move up">↑</button><button type="button" data-down="${r.id}" aria-label="Move down">↓</button>` : ''}</span>
    </li>`;
  }).join('') || '<li><span></span><span class="hint">No blocks yet. Click Auto tag page, or use Draw box.</span></li>';
}

/* ---------- side panel detail ---------- */
function renderDetail(){
  if (state.keepDetail) return;
  const d = $('#detail');
  const r = cur().regions.find(r => r.id === state.sel);
  if (r && isField(r)) { d.innerHTML = fieldPanel(r); $('#dDel').onclick = deleteSel; wireFieldPanel(r); return; }
  if (!r) {
    d.innerHTML = `<h2>Select a block</h2><p class="hint">Click a block on the page or in the reading order list.</p>`;
    return;
  }
  const isImg = r.kind === 'img';
  d.innerHTML = `<h2>${esc(KINDS[r.kind].label)}</h2>
    ${r.note ? `<p class="hint">${esc(r.note)}</p>` : ''}
    <div><label for="dKind">Type in Word</label>
      <select id="dKind">${Object.entries(KINDS).map(([k, v]) => `<option value="${k}"${k === r.kind ? ' selected' : ''}>${v.label}</option>`).join('')}</select></div>
    <div><label for="dLang">Language</label><select id="dLang">${langOpts(r.lang || '', `<option value="">Same as the document (${esc(langName(state.lang))})</option>`)}</select></div>
    <label class="chk"><input type="checkbox" id="dInc"${r.skip ? '' : ' checked'}> Include in the Word file</label>
    ${isImg ? `<canvas id="dPrev" class="preview" aria-hidden="true"></canvas>
      <div><label for="dAlt">Alt text</label><textarea id="dAlt" rows="4"${r.deco ? ' disabled' : ''}>${esc(r.alt)}</textarea>
      <p class="hint">Describe what the image shows and why it is there.</p></div>
      <label class="chk"><input type="checkbox" id="dDeco"${r.deco ? ' checked' : ''}> Decorative (kept in Word and marked as decorative, so screen readers skip it)</label>`
    : r.kind === 'table' ? `<div class="row"><button type="button" class="go" id="dEditTbl">Edit table</button></div>
      <div class="scroll" id="dGrid"></div>`
    : r.kind === 'math' ? mathPanel(r)
    : r.kind === 'ul' || r.kind === 'ol' ? `<div class="row"><button type="button" class="go" id="dEditList">Edit list</button></div>
      ${imathPanel(r)}
      ${prevList(r) ? `<label class="chk"><input type="checkbox" id="dCont"${r.cont ? ' checked' : ''}> Continued from the list on page ${prevList(r).page}</label>` : ''}
      <div class="lprev" id="dList">${r.cont && prevList(r) ? contMarkers(r, ensureList(r).items, r.levels, r.start).map((m, i) => `<div style="padding-inline-start:${r.items[i].lvl * 24 + (r.items[i].cont ? 24 : 0)}px">${esc(m)} ${esc(r.items[i].t)}</div>`).join('') : listHTML(ensureList(r))}</div>`
    : `<div><label for="dText">Text</label><textarea id="dText" rows="7">${esc(r.text)}</textarea>
      <p class="hint">${r.kind === 'poem' ? 'One line per line. A blank line starts a new stanza.' : r.kind === 'notes' ? 'One note per line, starting with its number, like "12. Author, title…".' : (r.kind === 'p' ? 'A blank line starts a new paragraph.' : '') + (/\[\^/.test(r.text) ? ' [^3] is a link to note 3.' : '') + (/\]\(#r\d+\)/.test(r.text) ? ' [words](#r12) is a cross-reference link.' : '') + (/\]\((https?:|mailto:)/.test(r.text) ? ' [words](https://…) is a web link.' : '')}</p>
      ${r.kind === 'p' ? `<label class="chk"><input type="checkbox" id="dCarry"${r.carry ? ' checked' : ''}> Carries on the paragraph before it (cut by a column or page end): Word joins them</label>` : ''}
      <div class="row"><button type="button" id="dAddMath" class="sm" title="Turn the selected words into math, or add math at the cursor">∑ Insert math</button></div>
      ${IMATHKINDS.test(r.kind) ? imathPanel(r) : ''}
      <div class="row"><button type="button" id="dAddLink" class="sm"><svg class="ic"><use href="#i-link"/></svg>Add link</button></div>
      <div class="linkform" id="dLinkForm" hidden>
        <div><label for="dLinkText">Link text (what screen readers read out)</label><input type="text" id="dLinkText"></div>
        <div><label for="dLinkUrl">Web address</label><input type="text" id="dLinkUrl" placeholder="https://" spellcheck="false" inputmode="url"></div>
        <p class="hint" id="dLinkTip">Use words that say where the link goes, like "the JAHA study", rather than the address itself.</p>
        <div class="row"><button type="button" class="go sm" id="dLinkOk">Add link</button><button type="button" class="sm" id="dLinkNo">Cancel</button></div>
      </div>
      ${webLinksPanel(r)}</div>
      ${r.kind === 'notes' ? `<p class="hint" id="dNoteSum">${(n => n.length ? `${n.length} note${n.length > 1 ? 's' : ''}: ${esc(noteRange(n))}` : 'No notes found yet.')(notesOf(r))}</p>` : ''}
      ${linksPanel(r)}
      ${r.kind === 'notes' || /\[\^/.test(r.text) ? '<div class="row"><button type="button" id="dLinkNotes">Link notes…</button></div>' : ''}`}
    <div class="row"><button type="button" id="dDel">Delete block</button></div>`;
  $('#dKind').onchange = e => { setKind(r, e.target.value); $('#dKind')?.focus(); };
  $('#dLang').onchange = e => { commit(e.target.value ? 'Set block language to ' + langName(e.target.value) : 'Block language back to the document'); if (e.target.value) r.lang = e.target.value; else delete r.lang; render(); $('#dLang')?.focus(); };
  $('#dInc').onchange = e => { commit(e.target.checked ? 'Included a block' : 'Left out a block'); r.skip = !e.target.checked; const pg = cur(); pg.regions = [...pg.regions.filter(x => !x.skip), ...pg.regions.filter(x => x.skip)]; render(); };
  $('#dDel').onclick = deleteSel;
  if (isImg) {
    let first = true;
    $('#dAlt').oninput = e => { if (first) { commit('Edited alt text'); first = false; } r.alt = e.target.value; scheduleSave(); renderList(numsOf(cur())); refreshTag(r); };
    $('#dDeco').onchange = e => { commit(e.target.checked ? 'Marked image decorative' : 'Unmarked decorative'); r.deco = e.target.checked; render(); };
    drawPreview(r);
  } else {
    let first = true;
    if (r.kind === 'table') { $('#dEditTbl').onclick = () => openTable(r); drawGrid(r); }
    else if (r.kind === 'math') wireMathPanel(r);
    else if (r.kind === 'ul' || r.kind === 'ol') { wireIMath(r); $('#dEditList').onclick = () => openList(r); if ($('#dCont')) $('#dCont').onchange = e => { commit(e.target.checked ? 'Continued a list' : 'Started a new list'); r.cont = e.target.checked; render(); $('#dCont')?.focus(); }; }
    else { $('#dText').oninput = e => { if (first) { commit('Edited text'); first = false; } r.text = e.target.value; scheduleSave(); renderList(numsOf(cur()));
        if ($('#dNoteSum')) { const n = notesOf(r); $('#dNoteSum').textContent = n.length ? `${n.length} note${n.length > 1 ? 's' : ''}: ${noteRange(n)}` : 'No notes found yet.'; } };
      if ($('#dLinkNotes')) $('#dLinkNotes').onclick = openRefs;
      if ($('#dAddMath')) $('#dAddMath').onclick = () => insertInlineMath(r);
      if ($('#dCarry')) $('#dCarry').onchange = e => { commit(e.target.checked ? 'Joined a paragraph to the one before' : 'Started a new paragraph'); if (e.target.checked) r.carry = true; else delete r.carry; render(); $('#dCarry')?.focus(); };
      wireIMath(r);
      wireWebLinks(r); }
  }
}
function setKind(r, k){
  const was = r.kind; if (was === k) return;
  commit('Changed type to ' + KINDS[k].label); r.kind = k;
  if (k === 'field') { if (!r.f) { const b = r.poly ? polyBox(r.poly) : r; delete r.poly; Object.assign(r, b); const nf = makeField(cur(), b, null, {noSnap: true}); r.f = nf.f; r.note = 'A new form field.'; } render(); return; }
  if (k !== 'img' && was === 'img' && !r.text) r.text = textIn(cur(), r);
  if (k === 'table') makeTable(cur(), r);
  if (k === 'math') { if (!r.text) r.text = textIn(cur(), r); setTimeout(() => openMath(r), 0); }
  if (k === 'poem') { makePoem(cur(), r); if (!r.indents) r.text = (r.text || '').replace(/\n\s*\n/g, '\n\n'); }
  if (was === 'poem' && k !== 'img' && k !== 'table') r.text = parsePoem(r.text).map(st => st.map(l => l.t).join(k === 'ul' || k === 'ol' ? '\n' : ' ')).join(k === 'ul' || k === 'ol' ? '\n' : '\n\n');
  if (k === 'notes') { const its = cur().items.filter(it => inShape(center(it), r)); setNotes(r, notesFromLines(its.length ? toLines(its) : r.text.split('\n').map(t => ({text: t})))); }
  if (was === 'table' && k !== 'img') r.text = r.grid.map(row => row.map(c => c.t).filter(Boolean).join(' ')).join(k === 'ul' || k === 'ol' ? '\n' : ' ');
  if ((k === 'ul' || k === 'ol') && !/\n/.test(r.text)) r.text = r.text.split(/(?:^|\s)(?:[•◦▪●■\-–]|\d+[.)])\s+/).map(s => s.trim()).filter(Boolean).join('\n');
  if (k === 'ul' || k === 'ol') {
    if (was === 'ul' || was === 'ol') { ensureList(r); r.levels[0] = k === 'ul' ? 'bullet' : (r.levels[0] === 'bullet' ? 'decimal' : r.levels[0]); r.kind = k; }
    else {
      const L = parseList(toLines(cur().items.filter(it => inShape(center(it), r))));
      delete r.items; delete r.levels;
      if (L.items.length) applyList(r, L); ensureList(r);
      r.kind = k; r.levels[0] = k === 'ul' ? 'bullet' : (r.levels[0] === 'bullet' ? 'decimal' : r.levels[0]);
    }
    if (looksContinued(r)) r.cont = true;
  }
  render();
}
function tableHTML(g){
  return `<table class="tprev"><caption class="hint">Blue = column headers, purple = row headers.</caption>${g.map((row, i) => `<tr>${row.map((c, j) => c.h
    ? `<th scope="${c.s === 'row' ? 'row' : 'col'}">${esc(c.t)}</th>` : `<td>${esc(c.t)}</td>`).join('')}</tr>`).join('')}</table>`;
}
function drawGrid(r){ $('#dGrid').innerHTML = (r.title ? `<p style="margin:0 0 4px;font-weight:600">${esc(r.title)}</p>` : '') + (r.desc ? `<p class="hint" style="margin:0 0 6px">Description: ${esc(r.desc)}</p>` : `<p class="hint" style="margin:0 0 6px">No table description yet.</p>`) + tableHTML(r.grid); }
function numsOf(pg){ const o = {}; let n = 0; pg.regions.forEach(r => { if (!r.skip) o[r.id] = ++n; }); return o; }
function refreshTag(r){
  const t = svg.querySelector(`g[data-id="${r.id}"] .tag`);
  if (t) t.textContent = KINDS[r.kind].short + (!r.alt && !r.deco && !r.skip ? ' · needs alt' : '');
}
function drawPreview(r){
  const c = $('#dPrev'); if (!c || !canvas.width) return;
  const s = canvas.width / cur().w;
  const sw = Math.max(1, r.w * s), sh = Math.max(1, r.h * s);
  const k = Math.min(1, 640 / sw);
  c.width = sw * k; c.height = sh * k;
  c.getContext('2d').drawImage(canvas, r.x * s, r.y * s, sw, sh, 0, 0, c.width, c.height);
}
function deleteSel(){ if (state.sel) deleteRegion(state.sel); }
window.deleteSelected = () => state.sel && state.mode !== 'cut' && deleteSel();
function deleteRegion(id){
  const pg = cur();
  const was = pg.regions.find(r => r.id === id);
  commit('Deleted a block'); pg.regions = pg.regions.filter(r => r.id !== id); if (state.sel === id) state.sel = null; render();
  say(isField(was) && was.f.src ? 'Field taken out of the reading order. It stays in the PDF; click its dashed outline to put it back, or tick Remove this field from the PDF to delete it.' : 'Block deleted. Press Undo to bring it back.');
}
function say(t){ const l = $('#live'); l.textContent = ''; setTimeout(() => l.textContent = t, 30); if (typeof toast === 'function' && !QUIETSAY.test(t)) toast(t); }
const QUIETSAY = /^(Page|Slide|PDF page) \d+|^(Word|Page) view|^Restore|^Opened as|^Press |^Selected |^Dragging|^Something went wrong|^Text size|^Animations/;

/* ---------- table editor ---------- */
const tdlg = $('#tblDlg'); let ed = null;
async function openTable(r){
  if (!r.layout) makeTable(cur(), r);
  ed = {r, g: r.grid.map(row => row.map(c => ({...c}))), a: [0, 0], b: [0, 0],
    lay: {xs: r.layout.xs.slice(), ys: r.layout.ys.slice(), titleY: r.layout.titleY}, mode: 'move', synced: true, hist: [], fut: []};
  $('#edTitleTxt').value = r.title || ''; $('#edTitleStyle').value = r.titleStyle || 'caption'; $('#edDesc').value = r.desc || '';
  ed.cur = edSnap(); syncEdHist(); $('#edConfirm').hidden = true;
  drawEd(); setLy('move'); $('#lyStatus').textContent = '';
  tdlg.showModal(); tdlg.scrollTop = 0; $('[data-ly="move"]').focus();
  await drawLyImage(r);
}
/* the real table, drawn sharp from the PDF, with the layout lines on top */
async function drawLyImage(r){
  const pad = 6, box = {x: Math.max(0, r.x - pad), y: Math.max(0, r.y - pad)}; const pg = cur();
  box.w = Math.min(pg.w, r.x + r.w + pad) - box.x; box.h = Math.min(pg.h, r.y + r.h + pad) - box.y;
  ed.view = box;
  const page = await state.doc.getPage(pg.n + 1);
  const scale = Math.min(4, Math.max(2, 1600 / box.w));
  const vp = page.getViewport({scale, offsetX: -box.x * scale, offsetY: -box.y * scale});
  const c = $('#lyCanvas'); c.width = Math.round(box.w * scale); c.height = Math.round(box.h * scale); $('#lyBox').style.setProperty('--ar', (box.w / box.h).toFixed(4)); // lets the picture shrink to fit the window's height
  const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  $('#lySvg').setAttribute('viewBox', `${box.x} ${box.y} ${box.w} ${box.h}`);
  drawLy();
  try { await page.render({canvasContext: ctx, viewport: vp}).promise; } catch {}
}
const LYHINT = {
  move: 'Drag an orange line to move it. Click the x on a line (left end for rows, bottom end for columns) to remove it.',
  row: 'Press and hold on the table where a new row should start, drag to line it up, then let go to place it. Esc cancels.',
  col: 'Press and hold on the table where a new column should start, drag to line it up, then let go to place it. Esc cancels.',
  title: 'Press and hold just below the title, drag to line it up, then let go. Everything above the purple line becomes the table title.',
  ch: 'Click cells to make them column headers (blue, Col H). Column headers describe the cells below them.',
  rh: 'Click cells to make them row headers (purple, Row H). Row headers describe the cells to their right.',
  dc: 'Click cells to make them ordinary data cells.',
};
function setLy(m){
  ed.mode = m;
  document.querySelectorAll('[data-ly]').forEach(b => b.setAttribute('aria-pressed', b.dataset.ly === m));
  $('#lySvg').setAttribute('class', 'm-' + m);
  $('#lyHint').textContent = LYHINT[m];
}
document.querySelectorAll('[data-ly]').forEach(b => b.onclick = () => setLy(b.dataset.ly));
function lyBounds(){
  const r = ed.r, top = ed.lay.titleY ?? r.y;
  return {r, top, yb: [top, ...ed.lay.ys.filter(y => y > top + 2 && y < r.y + r.h - 2).sort((a, b) => a - b), r.y + r.h],
    xb: [r.x, ...ed.lay.xs.filter(x => x > r.x + 2 && x < r.x + r.w - 2).sort((a, b) => a - b), r.x + r.w]};
}
function drawLy(){
  if (!ed || !ed.view) return;
  const {r, top, yb, xb} = lyBounds(), v = ed.view, rad = Math.max(4, v.w / 110);
  const xh = (cx, cy, kind, i) => `<g class="xh" data-rm="${kind}" data-i="${i}"><title>Remove this line</title><circle cx="${cx}" cy="${cy}" r="${rad}"></circle><path d="M${cx - rad*0.4} ${cy - rad*0.4}l${rad*0.8} ${rad*0.8}m0 -${rad*0.8}l-${rad*0.8} ${rad*0.8}"></path></g>`;
  let o = '';
  if (ed.synced) ed.g.forEach((row, i) => row.forEach((c, j) => { if (c.h && yb[i + 1] !== undefined && xb[j + 1] !== undefined)
    o += `<rect class="hc${c.s === 'row' ? ' rh' : ''}" x="${xb[j]}" y="${yb[i]}" width="${xb[j+1] - xb[j]}" height="${yb[i+1] - yb[i]}"></rect><text class="hl${c.s === 'row' ? ' rh' : ''}" x="${xb[j+1] - 2}" y="${yb[i] + 8}" text-anchor="end">${c.s === 'row' ? 'Row H' : 'Col H'}</text>`; }));
  if (ed.lay.titleY !== null) o += `<rect class="tband" x="${r.x}" y="${r.y}" width="${r.w}" height="${top - r.y}"></rect><line class="tl" x1="${r.x}" x2="${r.x + r.w}" y1="${top}" y2="${top}"></line>${xh(r.x + r.w - rad * 1.4, top, 't', 0)}`;
  if (lyGrid.on) { const st = lyStep(); let gp = '';
    for (let gx = r.x + st, k = 1; gx < r.x + r.w - 0.1; gx += st, k++) gp += `M${gx} ${r.y}V${r.y + r.h}`;
    for (let gy = r.y + st, k = 1; gy < r.y + r.h - 0.1; gy += st, k++) gp += `M${r.x} ${gy}H${r.x + r.w}`;
    o = `<path class="grid" d="${gp}"></path>` + o; }
  o += `<rect class="frame" x="${r.x}" y="${r.y}" width="${r.w}" height="${r.h}"></rect>`;
  ed.lay.ys.forEach((y, i) => { o += `<line class="hit" data-ln="y" data-i="${i}" x1="${r.x}" x2="${r.x + r.w}" y1="${y}" y2="${y}"></line><line class="ln" x1="${r.x}" x2="${r.x + r.w}" y1="${y}" y2="${y}"></line>${xh(r.x + rad * 1.2, y, 'y', i)}`; });
  ed.lay.xs.forEach((x, i) => { o += `<line class="hit" data-ln="x" data-i="${i}" x1="${x}" x2="${x}" y1="${top}" y2="${r.y + r.h}"></line><line class="ln" x1="${x}" x2="${x}" y1="${top}" y2="${r.y + r.h}"></line>${xh(x, r.y + r.h - rad * 1.2, 'x', i)}`; });
  const gh = ed.ghost; // the line being placed: follows the pointer, and is only added when the button is let go
  if (gh) o += gh.k === 'x' ? `<line class="ghost${gh.down ? ' down' : ''}" x1="${gh.v}" x2="${gh.v}" y1="${top}" y2="${r.y + r.h}"></line>`
    : `<line class="ghost${gh.down ? ' down' : ''}${gh.k === 't' ? ' t' : ''}" x1="${r.x}" x2="${r.x + r.w}" y1="${gh.v}" y2="${gh.v}"></line>`;
  $('#lySvg').innerHTML = o;
  $('#lyStatus').textContent = `${yb.length - 1} rows and ${xb.length - 1} columns` + (ed.lay.titleY !== null ? ', with a title above.' : '.') + (ed.synced ? '' : ' Rows or columns were changed by hand in the cells below, so the shading on the picture is hidden until you change a line here.');
}
/* ---------- table editor history: every change is remembered, with a name ---------- */
function edSnap(){ return JSON.stringify({g: ed.g, lay: ed.lay, synced: ed.synced, title: $('#edTitleTxt').value, desc: $('#edDesc').value, ts: $('#edTitleStyle').value}); }
function edRecord(label){
  if (!ed) return; const now = edSnap(); if (now === ed.cur) return;
  ed.hist.push({label, s: ed.cur}); if (ed.hist.length > 200) ed.hist.shift(); ed.fut = []; ed.cur = now; syncEdHist();
}
function edApply(s){
  const o = JSON.parse(s); ed.g = o.g; ed.lay = o.lay; ed.synced = o.synced;
  $('#edTitleTxt').value = o.title; $('#edDesc').value = o.desc; $('#edTitleStyle').value = o.ts;
  ed.a = [0, 0]; ed.b = [0, 0]; ed.focus = null; drawEd(); drawLy();
}
let edTyping = null;
function flushTyping(){ if (edTyping) { clearTimeout(edTyping.t); const l = edTyping.label; edTyping = null; edRecord(l); } }
function typed(label){ if (edTyping) clearTimeout(edTyping.t); edTyping = {label, t: setTimeout(flushTyping, 700)}; }
function edUndo(){ flushTyping(); const h = ed.hist.pop(); if (!h) return; ed.fut.push({label: h.label, s: ed.cur}); ed.cur = h.s; edApply(h.s); syncEdHist(); say('Undone: ' + h.label); }
function edRedo(){ flushTyping(); const f = ed.fut.pop(); if (!f) return; ed.hist.push({label: f.label, s: ed.cur}); ed.cur = f.s; edApply(f.s); syncEdHist(); say('Redone: ' + f.label); }
function syncEdHist(){
  const u = $('#edUndo'), r = $('#edRedo'), h = ed.hist[ed.hist.length - 1], f = ed.fut[ed.fut.length - 1];
  u.disabled = !h; r.disabled = !f;
  u.title = h ? `Undo: ${h.label} (Ctrl+Z)` : 'Nothing to undo'; r.title = f ? `Redo: ${f.label} (Ctrl+Y)` : 'Nothing to redo';
  u.setAttribute('aria-label', h ? 'Undo: ' + h.label : 'Undo'); r.setAttribute('aria-label', f ? 'Redo: ' + f.label : 'Redo');
  $('#edHist').innerHTML = ed.hist.length ? ed.hist.map((x, i) => `<li><button type="button" data-hi="${i}">${esc(x.label)}</button></li>`).reverse().join('') : '<li class="now">No changes yet.</li>';
}
$('#edUndo').onclick = () => edUndo(); $('#edRedo').onclick = () => edRedo();
$('#edHist').addEventListener('click', e => { const b = e.target.closest('[data-hi]'); if (!b) return; const i = +b.dataset.hi; while (ed.hist.length > i) edUndo(); $('#edHistBox').open = false; });
$('#edGrid').addEventListener('input', () => typed('Edited cell text'));
$('#edTitleTxt').addEventListener('input', () => typed('Edited title'));
$('#edDesc').addEventListener('input', () => typed('Edited description'));
$('#edTitleStyle').addEventListener('change', () => edRecord('Changed title style'));
tdlg.addEventListener('keydown', e => {
  if (!ed) return;
  const k = e.key.toLowerCase(), mod = e.ctrlKey || e.metaKey, typing = /INPUT|TEXTAREA|SELECT/.test(e.target.tagName);
  if (mod && k === 'z') { e.preventDefault(); e.shiftKey ? edRedo() : edUndo(); }
  else if (mod && k === 'y') { e.preventDefault(); edRedo(); }
  else if (mod && k === 's') { e.preventDefault(); $('#edSave').click(); }
  else if (e.key === 'Escape' && ed.ghost && ed.ghost.down) { e.preventDefault(); ed.ghost = null; drawLy(); say('Line not added.'); }
  else if (!mod && !typing && k === 'g') { e.preventDefault(); $('#lyGrid').click(); }
  else if (e.key === 'Escape' && !e.target.closest('details[open]')) { e.preventDefault(); if ($('#edConfirm').hidden) askClose(); else $('#edKeep').click(); }
  else if (!mod && !typing && /^[1-7]$/.test(e.key)) { e.preventDefault(); setLy(['move', 'row', 'col', 'title', 'ch', 'rh', 'dc'][+e.key - 1]); }
}, true);
function askClose(){ flushTyping(); if (ed && ed.hist.length) { $('#edConfirm').hidden = false; $('#edKeep').focus(); } else tdlg.close(); }
tdlg.addEventListener('cancel', e => { e.preventDefault(); askClose(); });
$('#edDiscard').onclick = () => tdlg.close();
$('#edKeep').onclick = () => { $('#edConfirm').hidden = true; $('[data-ly="move"]').focus(); };

function lyChanged(msg){ // the lines moved: refill the cells from the PDF text, keeping header choices where cells still exist
  const res = buildGrid(cur(), ed.r, ed.lay, ed.synced ? ed.g : null);
  if (!ed.synced) res.grid.forEach((row, i) => row.forEach(c => c.h = i === 0));
  ed.g = res.grid; ed.synced = true;
  if (ed.lay.titleY !== null) $('#edTitleTxt').value = res.title; 
  ed.a = [0, 0]; ed.b = [0, 0];
  drawEd(); drawLy(); if (msg) { say(msg); edRecord(msg.replace(/\..*$/, '')); }
}
const lySvg = $('#lySvg'); let lyDrag = null;
const lyPt = e => { const p = lySvg.createSVGPoint(); p.x = e.clientX; p.y = e.clientY; const q = p.matrixTransform(lySvg.getScreenCTM().inverse()); return [q.x, q.y]; };
lySvg.addEventListener('pointerdown', e => {
  if (!ed) return;
  const [x, y] = lyPt(e), r = ed.r;
  const rm = e.target.closest('[data-rm]');
  if (rm) { e.preventDefault(); const k = rm.dataset.rm, i = +rm.dataset.i;
    if (k === 't') ed.lay.titleY = null; else (k === 'y' ? ed.lay.ys : ed.lay.xs).splice(i, 1);
    if (k === 't') $('#edTitleTxt').value = '';
    lyChanged(k === 't' ? 'Title area removed.' : 'Line removed.'); return; }
  if (!inside([x, y], {x: r.x - 4, y: r.y - 4, w: r.w + 8, h: r.h + 8})) return;
  if (ed.mode === 'move') {
    const ln = e.target.closest('[data-ln]'); if (!ln) return;
    lyDrag = {k: ln.dataset.ln, i: +ln.dataset.i}; lySvg.setPointerCapture(e.pointerId); e.preventDefault();
  } else if (ed.mode === 'row' || ed.mode === 'col' || ed.mode === 'title') {
    e.preventDefault(); lySvg.setPointerCapture(e.pointerId);
    ed.ghost = {k: ed.mode === 'col' ? 'x' : ed.mode === 'row' ? 'y' : 't', v: 0, down: true}; ghostAt(x, y); drawLy(); }
  else if (ed.mode === 'ch' || ed.mode === 'rh' || ed.mode === 'dc') {
    if (!ed.synced) { say('Change a line first so the picture matches the cells.'); return; }
    const {yb, xb} = lyBounds();
    const i = yb.findIndex((v, k) => k < yb.length - 1 && y >= v && y < yb[k + 1]), j = xb.findIndex((v, k) => k < xb.length - 1 && x >= v && x < xb[k + 1]);
    if (i < 0 || j < 0 || !ed.g[i] || !ed.g[i][j]) return;
    setCell(ed.g[i][j], ed.mode); drawEd(); drawLy(); edRecord(`Row ${i + 1}, column ${j + 1}: ${cellName(ed.g[i][j]).slice(2)}`);
    say(`Row ${i + 1}, column ${j + 1} is now ${cellName(ed.g[i][j])}.`);
  }
});
// grid: a light grid over the table picture; lines being placed or moved snap to it
const lyGrid = (() => { let o = {}; try { o = JSON.parse(localStorage.getItem('pdf2word:lyGrid') || '{}'); } catch {} return {on: !!o.on, size: o.size || 'm', snap: o.snap !== false}; })();
const lyStep = () => { const r = ed.r, base = Math.max(r.w, r.h); return {s: base / 80, m: base / 40, l: base / 20}[lyGrid.size] || base / 40; };
const lySnap = (v, o) => { if (!lyGrid.on || !lyGrid.snap) return v; const st = lyStep(); return o + Math.round((v - o) / st) * st; };
function saveGrid(){ try { localStorage.setItem('pdf2word:lyGrid', JSON.stringify(lyGrid)); } catch {}
  $('#lyGrid').setAttribute('aria-pressed', lyGrid.on); $('#lyGridOpts').hidden = !lyGrid.on; $('#lyGridSize').value = lyGrid.size; $('#lySnap').checked = lyGrid.snap; if (ed) drawLy(); }
$('#lyGrid').onclick = () => { lyGrid.on = !lyGrid.on; saveGrid(); say(lyGrid.on ? 'Grid on.' : 'Grid off.'); };
$('#lyGridSize').onchange = e => { lyGrid.size = e.target.value; saveGrid(); };
$('#lySnap').onchange = e => { lyGrid.snap = e.target.checked; saveGrid(); };
saveGrid();
function ghostAt(x, y){
  const g = ed.ghost, r = ed.r;
  g.v = g.k === 'x' ? Math.max(r.x + 1, Math.min(r.x + r.w - 1, lySnap(x, r.x))) : g.k === 't' ? Math.max(r.y + 2, Math.min(r.y + r.h - 4, lySnap(y, r.y))) : Math.max(r.y + 1, Math.min(r.y + r.h - 1, lySnap(y, r.y)));
}
let lyRaf = 0; const lyDraw = () => { if (!lyRaf) lyRaf = requestAnimationFrame(() => { lyRaf = 0; drawLy(); }); };
lySvg.addEventListener('pointermove', e => {
  if (!ed) return;
  const [x, y] = lyPt(e), r = ed.r;
  if (lyDrag) {
    if (lyDrag.k === 'y') ed.lay.ys[lyDrag.i] = Math.max(r.y + 1, Math.min(r.y + r.h - 1, lySnap(y, r.y)));
    else ed.lay.xs[lyDrag.i] = Math.max(r.x + 1, Math.min(r.x + r.w - 1, lySnap(x, r.x)));
    lyDraw(); return;
  }
  // hovering in a line mode shows where the line would go
  const k = ed.mode === 'col' ? 'x' : ed.mode === 'row' ? 'y' : ed.mode === 'title' ? 't' : null;
  if (!k) { if (ed.ghost) { ed.ghost = null; lyDraw(); } return; }
  const over = inside([x, y], {x: r.x - 4, y: r.y - 4, w: r.w + 8, h: r.h + 8});
  if (!over && !(ed.ghost && ed.ghost.down)) { if (ed.ghost) { ed.ghost = null; lyDraw(); } return; }
  if (!ed.ghost) ed.ghost = {k, v: 0, down: false};
  ghostAt(x, y); lyDraw();
});
lySvg.addEventListener('pointerleave', () => { if (ed && ed.ghost && !ed.ghost.down) { ed.ghost = null; lyDraw(); } });
lySvg.addEventListener('pointerup', () => {
  if (lyDrag) { lyDrag = null; lyChanged('Line moved.'); return; }
  const g = ed && ed.ghost; if (!g || !g.down) return;
  ed.ghost = null;
  if (g.k === 'x') { ed.lay.xs.push(g.v); lyChanged('Column line added.'); }
  else if (g.k === 'y') { ed.lay.ys.push(g.v); lyChanged('Row line added.'); }
  else { ed.lay.titleY = g.v; lyChanged('Title area set.'); }
});
lySvg.addEventListener('pointercancel', () => { if (ed && ed.ghost) { ed.ghost = null; drawLy(); } });
$('#lyAuto').onclick = () => { ed.lay = autoLayout(cur(), ed.r); ed.synced = false; lyChanged('Lines detected again.'); };
$('#lyClear').onclick = () => { ed.lay.xs = []; ed.lay.ys = []; lyChanged('All row and column lines removed. Add your own.'); };
$('#lyNoTitle').onclick = () => { ed.lay.titleY = null; $('#edTitleTxt').value = ''; lyChanged('No title. The top area is part of the table again.'); };
const selBox = () => ({r0: Math.min(ed.a[0], ed.b[0]), r1: Math.max(ed.a[0], ed.b[0]), c0: Math.min(ed.a[1], ed.b[1]), c1: Math.max(ed.a[1], ed.b[1])});
function drawEd(){
  const g = ed.g;
  $('#edGrid').innerHTML = `<table class="ed"><thead><tr><th aria-hidden="true"></th>${g[0].map((_, j) => `<th scope="col"><button type="button" class="hd" data-colsel="${j}" aria-label="Select column ${j + 1}">Col ${j + 1}</button></th>`).join('')}</tr></thead><tbody>${g.map((row, i) =>
    `<tr><th scope="row"><button type="button" class="hd" data-rowsel="${i}" aria-label="Select row ${i + 1}">Row ${i + 1}</button></th>${row.map((c, j) =>
      `<td class="${c.h ? 'h' : ''}${c.h && c.s === 'row' ? ' rh' : ''}"><span class="tg" aria-hidden="true">${!c.h ? 'Data' : c.s === 'row' ? 'Row header' : 'Column header'}</span><textarea rows="1" data-r="${i}" data-c="${j}" aria-label="Row ${i + 1}, column ${j + 1}, ${cellName(c).slice(2)}">${esc(c.t)}</textarea></td>`).join('')}</tr>`).join('')}</tbody></table>`;
  markSel();
}
function markSel(){
  const {r0, r1, c0, c1} = selBox();
  $('#edGrid').querySelectorAll('textarea').forEach(t => { const i = +t.dataset.r, j = +t.dataset.c; t.parentElement.classList.toggle('s', i >= r0 && i <= r1 && j >= c0 && j <= c1); });
  const n = (r1 - r0 + 1) * (c1 - c0 + 1);
  $('#edSel').textContent = n === 1 ? `Selected: row ${r0 + 1}, column ${c0 + 1} (${cellName(ed.g[r0][c0]).slice(2)})` : `Selected: rows ${r0 + 1} to ${r1 + 1}, columns ${c0 + 1} to ${c1 + 1} (${n} cells)`;
  const top = headRows(ed.g);
  $('#edNote').textContent = top ? `The top ${top === 1 ? 'row is a header row' : top + ' rows are header rows'} in Word and will repeat on each page.` : 'There is no header row at the top yet. Most data tables need one.';
}
function focusCell(i, j){ $('#edGrid').querySelector(`textarea[data-r="${i}"][data-c="${j}"]`)?.focus(); }
$('#edGrid').addEventListener('pointerdown', e => {
  const t = e.target.closest('textarea');
  if (t && e.shiftKey) { e.preventDefault(); ed.b = [+t.dataset.r, +t.dataset.c]; markSel(); } // Shift+click extends the selection without moving focus
});
$('#edGrid').addEventListener('mousedown', e => { if (e.shiftKey && e.target.closest('textarea')) e.preventDefault(); });
$('#edGrid').addEventListener('focusin', e => {
  const t = e.target; if (t.tagName !== 'TEXTAREA') return;
  const at = [+t.dataset.r, +t.dataset.c];
  if (ed.focus && ed.focus[0] === at[0] && ed.focus[1] === at[1]) return;
  ed.focus = at;
  ed.a = at; ed.b = at; markSel();
});
$('#edGrid').addEventListener('input', e => { const t = e.target; if (t.dataset.r) ed.g[+t.dataset.r][+t.dataset.c].t = t.value; });
$('#edGrid').addEventListener('keydown', e => {
  const t = e.target; if (t.tagName !== 'TEXTAREA') return;
  const i = +t.dataset.r, j = +t.dataset.c, R = ed.g.length, C = ed.g[0].length;
  const mv = {ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1]}[e.key];
  if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); if (i + 1 < R) focusCell(i + 1, j); return; }
  if (!mv) return;
  if (e.shiftKey) { e.preventDefault(); ed.b = [Math.max(0, Math.min(R - 1, ed.b[0] + mv[0])), Math.max(0, Math.min(C - 1, ed.b[1] + mv[1]))]; markSel(); return; }
  const atStart = t.selectionStart === 0 && t.selectionEnd === 0, atEnd = t.selectionStart === t.value.length;
  if (mv[0] || (mv[1] < 0 && atStart) || (mv[1] > 0 && atEnd)) {
    const ni = i + mv[0], nj = j + mv[1];
    if (ni >= 0 && ni < R && nj >= 0 && nj < C) { e.preventDefault(); focusCell(ni, nj); }
  }
});
$('#edGrid').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  const R = ed.g.length, C = ed.g[0].length;
  if (b.dataset.rowsel) { const i = +b.dataset.rowsel; ed.a = [i, 0]; ed.b = [i, C - 1]; }
  else if (b.dataset.colsel) { const j = +b.dataset.colsel; ed.a = [0, j]; ed.b = [R - 1, j]; }
  markSel();
});
function edDo(fn, focusAt, structural){
  const keep = focusAt || [selBox().r0, selBox().c0];
  const shape = ed.g.length + 'x' + ed.g[0].length;
  fn();
  if (structural !== false && shape !== ed.g.length + 'x' + ed.g[0].length) ed.synced = false;
  drawEd(); drawLy(); edRecord(ed.nextLabel || 'Changed cells');
  const R = ed.g.length, C = ed.g[0].length;
  ed.a = [Math.min(ed.a[0], R - 1), Math.min(ed.a[1], C - 1)]; ed.b = [Math.min(ed.b[0], R - 1), Math.min(ed.b[1], C - 1)];
  markSel();
  const fi = Math.min(keep[0], R - 1), fj = Math.min(keep[1], C - 1);
  ed.focus = [fi, fj]; focusCell(fi, fj); // keeps the selection, since focus lands on the remembered cell
}
const eachSel = f => { const {r0, r1, c0, c1} = selBox(); for (let i = r0; i <= r1; i++) for (let j = c0; j <= c1; j++) f(ed.g[i][j], i, j); };
const blankRow = () => ed.g[0].map(() => ({t: '', h: false}));
const edActs = {
  edHead: () => edDo(() => eachSel(c => setCell(c, 'ch'))),
  edHeadR: () => edDo(() => eachSel(c => setCell(c, 'rh'))),
  edData: () => edDo(() => eachSel(c => setCell(c, 'dc'))),
  edRowH: () => edDo(() => { const {r0, r1} = selBox(); for (let i = r0; i <= r1; i++) ed.g[i].forEach(c => setCell(c, 'ch')); }),
  edColH: () => edDo(() => { const {c0, c1} = selBox(); ed.g.forEach(row => { for (let j = c0; j <= c1; j++) if (!row[j].h || row[j].s === 'row') setCell(row[j], 'rh'); }); }),
  edRowA: () => edDo(() => { const {r0} = selBox(); ed.g.splice(r0, 0, blankRow()); ed.a = ed.b = [r0, selBox().c0]; }),
  edRowB: () => edDo(() => { const {r1} = selBox(); ed.g.splice(r1 + 1, 0, blankRow()); ed.a = ed.b = [r1 + 1, selBox().c0]; }, null),
  edColL: () => edDo(() => { const {c0} = selBox(); ed.g.forEach(row => row.splice(c0, 0, {t: '', h: false})); ed.a = ed.b = [selBox().r0, c0]; }),
  edColR: () => edDo(() => { const {c1} = selBox(); ed.g.forEach(row => row.splice(c1 + 1, 0, {t: '', h: false})); ed.a = ed.b = [selBox().r0, c1 + 1]; }),
  edRowDel: () => edDo(() => { const {r0, r1} = selBox(); if (r1 - r0 + 1 >= ed.g.length) return; ed.g.splice(r0, r1 - r0 + 1); ed.a = ed.b = [Math.min(r0, ed.g.length - 1), selBox().c0]; }),
  edColDel: () => edDo(() => { const {c0, c1} = selBox(); if (c1 - c0 + 1 >= ed.g[0].length) return; ed.g.forEach(row => row.splice(c0, c1 - c0 + 1)); ed.a = ed.b = [selBox().r0, Math.min(c0, ed.g[0].length - 1)]; }),
  edMergeR: () => edDo(() => { // join the selected rows into one (for text that wrapped onto two lines in the PDF)
    const {r0, r1} = selBox(); if (r1 === r0) return;
    const merged = ed.g[r0].map((c, j) => ({t: ed.g.slice(r0, r1 + 1).map(row => row[j].t).filter(Boolean).join(' '), h: c.h, ...(c.s ? {s: c.s} : {})}));
    ed.g.splice(r0, r1 - r0 + 1, merged); ed.a = ed.b = [r0, selBox().c0]; }),
  edRebuild: () => { lyChanged('Cells refilled from the page.'); focusCell(0, 0); },
};
const ACT_LABEL = {edHead: 'Made column headers', edHeadR: 'Made row headers', edData: 'Made data cells', edRowH: 'Row set to column headers', edColH: 'Column set to row headers',
  edRowA: 'Added a row above', edRowB: 'Added a row below', edColL: 'Added a column left', edColR: 'Added a column right', edRowDel: 'Deleted rows', edColDel: 'Deleted columns', edMergeR: 'Joined rows'};
Object.entries(edActs).forEach(([id, f]) => $('#' + id).onclick = () => { flushTyping(); ed.nextLabel = ACT_LABEL[id]; f(); ed.nextLabel = null; });
$('#edCancel').onclick = askClose;
$('#edSave').onclick = () => {
  flushTyping();
  commit('Edited a table'); ed.r.grid = ed.g.map(row => row.map(c => ({t: c.t.trim(), h: c.h, ...(c.h && c.s ? {s: c.s} : {})})));
  ed.r.layout = ed.lay; ed.r.title = $('#edTitleTxt').value.trim(); ed.r.titleStyle = $('#edTitleStyle').value; ed.r.desc = $('#edDesc').value.trim();
  tdlg.close(); render(); say('Table saved.');
};
tdlg.addEventListener('close', () => { ed = null; document.querySelector(`.pick[data-id="${state.sel}"]`)?.focus(); });

/* ---------- seeing your links: every reference, where it points, and whether that is right ---------- */
const supsCache = new WeakMap();
function pageSups(pg){ // raised numbers on a PDF page, with the text they sit after (or, in a notes list, before)
  if (!supsCache.has(pg)) supsCache.set(pg, markSups(pg.items).filter(i => i.sup && /\d/.test(i.str)).map(i => ({n: expandNums(i.str.replace(/[^\d,–-]/g, ''))[0], i, c: center(i), hc: center(i.host), before: i.before})));
  return supsCache.get(pg);
}
function linkIndex(){ // all references in reading order, each with the note it reaches (or null)
  const flow = docFlow(), find = noteTargets(flow), refs = [], uses = new Map();
  flow.forEach((f, pos) => textsOf(f.r).forEach(t => { for (const m of t.matchAll(REFTOK)) {
    const L = find(m[1], pos, m[2]), note = L && L.notes.find(x => x.n === m[1]);
    const a = Math.max(0, m.index - 70), plain = s => s.replace(REFTOK, (q, n) => supText(n));
    const ref = {r: f.r, pi: f.pi, n: m[1], L, note, lpi: L ? flow[L.i].pi : null, lr: L ? flow[L.i].r : null,
      before: (a ? '…' : '') + plain(t.slice(a, m.index)), after: plain(t.slice(m.index + m[0].length, m.index + m[0].length + 30))};
    refs.push(ref); if (L) { const k = L.i + '|' + m[1]; if (!uses.has(k)) uses.set(k, []); uses.get(k).push(ref); }
  } }));
  const lists = flow.map((f, i) => f.r.kind === 'notes' ? {i, r: f.r, pi: f.pi, notes: notesOf(f.r)} : null).filter(Boolean);
  return {refs, uses, lists, flow};
}
const SUPD = {0: '⁰', 1: '¹', 2: '²', 3: '³', 4: '⁴', 5: '⁵', 6: '⁶', 7: '⁷', 8: '⁸', 9: '⁹'};
const supText = n => String(n).replace(/\d/g, d => SUPD[d]);
const showRefs = t => String(t).replace(/\[([^\]\[]+)\]\(((?:https?:\/\/|mailto:)[^)\s]+)\)/g, '$1').replace(/\[([^\]\[]+)\]\(#r\d+\)/g, '$1').replace(REFTOK, (m, n) => supText(n)); // for labels: [^4] reads as ⁴, links read as their words
async function jumpTo(pi, id){
  if (pi !== state.cur) await showPage(pi);
  state.sel = id; render();
  svg.querySelector(`g[data-id="${id}"]`)?.scrollIntoView({block: 'center', behavior: 'smooth'});
  document.querySelector(`.pick[data-id="${id}"]`)?.focus();
}
function refMarks(pg){ // rings on the page: green = linked to a note, red = not linked
  if (state.ordering || !pg.regions.some(r => r.kind === 'notes' || /\[\^/.test(textsOf(r).join(' '))) && !state.pages.some(p => p.regions.some(r => r.kind === 'notes'))) return '';
  const idx = linkIndex(), live = pg.regions.filter(r => !r.skip);
  return pageSups(pg).map(sp => {
    const R = live.find(r => inShape(sp.c, r)) || live.find(r => inShape(sp.hc, r)); if (!R || !sp.n) return '';
    if (R.imath && R.imath.some(b => b.rects && b.rects.some(q => sp.c[0] >= q.x - 0.5 && sp.c[0] <= q.x + q.w + 0.5 && sp.c[1] >= q.y - 1 && sp.c[1] <= q.y + q.h + 1))) return ''; // a power inside math, not a note number
    const rad = Math.max(5, sp.i.size * 0.95), cx = sp.c[0], cy = sp.c[1];
    let cls, tip, jump = '';
    if (R.kind === 'notes' && sp.before) {
      const L = idx.lists.find(l => l.r === R), u = L && idx.uses.get(L.i + '|' + sp.n);
      if (u && u.length) { cls = 'ok'; tip = `Note ${sp.n}: referred to on page ${u.map(x => state.pages[x.pi].n + 1).join(', ')}. Click to go there.`; jump = `data-jpi="${u[0].pi}" data-jid="${u[0].r.id}"`; }
      else { cls = 'warn'; tip = `Note ${sp.n}: nothing in the text links here yet.`; }
    } else {
      const ref = idx.refs.find(x => x.r === R && x.n === String(sp.n));
      if (ref && ref.note) { cls = 'ok'; tip = `Linked to note ${sp.n} on page ${state.pages[ref.lpi].n + 1}: ${ref.note.t.slice(0, 90)}. Click to go there.`; jump = `data-jpi="${ref.lpi}" data-jid="${ref.lr.id}"`; }
      else if (ref) { cls = 'bad'; tip = `Reference ${sp.n} has no note with that number.`; }
      else { cls = 'bad'; tip = `Raised number ${sp.n} is not linked. Open Link notes to link it.`; }
    }
    return `<g class="refmk ${cls}" ${jump}><title>${esc(tip)}</title><circle cx="${cx}" cy="${cy}" r="${rad}"></circle></g>`;
  }).join('');
}
function notesPanel(r){ // the side panel's list of this block's links, each one a button to its note (or back)
  const idx = linkIndex();
  if (r.kind === 'notes') {
    const L = idx.lists.find(l => l.r === r); if (!L || !L.notes.length) return '';
    return `<div class="lkbox"><b>Where each note is referred to</b><ul>${L.notes.map(x => { const u = idx.uses.get(L.i + '|' + x.n) || [];
      return `<li class="${u.length ? 'ok' : 'warn'}"><span>${esc(x.n)}.</span> ${u.length ? u.map(ref => `<button type="button" class="lk" data-jpi="${ref.pi}" data-jid="${ref.r.id}" title="${esc(ref.before.slice(-60) + supText(x.n))}">page ${state.pages[ref.pi].n + 1}</button>`).join(' ') : '<em>not referred to</em>'} <span class="hint">${esc(x.t.slice(0, 60))}</span></li>`; }).join('')}</ul></div>`;
  }
  const mine = idx.refs.filter(x => x.r === r); if (!mine.length) return '';
  return `<div class="lkbox"><b>Note links in this block</b><ul>${mine.map(x => `<li class="${x.note ? 'ok' : 'bad'}">
    <span>${esc(x.before.slice(-40))}<sup>${esc(x.n)}</sup></span>
    ${x.note ? `<button type="button" class="lk" data-jpi="${x.lpi}" data-jid="${x.lr.id}">→ note ${esc(x.n)}, page ${state.pages[x.lpi].n + 1}</button><span class="hint">${esc(x.note.t.slice(0, 70))}</span>` : '<em>no note with this number</em>'}</li>`).join('')}</ul></div>`;
}
addEventListener('click', e => { const b = e.target.closest('[data-jpi]'); if (!b || b.closest('svg') || b.closest('dialog') && !b.closest('#refsDlg, #xrefDlg')) return;
  e.preventDefault(); b.closest('dialog')?.close(); jumpTo(+b.dataset.jpi, +b.dataset.jid); });

/* ---------- cross-references: "(see chapter 3)" becomes a link to the Chapter 3 heading ---------- */
// In text, [chapter 3](#r42) is a link: the words in brackets, going to block 42.
const XLINK = /\[([^\]\[]+)\]\(#r(\d+)\)/g;
// a web link: [words](https://…) ; a bare web address becomes a link on export too
const ELINK = /\[([^\]\[]+)\]\(((?:https?:\/\/|mailto:)[^)\s]+)\)/g;
const URLRE = /(?:https?:\/\/|www\.)[^\s<>()\[\]"]*[^\s<>()\[\]".,;:!?'”’]/g;
const urlHref = u => /^www\./i.test(u) ? 'https://' + u : u;
const plainText = t => String(t || '').replace(ELINK, '$1').replace(XLINK, '$1').replace(REFTOK, (m, n) => supText(n));
function allBlocks(){ const o = []; state.pages.forEach((pg, pi) => pg.regions.forEach(r => o.push({r, pi}))); return o; }
function blockById(id){ return allBlocks().find(b => b.r.id === id) || null; }
const CAPRE = /^(table|figure|fig\.|chart|exhibit|image|graph|map|box)\s+[\dA-Z]/i;
function xrefTargets(){ // places a link can go: headings, table titles, captions, notes, pictures, and the start of each page
  const out = [];
  state.pages.forEach((pg, pi) => {
    const live = pg.regions.filter(r => !r.skip);
    const lbl = pn.on ? pageLabel(pi + 1) : null;
    if (live.length) out.push({id: live[0].id, pi, label: `Start of page ${pg.n + 1}${lbl ? ` (printed page ${lbl})` : ''}`, page: true, print: lbl});
    live.forEach(r => {
      const t = plainText(r.kind === 'table' ? r.title : r.kind === 'img' ? r.alt : (r.text || '').split('\n')[0]).trim();
      if (/^h[1-3]$/.test(r.kind)) out.push({id: r.id, pi, label: `${KINDS[r.kind].label}: ${t}`, text: t, head: true});
      else if (r.kind === 'table') out.push({id: r.id, pi, label: `Table: ${t || 'no title'} (page ${pg.n + 1})`, text: t});
      else if (r.kind === 'p' && CAPRE.test(t) && t.length < 200) out.push({id: r.id, pi, label: `Caption: ${t.slice(0, 80)} (page ${pg.n + 1})`, text: t});
      else if (r.kind === 'notes') out.push({id: r.id, pi, label: `Notes on page ${pg.n + 1}`, text: ''});
      else if (r.kind === 'img' && !r.deco && t) out.push({id: r.id, pi, label: `Image: ${t.slice(0, 60)} (page ${pg.n + 1})`, text: t});
    });
  });
  return out;
}
const XPH = /\b(chapters?|sections?|parts?|appendix|appendices|units?|modules?|lessons?|tables?|figures?|figs?\.|charts?|exhibits?|images?|pages?|pp?\.)\s+(\d+(?:\.\d+)*[a-z]?|[IVXLC]{1,6}\b|[A-Z]\b)/gi;
function bestTarget(word, num, targets, fromId){
  word = word.toLowerCase().replace(/s$|\.$/, '').replace(/^fig$/, 'figure').replace(/^appendice$/, 'appendix');
  const n = num.toLowerCase(), esc2 = x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  if (word === 'page' || word === 'p' || word === 'pp') { // printed page number first, then the PDF page
    return targets.find(t => t.page && t.print && String(t.print).toLowerCase() === n) || (!pn.on && targets.find(t => t.page && state.pages[t.pi].n + 1 === +num)) || null;
  }
  const named = new RegExp(`^(?:${esc2(word)}|${word === 'figure' ? 'fig\\.' : esc2(word)})s?\\s+${esc2(n)}(?![\\d.])`, 'i');
  const hit = targets.find(t => t.id !== fromId && t.text && named.test(t.text));
  if (hit) return hit;
  if (/^(chapter|section|part|unit|module|lesson)$/.test(word)) { // numbered headings like "3. Results" or "3 Methods"
    const numbered = new RegExp(`^${esc2(n)}(?:[.:)]|\\s)\\s*\\S`, 'i');
    return targets.find(t => t.head && t.id !== fromId && numbered.test(t.text)) || null;
  }
  return null;
}
function textSlots(r){
  return r.kind === 'table' ? [{get: () => r.title || '', set: v => r.title = v}, ...r.grid.flat().map(c => ({get: () => c.t, set: v => c.t = v}))]
    : r.kind === 'ul' || r.kind === 'ol' ? ensureList(r).items.map(it => ({get: () => it.t, set: v => { it.t = v; r.text = r.items.map(x => x.t).join('\n'); }}))
    : r.kind === 'img' ? [] : [{get: () => r.text || '', set: v => r.text = v}];
}
let xrFound = [];
function inToken(t, i){ for (const re of [XLINK, REFTOK, ELINK, URLRE]) for (const m of t.matchAll(re)) if (i >= m.index && i < m.index + m[0].length) return true; return false; }
function xrScan(extra){
  const targets = xrefTargets(), keepOff = new Map(xrFound.map(f => [f.key, f]));
  const found = [];
  allBlocks().forEach(({r, pi}) => { if (r.skip) return;
    textSlots(r).forEach((sl, si) => { const t = sl.get();
      const add = (i, len, guess, how) => { if (inToken(t, i)) return; const key = `${r.id}|${si}|${i}`; if (found.some(f => f.key === key)) return;
        const old = keepOff.get(key); found.push({key, r, pi, sl, i, len, t, phrase: t.substr(i, len), target: old ? old.target : guess ? guess.id : '', on: old ? old.on : !!guess, how}); };
      const selfLabel = i => i === 0 && (/^h[1-3]$/.test(r.kind) || r.kind === 'table' && si === 0 || r.kind === 'p' && CAPRE.test(t));
      if (!extra) { for (const m of t.matchAll(XPH)) if (!selfLabel(m.index)) add(m.index, m[0].length, bestTarget(m[1], m[2], targets, r.id), 'found'); }
      else { const low = t.toLowerCase(), q = extra.text.toLowerCase(); let i = low.indexOf(q); while (i >= 0 && q) { add(i, q.length, targets.find(x => x.id === extra.target), 'yours'); i = low.indexOf(q, i + q.length); } }
    });
  });
  found.sort((a, b) => (b.target ? 1 : 0) - (a.target ? 1 : 0));
  return {found, targets};
}
function xrRender(){
  const targets = xrefTargets();
  const opts = sel => '<option value="">Do not link</option>' + targets.map(t => `<option value="${t.id}"${String(t.id) === String(sel) ? ' selected' : ''}>${esc(t.label.slice(0, 110))}</option>`).join('');
  $('#xrList').innerHTML = xrFound.map((f, k) => { const a = Math.max(0, f.i - 50), b = f.i + f.len;
    return `<li style="align-items:center"><input type="checkbox" id="xf${k}" data-k="${k}"${f.on && f.target ? ' checked' : ''} aria-label="Link ${esc(f.phrase)} on page ${state.pages[f.pi].n + 1}">
      <span style="flex:1;min-width:0"><span class="where">Page ${state.pages[f.pi].n + 1}${f.how === 'yours' ? ' · your words' : ''}</span>
      <span class="now">${a ? '…' : ''}${esc(plainText(f.t.slice(a, f.i)))}<mark>${esc(f.phrase)}</mark>${esc(plainText(f.t.slice(b, b + 40)))}…</span>
      <label class="where" for="xt${k}">Goes to</label><select id="xt${k}" data-k="${k}" style="width:100%">${opts(f.target)}</select>
      ${f.target ? '' : '<span class="where" style="color:#b26a00">No match found. Pick where it should go, or leave it unlinked.</span>'}</span></li>`; }).join('')
    || '<li class="hint">No phrases like "chapter 3", "Table 2" or "page 12" found that are not linked yet.</li>';
  $('#xrCount').textContent = `${xrFound.length} found, ${xrFound.filter(f => f.on && f.target).length} will be linked`;
  $('#xrApply').disabled = !xrFound.some(f => f.on && f.target);
  $('#xrTarget').innerHTML = targets.map(t => `<option value="${t.id}">${esc(t.label.slice(0, 110))}</option>`).join('');
  // links you already have
  const have = []; allBlocks().forEach(({r, pi}) => textSlots(r).forEach(sl => { for (const m of sl.get().matchAll(XLINK)) have.push({r, pi, text: m[1], id: +m[2], sl, raw: m[0]}); }));
  $('#xrHaveSum').textContent = `Links you have made (${have.length})`;
  $('#xrHave').innerHTML = have.map((h, k) => { const tb = blockById(h.id); const tl = tb ? (targets.find(t => t.id === h.id)?.label || `${KINDS[tb.r.kind].label} on page ${state.pages[tb.pi].n + 1}`) : null;
    return `<li style="align-items:center"><span style="flex:1"><span class="where">Page ${state.pages[h.pi].n + 1}</span><span class="now">"${esc(h.text)}"</span>
      <span class="where">${tl ? '→ ' + esc(tl) : '<b style="color:#c62828">The place it went to was deleted</b>'}</span></span>
      ${tb ? `<button type="button" class="lk" data-jpi="${tb.pi}" data-jid="${h.id}">Go there</button>` : ''}<button type="button" class="lk" data-unlink="${k}">Remove link</button></li>`; }).join('') || '<li class="hint">None yet.</li>';
  xrRender.have = have;
}
function openXref(){ if (!state.doc) return; xrFound = xrScan().found; xrRender(); $('#xrefDlg').showModal(); }
$('#xrefBtn').onclick = openXref;
$('#xrList').addEventListener('change', e => { const k = +e.target.dataset.k; if (isNaN(k)) return; const f = xrFound[k];
  if (e.target.tagName === 'SELECT') { f.target = e.target.value; f.on = !!f.target; } else f.on = e.target.checked; xrRender(); document.getElementById(e.target.id)?.focus(); });
$('#xrAdd').onclick = () => { const text = $('#xrText').value.trim(); if (!text) return;
  const more = xrScan({text, target: +$('#xrTarget').value}).found.filter(f => !xrFound.some(g => g.key === f.key));
  xrFound = [...more, ...xrFound]; xrRender(); say(more.length ? `Found "${text}" ${more.length} time${more.length > 1 ? 's' : ''}.` : `"${text}" was not found, or is already linked.`); };
$('#xrHave').addEventListener('click', e => { const b = e.target.closest('[data-unlink]'); if (!b) return; const h = xrRender.have[+b.dataset.unlink];
  commit('Removed a link'); h.sl.set(h.sl.get().replace(h.raw, h.text)); render(); xrFound = xrScan().found; xrRender(); });
$('#xrApply').onclick = () => {
  const sel = xrFound.filter(f => f.on && f.target); if (!sel.length) return;
  commit('Linked cross-references');
  const bySlot = new Map(); sel.forEach(f => { const k = f.key.split('|').slice(0, 2).join('|'); if (!bySlot.has(k)) bySlot.set(k, []); bySlot.get(k).push(f); });
  for (const fs of bySlot.values()) { const sl = fs[0].sl; let t = sl.get(), end = Infinity;
    fs.sort((a, b) => b.i - a.i).forEach(f => { if (f.i + f.len > end) return; // two finds that overlap: keep the later one
      t = t.slice(0, f.i) + `[${t.substr(f.i, f.len)}](#r${f.target})` + t.slice(f.i + f.len); end = f.i; }); sl.set(t); }
  render(); scheduleSave(); xrFound = xrScan().found; xrRender(); say(`Linked ${sel.length} place${sel.length > 1 ? 's' : ''}.`);
};
$('#xrClose').onclick = () => $('#xrefDlg').close();

function linksPanel(r){ return notesPanel(r) + xrefPanel(r); }
function xrefPanel(r){
  const targets = xrefTargets(), out = [], inn = [];
  textSlots(r).forEach(sl => { for (const m of sl.get().matchAll(XLINK)) out.push({text: m[1], id: +m[2]}); });
  allBlocks().forEach(({r: o, pi}) => textSlots(o).forEach(sl => { for (const m of sl.get().matchAll(XLINK)) if (+m[2] === r.id) inn.push({text: m[1], pi, id: o.id}); }));
  if (!out.length && !inn.length) return '';
  return `<div class="lkbox"><b>Cross-reference links</b><ul>${out.map(x => { const b = blockById(x.id), t = targets.find(q => q.id === x.id);
      return `<li class="${b && !b.r.skip ? 'ok' : 'bad'}"><span>"${esc(x.text)}"</span>${b ? `<button type="button" class="lk" data-jpi="${b.pi}" data-jid="${x.id}">→ ${esc((t ? t.label : KINDS[b.r.kind].label).slice(0, 50))}</button>` : '<em>goes to a block that was deleted</em>'}</li>`; }).join('')}
    ${inn.map(x => `<li class="ok"><span>Linked from "${esc(x.text)}"</span><button type="button" class="lk" data-jpi="${x.pi}" data-jid="${x.id}">page ${state.pages[x.pi].n + 1}</button></li>`).join('')}</ul></div>`;
}
/* ---------- Link notes window ---------- */
let refsFound = [];
function refsScan(){
  const flow = docFlow(), find = noteTargets(flow);
  const chk = refCheck();
  $('#refsLists').innerHTML = chk.lists.length ? `<b>Notes lists</b>` + chk.lists.map(L => `<span>Page ${state.pages[L.f.pi].n + 1}: ${L.notes.length} note${L.notes.length > 1 ? 's' : ''} (${esc(noteRange(L.notes))})</span>`).join('')
    : `<b>No notes list yet.</b><span class="hint">Select the block that holds the footnotes or endnotes and set its type to "Notes (footnotes or endnotes)". Auto tag does this by itself when the notes start with raised numbers.</span>`;
  const want = {sup: $('#rfSup').checked, br: $('#rfBr').checked, pa: $('#rfPa').checked, pl: $('#rfPl').checked};
  // where references should point: worked out for each one, or one notes list you choose
  const tsel = $('#rfTarget'), tprev = tsel.value;
  tsel.innerHTML = '<option value="">Worked out for each reference (the next notes list with that number)</option>' + chk.lists.map(L => { const pg = state.pages[L.f.pi].n + 1; return `<option value="${pg}">The notes on page ${pg} (${esc(noteRange(L.notes))})</option>`; }).join('');
  tsel.value = [...tsel.options].some(o => o.value === tprev) ? tprev : '';
  const target = tsel.value || undefined, onlyPage = $('#rfScope').value === 'page' ? state.cur : null;
  const prevOff = new Set(refsFound.filter(f => !f.on).map(f => f.key));
  const supCache = new Map(), supsOf = pi => { // raised numbers straight from the PDF page, with the words just before them
    if (!supCache.has(pi)) supCache.set(pi, markSups(state.pages[pi].items).filter(i => i.sup && !i.before && /\d/.test(i.str)).map(i => ({
      digits: i.str.replace(/[^\d,–-]/g, ''), punct: i.str.replace(/[\d,–\-\s]/g, ''), tail: i.host.str.trim().slice(-14), c: center(i), hc: center(i.host)})));
    return supCache.get(pi);
  };
  const escRe = x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  refsFound = []; let last = 0;
  flow.forEach((f, pos) => {
    const r = f.r; if (r.kind === 'notes' || r.kind === 'img') return;
    if (onlyPage !== null && f.pi !== onlyPage) return;
    const slots = r.kind === 'table' ? [{get: () => r.title || '', set: v => r.title = v}, ...r.grid.flat().map(c => ({get: () => c.t, set: v => c.t = v}))]
      : r.kind === 'ul' || r.kind === 'ol' ? ensureList(r).items.map(it => ({get: () => it.t, set: v => { it.t = v; r.text = r.items.map(x => x.t).join('\n'); }}))
      : [{get: () => r.text || '', set: v => r.text = v}];
    slots.forEach((sl, si) => {
      const t = sl.get(); const hits = [];
      for (const m of t.matchAll(REFTOK)) { const n = +m[1]; if (n) last = Math.max(last, n); }
      const add = (m, nums, how) => {
        if (!nums.length || !nums.every(n => find(String(n), pos, target))) return;
        if (hits.some(h => h.i === m.index)) return;
        hits.push({i: m.index, len: m[0].length, nums, how, lead: m.lead || ''});
      };
      if (want.sup) for (const sp of supsOf(f.pi)) {
        if (!inShape(sp.c, r) && !inShape(sp.hc, r) || !sp.tail || !sp.digits) continue;
        const re = new RegExp(escRe(sp.tail).replace(/\s+/g, '\\s+') + '\\s*' + (sp.punct ? '(?:' + escRe(sp.punct) + ')?\\s*' : '') + '(' + escRe(sp.digits) + ')(?![\\d\\]])', 'g');
        for (const m of t.matchAll(re)) { const at = m.index + m[0].length - m[1].length; add(Object.assign([m[1]], {index: at}), expandNums(sp.digits), 'raised number in the PDF'); }
      }
      if (want.br) for (const m of t.matchAll(/\[(\d{1,3}(?:\s*[,–-]\s*\d{1,3})*)\](?!\()/g)) add(m, expandNums(m[1]), 'brackets');
      if (want.pa) for (const m of t.matchAll(/\((\d{1,3}(?:\s*[,–-]\s*\d{1,3})*)\)/g)) add(m, expandNums(m[1]), 'round brackets');
      if (want.pl) for (const m of t.matchAll(/([A-Za-z)\]”"’%])([.,;:]?)(\d{1,3}(?:,\d{1,3})*)(?=[\s—–)\]]|$)/g)) {
        const nums = expandNums(m[3]); const n = nums[0];
        if (n < last - 3 || n > last + 6) continue; // plain numbers have to run roughly in order
        if (/\d/.test(t[m.index - 1] || '') || inToken(t, m.index + m[1].length)) continue;
        const mm = Object.assign([m[3]], {index: m.index + m[1].length + m[2].length}); add(mm, nums, 'plain number');
        if (hits.length && hits[hits.length - 1].i === mm.index) last = Math.max(last, ...nums);
      }
      hits.sort((a, b) => a.i - b.i).forEach(h => {
        const key = `${pos}|${si}|${h.i}`;
        const L = find(String(h.nums[0]), pos, target), note = L && L.notes.find(x => x.n === String(h.nums[0]));
        refsFound.push({key, sl, h, on: !prevOff.has(key), page: state.pages[f.pi].n + 1, t, lpage: L && L.page, target,
          note: note ? note.t : '', where: `Page ${state.pages[f.pi].n + 1} · ${KINDS[r.kind].label} · ${h.how}`});
      });
    });
  });
  $('#refsList').innerHTML = refsFound.map((f, i) => { const a = Math.max(0, f.h.i - 60), b = f.h.i + f.h.len;
    return `<li><input type="checkbox" id="rf${i}" data-i="${i}"${f.on ? ' checked' : ''}><label for="rf${i}" style="font-weight:400"><span class="where">${esc(f.where)}</span>
      <span class="now">${a ? '…' : ''}${esc(f.t.slice(a, f.h.i))}<mark>${esc(f.t.slice(f.h.i, b))}</mark>${esc(f.t.slice(b, b + 30))}…</span>
      <span class="where">→ Note ${esc(f.h.nums.join(', '))}${f.lpage ? ` on page ${f.lpage}` : ''}: ${esc(f.note.slice(0, 120))}</span></label></li>`; }).join('')
    || `<li class="hint">No other references found${chk.lists.length ? '' : ', because there is no notes list to match them to'}. ${chk.count ? `${chk.count} raised (superscript) references are linked already.` : ''}</li>`;
  $('#refsCount').textContent = refsFound.length ? `${refsFound.length} more reference${refsFound.length > 1 ? 's' : ''} found, ${refsFound.filter(f => f.on).length} selected` : `${chk.count} reference${chk.count === 1 ? '' : 's'} linked`;
  $('#refsApply').disabled = !refsFound.some(f => f.on);
  const strays = []; state.pages.forEach(pg => pg.regions.forEach(r => { if (!r.skip && r.kind !== 'img' && r.kind !== 'table' && /^[\s.,;:]*\d{1,3}[\s.,;:]*$/.test(r.text || '') && pg.items.some(i => i.size < state.body * 0.85 && inShape(center(i), r))) strays.push(pg.n + 1); }));
  const idx = linkIndex(), good = idx.refs.filter(x => x.note).length;
  $('#refsAllSum').textContent = `See every link (${idx.refs.length})`;
  $('#refsAll').innerHTML = idx.refs.map(x => `<li style="align-items:center"><span style="flex:1"><span class="where">Page ${state.pages[x.pi].n + 1}</span><span class="now">${esc(x.before.slice(-70))}<mark>${supText(x.n)}</mark>${esc(x.after)}…</span>
    <span class="where">${x.note ? `→ Note ${esc(x.n)} on page ${state.pages[x.lpi].n + 1}: ${esc(x.note.t.slice(0, 100))}` : '<b style="color:#c62828">No note with this number</b>'}</span></span>
    ${x.note ? `<button type="button" class="lk" data-jpi="${x.lpi}" data-jid="${x.lr.id}">Go to note</button>` : ''}<button type="button" class="lk" data-jpi="${x.pi}" data-jid="${x.r.id}">Go to text</button></li>`).join('') || '<li class="hint">No links yet.</li>';
  $('#refsFindSum').textContent = refsFound.length ? `Find references that are not linked yet (${refsFound.length} found)` : 'Find references that are not linked yet';
  const probs = [...strays.map(pg => `Page ${pg} has a block that is only a raised number cut off from its sentence. Press "Auto tag page" on that page to read it again, or delete the block.`),
    ...chk.missing.map(m => `Reference ${m.n} on page ${m.page} has no matching note.`), ...chk.unused.slice(0, 12).map(u => `Note ${u.n} on page ${u.page} is never referred to in the text.`)];
  $('#refsProb').className = 'lprob ' + (probs.length ? 'warn' : 'ok');
  const head = chk.lists.length ? (idx.refs.length ? `${good} of ${idx.refs.length} reference${idx.refs.length > 1 ? 's' : ''} link to a note.` : 'No references are linked yet.') + (refsFound.length ? ` ${refsFound.length} more could be linked: see "Find references" below.` : '') : 'There is no notes list yet, so nothing can be linked.';
  if (!probs.length && refsFound.length) probs.push(`${refsFound.length} reference${refsFound.length > 1 ? 's are' : ' is'} not linked yet.`);
  $('#refsProb').innerHTML = `<p style="margin:0 0 4px;font-size:17px"><b>${probs.length ? '⚠ ' : '✓ '}${esc(head)}</b></p>` + (probs.length ? `<b>Check these</b><ul>${probs.slice(0, 12).map(p => `<li>${esc(p)}</li>`).join('')}</ul>${probs.length > 12 ? `<p class="hint">and ${probs.length - 12} more.</p>` : ''}` : chk.count ? 'Every reference has a note, and every note is referred to.' : '');
  $('#refsProb').className = 'lprob ' + (probs.length || !chk.count ? 'warn' : 'ok');
  if (refsFound.length && !refsScan.opened) { $('#refsFind').open = true; refsScan.opened = true; }
}
const expandNums = s => s.split(/\s*,\s*/).flatMap(p => { const m = p.match(/^(\d+)\s*[–-]\s*(\d+)$/); if (m && +m[2] > +m[1] && +m[2] - +m[1] < 30) { const o = []; for (let n = +m[1]; n <= +m[2]; n++) o.push(n); return o; } return /^\d+$/.test(p) ? [+p] : []; });
function openRefs(){ if (!state.doc) return; refsFound = []; refsScan.opened = false; $('#refsFind').open = false; $('#refsAllBox').open = false; refsScan(); $('#refsDlg').showModal(); }
$('#refsBtn').onclick = openRefs;
['#rfSup', '#rfBr', '#rfPa', '#rfPl', '#rfScope', '#rfTarget'].forEach(id => $(id).addEventListener('change', refsScan));
$('#refsList').addEventListener('change', e => { const i = +e.target.dataset.i; if (isNaN(i)) return; refsFound[i].on = e.target.checked;
  $('#refsCount').textContent = `${refsFound.length} more reference${refsFound.length > 1 ? 's' : ''} found, ${refsFound.filter(f => f.on).length} selected`; $('#refsApply').disabled = !refsFound.some(f => f.on); });
$('#refsAll2').onclick = () => { refsFound.forEach(f => f.on = true); refsScan(); };
$('#refsNone').onclick = () => { refsFound.forEach(f => f.on = false); refsScan(); };
$('#refsClose').onclick = () => $('#refsDlg').close();
$('#refsApply').onclick = () => {
  const sel = refsFound.filter(f => f.on); if (!sel.length) return;
  commit('Linked note references');
  const bySlot = new Map(); sel.forEach(f => { if (!bySlot.has(f.sl)) bySlot.set(f.sl, []); bySlot.get(f.sl).push(f.h); });
  const tgt = $('#rfTarget').value;
  for (const [sl, hs] of bySlot) { let t = sl.get(); hs.sort((a, b) => b.i - a.i).forEach(h => { t = t.slice(0, h.i).replace(/\s+$/, '') + h.nums.map(n => `[^${n}${tgt ? '>p' + tgt : ''}]`).join('') + t.slice(h.i + h.len); }); sl.set(t); }
  refsFound = []; render(); scheduleSave(); refsScan(); say(`Linked ${sel.length} reference${sel.length > 1 ? 's' : ''}.`);
};

/* ---------- fix ALL CAPS text, keeping acronyms ---------- */
const SMALL = new Set('a an the and but or nor for so yet as at by in of off on per to up via with from into onto over than vs'.split(' '));
const ROMAN = /^(?=[MDCLXVI]{2,})M{0,3}(C[MD]|D?C{0,3})(X[CL]|L?X{0,3})(I[XV]|V?I{0,3})$/;
const isCapsWord = w => /[A-Z]/.test(w) && !/[a-z]/.test(w);
const letters = w => w.replace(/[^A-Za-z0-9]/g, '');
function allTexts(pages){ // every bit of text you could see in Word, with a way to write it back
  const out = [];
  for (const pg of pages) for (const r of pg.regions) {
    const where = `Page ${pg.n + 1} · ${KINDS[r.kind].label}`;
    if (r.kind === 'img' || r.kind === 'math') continue;
    if (r.kind === 'table') {
      if (r.title) out.push({where: where + ' title', get: () => r.title, set: v => r.title = v});
      r.grid.forEach((row, i) => row.forEach((c, j) => c.t && out.push({where: `${where}, row ${i + 1} column ${j + 1}`, get: () => c.t, set: v => c.t = v})));
    } else if (r.kind === 'ul' || r.kind === 'ol') {
      ensureList(r).items.forEach((it, i) => out.push({where: `${where}, item ${i + 1}`, get: () => it.t, set: v => { it.t = v; r.text = r.items.map(x => x.t).join('\n'); }}));
    } else if (r.text) out.push({where, get: () => r.text, set: v => r.text = v});
  }
  return out;
}
// everyday words of two or three letters: any other short word in capitals (EIS, AOP, STI) is taken as an acronym
const SHORTW = new Set(('a i am an as at be by do go he if in is it me my no of oh ok on or so to up us we ad ah ax ex hi ho id lo ma mi mu nu pa pi re ti ya ye yo '
 + 'ace act add age ago aid aim air all and ant any ape apt arc are arm art ash ask ate awe axe bad bag ban bar bat bay bed bee beg bet bid big bin bit bow box boy bud bug bus but buy bye cab can cap car cat cow cry cub cup cut dad day den dew did die dig dim dip doe dog don dot dry due dug dye ear eat egg ego elf elm end era eve eye fan far fat fax fed fee few fig fin fit fix flu fly foe fog for fox fry fun fur gap gas gel get gin god got gum gun gut guy gym had ham has hat hay hen her hey hid him hip his hit hog hop hot how hub hue hug hum hut ice icy ill ink inn ion its ivy jab jam jar jaw jet job jog joy jug key kid kin kit lab lad lag lap law lay led leg let lid lie lip lit log lot low mad man map mat may men met mid mix mob mom mop mud mug nab nap net new nil nod nor not now nun nut oak oar oat odd off oft oil old one opt orb ore our out owe owl own pad pal pan par pat paw pay pea peg pen per pet pie pig pin pit ply pod pop pot pro pry pub pun pup put rag ram ran rap rat raw ray red rib rid rig rim rip rob rod rot row rub rug rum run rut sad sag sat saw say sea see set sew she shy sin sip sir sis sit six ski sky sly sob sod son sow soy spa spy sub sum sun tab tag tan tap tar tax tea ten the tie tin tip toe ton too top tow toy try tub tug two use van vat vet via vow wag war was wax way web wed wet who why wig win wit woe won wow yak yam yap yes yet you zip zoo').split(' '));
const looksAcronym = l => /\d/.test(l) || (l.length <= 3 ? !SHORTW.has(l.toLowerCase()) : l.length === 4 ? !/[AEIOUY]/.test(l) : (l.match(/[AEIOUY]/g) || []).length / l.length < 0.25);
function findAcronyms(){
  const lowerWords = new Set(), acr = new Set();
  const texts = allTexts(state.pages).map(t => t.get());
  for (const t of texts) t.split(/[\s\/–—-]+/).forEach(w => { const l = letters(w); if (/[a-z]/.test(l)) lowerWords.add(l.toLowerCase()); });
  for (const t of texts) {
    const ws = t.split(/[\s\/–—-]+/).map(letters).filter(l => /[A-Za-z]/.test(l));
    const capsShare = ws.filter(isCapsWord).length / Math.max(1, ws.length);
    ws.forEach(l => { if (!isCapsWord(l) || l.replace(/\d/g, '').length < 2 || ROMAN.test(l) || lowerWords.has(l.toLowerCase())) return;
      // in an ordinary sentence, short capitals words are acronyms (HIV, NASA); longer ones only if they barely have vowels (LGBTQI)
      if (capsShare < 0.5 ? l.length <= 4 || looksAcronym(l) : looksAcronym(l)) acr.add(l); });
  }
  return [...acr].sort();
}
function capsKeepSet(){ return new Set($('#capsKeep').value.split(/[,\n]+/).map(s => s.trim().toUpperCase()).filter(Boolean)); }
function fixCaps(text, keep, style, small){
  // only runs of capitals change: two or more capitals words together, or a whole line in capitals
  const toks = text.split(/(\s+)/), words = toks.map((t, i) => i % 2 ? null : t);
  const isC = i => { const w = words[i]; return w && isCapsWord(w) && letters(w).length >= 1; };
  const runs = []; let a = -1;
  for (let i = 0; i < words.length + 2; i += 2) {
    if (i < words.length && (isC(i) || a >= 0 && words[i] && !/[A-Za-z]/.test(words[i]))) { if (a < 0) a = i; }
    else if (a >= 0) { runs.push([a, i - 2]); a = -1; }
  }
  let changed = false;
  for (const [s, e] of runs) {
    const idx = []; for (let i = s; i <= e; i += 2) if (/[A-Za-z]/.test(words[i])) idx.push(i);
    const real = idx.filter(i => !keep.has(letters(words[i]).toUpperCase()) && !ROMAN.test(letters(words[i])));
    if (!real.length || idx.length < 2 && letters(words[idx[0]]).length < 4 && words.filter(w => w && /[a-z]/.test(w)).length) continue; // one short capitals word in a sentence is an acronym
    idx.forEach((i, k) => {
      const w = words[i];
      if (keep.has(letters(w).toUpperCase()) || ROMAN.test(letters(w)) || letters(w) === 'I') return;
      const prev = k ? toks[idx[k - 1]] : '';
      const startOfPart = k === 0 || /[:.?!—–]$/.test(prev) || (s > 0 && false);
      const lower = w.toLowerCase();
      let out;
      if (style === 'sentence') out = startOfPart && (k === 0 ? !/[a-z]\s*$/.test(toks.slice(0, s).join('')) : true) ? cap1(lower) : lower;
      else out = small && !startOfPart && k !== idx.length - 1 && SMALL.has(letters(lower)) ? lower : lower.replace(/(^|[-\/(“"‘'])([a-z])/g, (m, p1, c) => p1 + c.toUpperCase());
      // parts after a hyphen keep any acronym (ANTI-HIV → Anti-HIV)
      out = out.split(/([-\/])/).map((part, j) => j % 2 ? part : keep.has(letters(part).toUpperCase()) ? part.toUpperCase() : part).join('');
      if (out !== w) { toks[i] = out; changed = true; }
    });
  }
  return changed ? toks.join('') : text;
}
const cap1 = w => w.replace(/^([^a-z]*)([a-z])/, (m, a, c) => a + c.toUpperCase());
let capsFound = [];
function capsScan(){
  const keep = capsKeepSet(), style = $('#capsStyle').value, small = $('#capsSmall').checked;
  const pages = $('#capsScope').value === 'all' ? state.pages : [cur()];
  const prevOff = new Set(capsFound.filter(f => !f.on).map(f => f.where + '|' + f.was));
  capsFound = allTexts(pages).map(t => ({...t, was: t.get()})).map(f => ({...f, now: fixCaps(f.was, keep, style, small)})).filter(f => f.now !== f.was)
    .map(f => ({...f, on: !prevOff.has(f.where + '|' + f.was)}));
  const hl = (s, other) => { const a = s.split(/(\s+)/), b = other.split(/(\s+)/); return a.map((w, i) => w !== b[i] && w.trim() ? `<mark>${esc(w)}</mark>` : esc(w)).join(''); };
  $('#capsList').innerHTML = capsFound.map((f, i) => `<li><input type="checkbox" id="cf${i}" data-i="${i}"${f.on ? ' checked' : ''}>
    <label for="cf${i}" style="font-weight:400"><span class="where">${esc(f.where)}</span><span class="was">${esc(f.was.slice(0, 220))}</span><span class="now">${hl(f.now.slice(0, 220), f.was.slice(0, 220))}</span></label></li>`).join('')
    || '<li class="hint">No ALL CAPS text found' + ($('#capsScope').value === 'page' ? ' on this page. Try All pages.' : '.') + '</li>';
  $('#capsCount').textContent = capsFound.length ? `${capsFound.length} place${capsFound.length > 1 ? 's' : ''} found, ${capsFound.filter(f => f.on).length} selected` : 'Nothing to change';
  $('#capsApply').disabled = !capsFound.some(f => f.on);
}
$('#capsBtn').onclick = () => {
  if (!state.doc) return;
  const any = state.pages.some(pg => pg.regions.length);
  if (!any) { say('Tag the pages first. Fix capitals works on the blocks you have made.'); }
  $('#capsKeep').value = findAcronyms().join(', '); capsFound = [];
  capsScan(); $('#capsDlg').showModal();
};
let capsT = null;
$('#capsKeep').addEventListener('input', () => { clearTimeout(capsT); capsT = setTimeout(capsScan, 300); });
['#capsScope', '#capsStyle', '#capsSmall'].forEach(id => $(id).addEventListener('change', capsScan));
$('#capsList').addEventListener('change', e => { const i = +e.target.dataset.i; if (isNaN(i)) return; capsFound[i].on = e.target.checked;
  $('#capsCount').textContent = `${capsFound.length} place${capsFound.length > 1 ? 's' : ''} found, ${capsFound.filter(f => f.on).length} selected`; $('#capsApply').disabled = !capsFound.some(f => f.on); });
$('#capsAll').onclick = () => { capsFound.forEach(f => f.on = true); capsScan(); };
$('#capsNone').onclick = () => { capsFound.forEach(f => f.on = false); capsScan(); };
$('#capsCancel').onclick = () => $('#capsDlg').close();
$('#capsApply').onclick = () => {
  const sel = capsFound.filter(f => f.on); if (!sel.length) return;
  commit('Fixed capitals'); sel.forEach(f => f.set(f.now));
  $('#capsDlg').close(); render(); scheduleSave(); say(`Changed ${sel.length} place${sel.length > 1 ? 's' : ''}. Undo brings the capitals back.`);
};

/* ---------- list editor: its own window for checking and fixing list structure ---------- */
const ldlg = $('#listDlg'); let le = null;
const LMAX = 6;
function openList(r){
  ensureList(r);
  le = {r, items: r.items.map(i => ({...i})), levels: r.levels.slice(), start: r.start || 1, cont: !!r.cont, prev: prevList(r), hist: [], fut: [], focus: 0};
  while (le.levels.length < LMAX) le.levels.push(defLevels(r.kind)[le.levels.length]);
  le.cur = leSnap(); syncLeHist(); $('#liConfirm').hidden = true; $('#liTextBox').open = false;
  $('#liDetect').textContent = r.items.length ? `${r.items.length} items found, ${new Set(r.items.map(i => i.lvl)).size} level${new Set(r.items.map(i => i.lvl)).size > 1 ? 's' : ''} deep.` : '';
  drawLe(); ldlg.showModal(); ldlg.querySelector('.edpane').scrollTop = 0;
  focusItem(0); drawListPic(r);
}
async function drawListPic(r){
  const pg = cur(), pad = 6, box = {x: Math.max(0, r.x - pad), y: Math.max(0, r.y - pad)};
  box.w = Math.min(pg.w, r.x + r.w + pad) - box.x; box.h = Math.min(pg.h, r.y + r.h + pad) - box.y;
  const page = await state.doc.getPage(pg.n + 1), scale = Math.min(4, Math.max(1.5, 1200 / box.w));
  const vp = page.getViewport({scale, offsetX: -box.x * scale, offsetY: -box.y * scale});
  const c = $('#liCanvas'); c.width = Math.round(box.w * scale); c.height = Math.round(box.h * scale);
  const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  try { await page.render({canvasContext: ctx, viewport: vp}).promise; } catch {}
}
function leList(){ return {items: le.items, levels: le.levels, start: le.start, cont: le.cont}; }
function leSnap(){ return JSON.stringify(leList()); }
function leRecord(label){
  if (!le) return; const now = leSnap(); if (now === le.cur) return;
  le.hist.push({label, s: le.cur}); if (le.hist.length > 200) le.hist.shift(); le.fut = []; le.cur = now; syncLeHist();
}
function leApply(s){ const o = JSON.parse(s); le.items = o.items; le.levels = o.levels; le.start = o.start; le.cont = !!o.cont; drawLe(); focusItem(Math.min(le.focus, le.items.length - 1)); }
let leTyping = null;
function leFlush(){ if (leTyping) { clearTimeout(leTyping.t); const l = leTyping.label; leTyping = null; leRecord(l); if (le) leChecks(); } }
function leTyped(label){ if (leTyping) clearTimeout(leTyping.t); leTyping = {label, t: setTimeout(leFlush, 700)}; }
function leUndo(){ leFlush(); const h = le.hist.pop(); if (!h) return; le.fut.push({label: h.label, s: le.cur}); le.cur = h.s; leApply(h.s); syncLeHist(); say('Undone: ' + h.label); }
function leRedo(){ leFlush(); const f = le.fut.pop(); if (!f) return; le.hist.push({label: f.label, s: le.cur}); le.cur = f.s; leApply(f.s); syncLeHist(); say('Redone: ' + f.label); }
function syncLeHist(){
  const u = $('#liUndo'), r = $('#liRedo'), h = le.hist[le.hist.length - 1], f = le.fut[le.fut.length - 1];
  u.disabled = !h; r.disabled = !f;
  u.title = h ? `Undo: ${h.label} (Ctrl+Z)` : 'Nothing to undo'; r.title = f ? `Redo: ${f.label} (Ctrl+Y)` : 'Nothing to redo';
  u.setAttribute('aria-label', h ? 'Undo: ' + h.label : 'Undo'); r.setAttribute('aria-label', f ? 'Redo: ' + f.label : 'Redo');
  $('#liHist').innerHTML = le.hist.length ? le.hist.map((x, i) => `<li><button type="button" data-hi="${i}">${esc(x.label)}</button></li>`).reverse().join('') : '<li class="now">No changes yet.</li>';
}
function rootOf(x){ return (x.cont ? chainBefore(x).root : null) || x.r || x; }
function fixCont(items, base = -1){ // a paragraph that belongs to an item sits on that item's level
  let own = base; for (const it of items) { if (it.cont) it.lvl = Math.max(0, own); else own = it.lvl; } return items;
}
function leBase(){ // the level the list before ended on, when this list carries on from it
  if (!le.cont || !le.prev) return -1; const its = ensureList(le.prev.r).items.filter(it => it.t.trim()); return its.length ? its[its.length - 1].lvl : -1;
}
function leProblems(){
  const p = [], its = le.items;
  if (!its.length) p.push({msg: 'The list has no items.'});
  const base = leBase(); let prevLvl = base;
  its.forEach((it, i) => {
    const prev = prevLvl; if (!it.cont) prevLvl = it.lvl;
    if (it.cont && !its.slice(0, i).some(x => !x.cont) && !(le.cont && le.prev)) p.push({i, fix: 'lead', msg: `Item ${i + 1} is a paragraph with no item above it. If it carries on from an item on the page before, tick "Continued from the previous list". Otherwise make it a numbered item.`});
    if (!it.cont && it.lvl > prev + 1) p.push({i, fix: 'jump', msg: i ? `Item ${i + 1} jumps from level ${prev + 1} to level ${it.lvl + 1}. Screen readers will announce a list with a missing level.` : `The first item is on level ${it.lvl + 1}. A list has to start on level 1.`});
    if (!it.t.trim()) p.push({i, fix: 'empty', msg: `Item ${i + 1} is empty.`});
    else if (!it.cont && MK.test(it.t) && MK.exec(it.t)[0].trim() && /^\s*(?:[•◦▪▫●○■□‣⁃∙·*]|\(?\d{1,3}[.)]|\(?[a-zA-Z][.)]|\(?[ivxlcIVXLC]{2,6}[.)])\s/.test(it.t)) p.push({i, fix: 'marker', msg: `Item ${i + 1} still starts with a typed marker ("${it.t.trim().split(/\s/)[0]}"). Word adds its own, so it would be read twice.`});
  });
  return p;
}
function drawLe(){
  const used = Math.min(LMAX, Math.max(1, ...le.items.map(i => i.lvl + 1)) + 1);
  $('#liLevels').innerHTML = le.levels.slice(0, used).map((sty, l) => `<label for="lv${l}">Level ${l + 1}${le.items.some(i => i.lvl === l) ? '' : ' (not used yet)'}</label>
    <select id="lv${l}" data-l="${l}">${Object.entries(LSTY).map(([k, v]) => `<option value="${k}"${k === sty ? ' selected' : ''}>${v}</option>`).join('')}</select>`).join('');
  const cont = le.cont && le.prev;
  $('#liCont').checked = le.cont; $('#liCont').disabled = !le.prev && !le.cont;
  $('#liContNote').textContent = le.prev ? (cont ? `Numbering carries on from the list on page ${le.prev.page} ("${le.prev.r.items?.[0]?.t.slice(0, 40) || ''}…"). It uses that list's numbering styles, and the page number line stays between them.` : `The list before this one is on page ${le.prev.page}.` + (le.start > 1 && le.levels[0] !== 'bullet' ? ` This list starts at ${le.start}, so it probably continues that one.` : '')) : 'There is no list before this one in the reading order.';
  $('#liStart').value = le.start; $('#liStart').disabled = le.levels[0] === 'bullet' || !!cont;
  $('#liLevels').querySelectorAll('select').forEach(x => x.disabled = !!cont);
  const mk = contMarkers(le, le.items, le.cont && le.prev ? ensureList(rootOf(le)).levels : le.levels, le.start), probs = leProblems(), bad = new Set(probs.map(p => p.i));
  $('#liItems').innerHTML = le.items.map((it, i) => `<li data-i="${i}" class="${bad.has(i) ? 'bad' : ''}${it.cont ? ' para' : ''}" style="padding-inline-start:${4 + it.lvl * 34 + (it.cont ? 18 : 0)}px">
    <span class="mk" aria-hidden="true">${it.cont ? '¶' : esc(mk[i])}</span>
    ${it.cont ? `<textarea id="li${i}" data-i="${i}" rows="3" aria-label="Item ${i + 1}, paragraph of the item above, level ${it.lvl + 1}">${esc(it.t)}</textarea>` : `<input type="text" id="li${i}" data-i="${i}" value="${esc(it.t)}" aria-label="Item ${i + 1}, level ${it.lvl + 1}, ${esc(mk[i])}">`}
    <span class="bt"><button type="button" data-a="para" data-i="${i}" aria-pressed="${!!it.cont}" aria-label="Item ${i + 1} is a paragraph of the item above, with no number" title="Paragraph of the item above, no number (Alt+P)">¶</button>
    <button type="button" data-a="out" data-i="${i}" aria-label="Outdent item ${i + 1}" title="Outdent (Alt+←)"${it.lvl && !it.cont ? '' : ' disabled'}>←</button>
    <button type="button" data-a="in" data-i="${i}" aria-label="Indent item ${i + 1}" title="Indent (Alt+→)"${!it.cont && it.lvl < LMAX - 1 && i && it.lvl <= le.items[i - 1].lvl ? '' : ' disabled'}>→</button>
    <button type="button" data-a="up" data-i="${i}" aria-label="Move item ${i + 1} up" title="Move up (Alt+↑)"${i ? '' : ' disabled'}>↑</button>
    <button type="button" data-a="down" data-i="${i}" aria-label="Move item ${i + 1} down" title="Move down (Alt+↓)"${i < le.items.length - 1 ? '' : ' disabled'}>↓</button>
    <button type="button" data-a="add" data-i="${i}" aria-label="Add an item below item ${i + 1}" title="Add item below (Enter)">+</button>
    <button type="button" data-a="del" data-i="${i}" aria-label="Delete item ${i + 1}" title="Delete item">✕</button></span></li>`).join('');
  leChecks(probs);
  $('#liPrev').innerHTML = lePrevHTML();
}
function leChecks(probs = leProblems()){
  const bad = new Set(probs.map(p => p.i)); document.querySelectorAll('#liItems li').forEach((li, i) => li.classList.toggle('bad', bad.has(i)));
  const kinds = new Set(probs.map(p => p.fix));
  $('#liProb').className = 'lprob ' + (probs.length ? 'warn' : 'ok');
  const html = probs.length ? `<b>${probs.length} problem${probs.length > 1 ? 's' : ''} to fix</b><ul>${probs.slice(0, 8).map(p => `<li>${esc(p.msg)}</li>`).join('')}</ul>${probs.length > 8 ? `<p class="hint">and ${probs.length - 8} more.</p>` : ''}
    <div class="row">${kinds.has('jump') ? '<button type="button" class="sm" data-fix="jump">Fix level jumps</button>' : ''}${kinds.has('empty') ? '<button type="button" class="sm" data-fix="empty">Remove empty items</button>' : ''}${kinds.has('lead') ? '<button type="button" class="sm" data-fix="lead">Make it a numbered item</button>' : ''}${kinds.has('marker') ? '<button type="button" class="sm" data-fix="marker">Remove typed markers</button>' : ''}</div>`
    : `<b>The list structure looks right.</b> ${le.items.length} items, ${new Set(le.items.map(i => i.lvl)).size} level${new Set(le.items.map(i => i.lvl)).size > 1 ? 's' : ''}.`;
  // only replace the box when it changed, so a click on one of its buttons is not lost when a text box loses focus
  if (html !== leChecks.last || !$('#liProb').innerHTML) { $('#liProb').innerHTML = html; leChecks.last = html; }
}
function lePrevHTML(){
  if (!(le.cont && le.prev)) return listHTML({items: le.items, levels: le.levels, start: le.start});
  const root = ensureList(rootOf(le)), mk = contMarkers(le, le.items, root.levels, root.start);
  return `<p class="hint" style="margin:0 0 4px">Carries on from page ${le.prev.page}.</p>` + le.items.map((it, i) => `<div style="padding-inline-start:${it.lvl * 24 + (it.cont ? 24 : 0)}px;margin-bottom:4px">${esc(mk[i])} ${esc(it.t) || '<i>(empty)</i>'}</div>`).join('');
}
function focusItem(i){ if (i < 0 || !le.items.length) return; le.focus = i; const el = $('#li' + Math.min(i, le.items.length - 1)); el?.focus(); }
function leDo(a, i, keepFocus){
  leFlush(); const its = le.items, it = its[i]; let label = '', fi = i;
  if (a === 'in' && it && i && it.lvl < LMAX - 1 && it.lvl <= its[i - 1].lvl) { // children come along with their parent
    const end = subEnd(i); for (let k = i; k < end; k++) its[k].lvl = Math.min(LMAX - 1, its[k].lvl + 1); label = `Indented item ${i + 1}`; }
  else if (a === 'out' && it && it.lvl) { const end = subEnd(i); for (let k = i; k < end; k++) its[k].lvl = Math.max(0, its[k].lvl - 1); label = `Outdented item ${i + 1}`; }
  else if (a === 'up' && i > 0) { [its[i - 1], its[i]] = [its[i], its[i - 1]]; fi = i - 1; label = `Moved item ${i + 1} up`; }
  else if (a === 'down' && i < its.length - 1) { [its[i + 1], its[i]] = [its[i], its[i + 1]]; fi = i + 1; label = `Moved item ${i + 1} down`; }
  else if (a === 'add') { its.splice(i + 1, 0, {t: '', lvl: it ? it.lvl : 0}); fi = i + 1; label = 'Added an item'; }
  else if (a === 'para' && it) { if (it.cont) { delete it.cont; label = `Item ${i + 1} has its own number again`; } else { it.cont = true; label = `Item ${i + 1} is now a paragraph of the item above`; } }
  else if (a === 'del' && it) { its.splice(i, 1); fi = Math.max(0, i - 1); label = `Deleted item ${i + 1}`; }
  if (!label) return;
  fixCont(its, leBase()); drawLe(); leRecord(label); say(label + '.');
  if (keepFocus && a !== 'del' && a !== 'add') { const b = $(`#liItems [data-a="${a}"][data-i="${fi}"]`); if (b && !b.disabled) { b.focus(); le.focus = fi; return; } }
  focusItem(fi);
}
function subEnd(i){ let e = i + 1; while (e < le.items.length && (le.items[e].lvl > le.items[i].lvl || le.items[e].cont)) e++; return e; }
function stripMarker(t){ const m = t.match(MK); return m && m[0].trim() ? t.slice(m[0].length) : t; }
$('#liItems').addEventListener('click', e => { const b = e.target.closest('button[data-a]'); if (b) leDo(b.dataset.a, +b.dataset.i, true); });
$('#liItems').addEventListener('input', e => {
  const i = +e.target.dataset.i; if (isNaN(i)) return; le.items[i].t = e.target.value; leTyped(`Edited item ${i + 1}`);
  $('#liPrev').innerHTML = lePrevHTML();
});
$('#liItems').addEventListener('change', () => leFlush());
$('#liItems').addEventListener('focusin', e => { const i = +e.target.dataset.i; if (!isNaN(i)) le.focus = i; });
$('#liItems').addEventListener('keydown', e => {
  if (!/INPUT|TEXTAREA/.test(e.target.tagName)) return; const i = +e.target.dataset.i, alt = e.altKey, mod = e.ctrlKey || e.metaKey;
  const act = alt && e.key === 'ArrowRight' || mod && e.key === ']' ? 'in' : alt && e.key === 'ArrowLeft' || mod && e.key === '[' ? 'out'
    : alt && e.key === 'ArrowUp' ? 'up' : alt && e.key === 'ArrowDown' ? 'down' : alt && e.key.toLowerCase() === 'p' ? 'para' : null;
  if (act) { e.preventDefault(); leDo(act, i); return; }
  if (e.key === 'Enter') { e.preventDefault(); leDo('add', i); }
  else if (e.key === 'ArrowUp' && !alt && !(e.target.tagName === 'TEXTAREA' && e.target.selectionStart > 0)) { e.preventDefault(); focusItem(i - 1); }
  else if (e.key === 'ArrowDown' && !alt && !(e.target.tagName === 'TEXTAREA' && e.target.selectionEnd < e.target.value.length)) { e.preventDefault(); if (i < le.items.length - 1) focusItem(i + 1); }
  else if (e.key === 'Backspace' && !e.target.value && le.items.length > 1) { e.preventDefault(); leDo('del', i); const p = $('#li' + Math.max(0, i - 1)); if (p) { p.setSelectionRange(p.value.length, p.value.length); } }
});
$('#liLevels').addEventListener('change', e => { const l = +e.target.dataset.l; le.levels[l] = e.target.value; drawLe(); leRecord(`Level ${l + 1} set to ${LSTY[e.target.value]}`); $('#lv' + l)?.focus(); });
$('#liStart').addEventListener('input', e => { const v = parseInt(e.target.value, 10); if (v >= 1) { le.start = v; $('#liPrev').innerHTML = lePrevHTML(); const mk = contMarkers(le, le.items, le.levels, le.start); document.querySelectorAll('#liItems .mk').forEach((m, i) => m.textContent = mk[i]); leTyped('Changed first number'); } });
$('#liStart').addEventListener('change', () => { leFlush(); drawLe(); });
$('#liProb').addEventListener('click', e => {
  const b = e.target.closest('[data-fix]'); if (!b) return; leFlush(); const f = b.dataset.fix;
  if (f === 'jump') { let pl = leBase(); le.items.forEach(it => { if (it.cont) return; if (it.lvl > pl + 1) it.lvl = pl + 1; pl = it.lvl; }); fixCont(le.items, leBase()); }
  if (f === 'lead') le.items.forEach((it, i) => { if (it.cont && !le.items.slice(0, i).some(x => !x.cont)) delete it.cont; });
  if (f === 'empty') le.items = le.items.filter(it => it.t.trim());
  if (f === 'marker') le.items.forEach(it => it.t = stripMarker(it.t).trim());
  const label = {jump: 'Fixed level jumps', empty: 'Removed empty items', marker: 'Removed typed markers', lead: 'Made it a numbered item'}[f];
  drawLe(); leRecord(label); say(label + '.'); ($('#liProb button') || $('#li0'))?.focus();
});
$('#liCont').onchange = e => { leFlush(); le.cont = e.target.checked; fixCont(le.items, leBase()); drawLe(); leRecord(le.cont ? 'Continued from previous list' : 'Started a new list'); $('#liCont').focus(); };
$('#liAddEnd').onclick = () => { leFlush(); const last = le.items[le.items.length - 1]; le.items.push({t: '', lvl: last ? last.lvl : 0}); drawLe(); leRecord('Added an item'); focusItem(le.items.length - 1); };
$('#liRedetect').onclick = () => {
  leFlush(); const r = le.r, L = parseList(toLines(cur().items.filter(it => inShape(center(it), r))));
  if (!L.items.length) { $('#liDetect').textContent = 'No text was found inside this block on the page.'; return; }
  le.items = L.items; le.levels = L.levels.slice(); le.start = L.start; while (le.levels.length < LMAX) le.levels.push('bullet');
  drawLe(); leRecord('Detected again from page');
  const n = new Set(L.items.map(i => i.lvl)).size;
  $('#liDetect').textContent = `Detected ${L.items.length} items, ${n} level${n > 1 ? 's' : ''} deep.`;
};
$('#liTextBox').addEventListener('toggle', () => { if ($('#liTextBox').open) $('#liText').value = le.items.map(it => '  '.repeat(it.lvl) + (it.cont ? '¶ ' : '') + it.t).join('\n'); });
$('#liUseText').onclick = () => {
  leFlush(); const lines = $('#liText').value.split('\n').filter(l => l.trim());
  const items = lines.map(l => { const ws = l.match(/^[ \t]*/)[0].replace(/\t/g, '  ').length; const t = l.trim(); return /^¶/.test(t) ? {t: t.slice(1).trim(), lvl: 0, cont: true} : {t: stripMarker(t).trim(), lvl: Math.min(LMAX - 1, Math.floor(ws / 2))}; });
  let pl = leBase(); items.forEach(it => { if (it.cont) return; if (it.lvl > pl + 1) it.lvl = pl + 1; pl = it.lvl; }); fixCont(items, leBase());
  le.items = items; drawLe(); leRecord('Replaced items from text'); $('#liTextBox').open = false; focusItem(0);
};
$('#liUndo').onclick = () => leUndo(); $('#liRedo').onclick = () => leRedo();
$('#liHist').addEventListener('click', e => { const b = e.target.closest('[data-hi]'); if (!b) return; const i = +b.dataset.hi; while (le.hist.length > i) leUndo(); $('#liHistBox').open = false; });
addEventListener('keydown', e => { // Escape with focus outside the editor still asks before closing
  if (e.key !== 'Escape' || e.defaultPrevented) return;
  if (ldlg.open && !ldlg.contains(e.target)) { e.preventDefault(); $('#liConfirm').hidden ? leAskClose() : $('#liKeep').click(); }
  else if (tdlg.open && !tdlg.contains(e.target)) { e.preventDefault(); $('#edConfirm').hidden ? askClose() : $('#edKeep').click(); }
}, true);
ldlg.addEventListener('keydown', e => {
  if (!le) return; const k = e.key.toLowerCase(), mod = e.ctrlKey || e.metaKey;
  if (mod && k === 'z' && e.target.id !== 'liText') { e.preventDefault(); e.shiftKey ? leRedo() : leUndo(); }
  else if (mod && k === 'y' && e.target.id !== 'liText') { e.preventDefault(); leRedo(); }
  else if (mod && k === 's') { e.preventDefault(); $('#liSave').click(); }
  else if (e.key === 'Escape' && !e.target.closest('details[open]')) { e.preventDefault(); if ($('#liConfirm').hidden) leAskClose(); else $('#liKeep').click(); } // handled here so the browser never closes the window without asking
}, true);
function leAskClose(){ leFlush(); if (le && le.hist.length) { $('#liConfirm').hidden = false; $('#liKeep').focus(); } else ldlg.close(); }
ldlg.addEventListener('cancel', e => { e.preventDefault(); leAskClose(); });
$('#liCancel').onclick = leAskClose;
$('#liDiscard').onclick = () => ldlg.close();
$('#liKeep').onclick = () => { $('#liConfirm').hidden = true; focusItem(le.focus || 0); };
$('#liSave').onclick = () => {
  leFlush(); const r = le.r, its = le.items.map(it => ({t: it.t.trim(), lvl: it.lvl, ...(it.cont ? {cont: true} : {})})).filter(it => it.t);
  const base = leBase(); let pl = base; its.forEach(it => { if (it.cont) return; if (it.lvl > pl + 1) it.lvl = pl + 1; pl = it.lvl; }); fixCont(its, base); // Word cannot skip a level
  commit('Edited a list');
  r.items = its; r.levels = le.levels.slice(); r.start = le.start; r.cont = !!(le.cont && le.prev); r.kind = r.levels[0] === 'bullet' ? 'ul' : 'ol'; r.text = its.map(i => i.t).join('\n');
  ldlg.close(); render(); say('List saved.');
};
ldlg.addEventListener('close', () => { le = null; document.querySelector(`.pick[data-id="${state.sel}"]`)?.focus(); });

/* ---------- list interactions ---------- */
$('#orderList').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  const pg = cur();
  if (b.dataset.id) {
    const id = +b.dataset.id;
    if (state.ordering) { addOrder(id); return; }
    state.sel = id; render(); $('#dKind')?.focus(); return;
  }
  const id = +(b.dataset.up || b.dataset.down), dir = b.dataset.up ? -1 : 1;
  const i = pg.regions.findIndex(r => r.id === id), j = i + dir;
  if (j < 0 || j >= pg.regions.length || pg.regions[j].skip) return;
  commit('Moved a block ' + (dir < 0 ? 'up' : 'down')); [pg.regions[i], pg.regions[j]] = [pg.regions[j], pg.regions[i]];
  render();
  document.querySelector(`[data-${dir < 0 ? 'up' : 'down'}="${id}"]`)?.focus();
});

/* ---------- modes ---------- */
function setMode(m){
  if (m !== 'select' && state.view === 'word') setView('page'); // drawing and ordering happen on the page
  state.mode = m; if (m !== 'cut') { cutPts = []; state.cutTarget = null; }
  if (m === 'order') { state.ordering = []; state.sel = null; }
  else state.ordering = null;
  render();
}
document.querySelectorAll('[data-mode]').forEach(b => b.onclick = () => setMode(b.dataset.mode));
function addOrder(id){
  const o = state.ordering;
  const at = o.indexOf(id);
  if (at >= 0) o.splice(at, 1); else o.push(id);
  render();
}
function finishOrdering(){
  const pg = cur(), o = state.ordering;
  if (o.length) {
    commit('Set reading order by clicking');
    const picked = o.map(id => pg.regions.find(r => r.id === id));
    picked.forEach(r => r.skip = false);
    const rest = pg.regions.filter(r => !o.includes(r.id));
    rest.forEach(r => r.skip = true);
    pg.regions = [...picked, ...rest];
  }
  state.ordering = null; state.mode = 'select'; render();
}
$('#autoPage').onclick = () => { commit('Auto ordered page'); autoOrder(cur()); state.ordering = null; state.mode = 'select'; render(); };
$('#autoAll').onclick = () => { commit('Auto ordered all pages'); state.pages.forEach(autoOrder); state.ordering = null; state.mode = 'select'; render(); };
function autoTag(pages){
  const had = pages.some(pg => pg.regions.length);
  commit(pages.length > 1 ? 'Auto tagged all pages' : 'Auto tagged page');
  // slides keep PowerPoint's own reading order (the order screen readers use there); PDF pages are put in order by position
  pages.forEach(pg => { if (pg.slide) pg.regions = detectSlide(pg); else if (pg.docx) pg.regions = detectDocx(pg); else { const flds = pg.regions.filter(isField); pg.regions = detect(pg); mergeMath(pg); pg.regions.forEach(r => autoInlineMath(pg, r)); autoOrder(pg);
    // form fields stay (with your changes), and fields already in the PDF join the reading order next to their labels
    pg.regions.push(...flds); placeFields(pg, flds); addPdfFields(state.pages.indexOf(pg)); } });
  // a list whose first lines have no number carries on an item from the page before
  pages.forEach(pg => pg.regions.forEach(r => { if ((r.kind === 'ul' || r.kind === 'ol') && looksContinued(r)) r.cont = true; }));
  { const pdfPages = pages.filter(pg => !pg.slide && !pg.docx); if (pdfPages.length) { rankHeadings(pdfPages); joinNoteCarry(pdfPages); markCarryOn(pdfPages); } }
  state.sel = null; state.ordering = null; state.mode = 'select'; render();
  say((pages.length > 1 ? 'All pages tagged.' : 'Page tagged.') + (had ? ' Blocks you had before were replaced. Undo brings them back.' : ''));
}
$('#tagPage').onclick = () => autoTag([cur()]);
$('#tagAll').onclick = () => autoTag(state.pages);
$('#clearPage').onclick = () => { if (!cur().regions.length) return; commit('Cleared page'); cur().regions = []; state.sel = null; state.ordering = null; render(); say('Page cleared. Undo brings the blocks back.'); };
$('#prev').onclick = () => showPage(state.cur - 1);
$('#next').onclick = () => showPage(state.cur + 1);
// the zoom buttons work on whichever view is showing: the PDF page or the Word view
const zoomBy = f => { if (state.view === 'word') { state.wvZoom = f ? Math.min(3, Math.max(0.4, (state.wvZoom || 1) * f)) : 1; wvFit(); } else { state.zoom = f ? Math.min(3, Math.max(0.4, state.zoom * f)) : 1; drawCanvas(); } };
$('#zoomIn').onclick = () => zoomBy(1.25);
$('#zoomOut').onclick = () => zoomBy(1 / 1.25);
if ($('#zoomFit')) $('#zoomFit').onclick = () => zoomBy(0);

/* ---------- pointer on the page ---------- */
function svgPt(e){ const p = svg.createSVGPoint(); p.x = e.clientX; p.y = e.clientY; const q = p.matrixTransform(svg.getScreenCTM().inverse()); return [q.x, q.y]; }
let drag = null;
svg.addEventListener('pointerdown', e => {
  if (e.button === 2) return;
  const om = e.target.closest('.ocrflag');
  if (om && state.mode === 'select' && !state.ordering) { e.preventDefault(); e.stopPropagation(); openVerify(state.cur, +om.dataset.ocr); return; }
  const mk = e.target.closest('.refmk');
  if (mk && state.mode === 'select') { e.preventDefault(); e.stopPropagation(); if (mk.dataset.jpi) jumpTo(+mk.dataset.jpi, +mk.dataset.jid); return; }
  const x = e.target.closest('[data-del]');
  if (x && !state.ordering) { e.preventDefault(); e.stopPropagation(); deleteRegion(+x.dataset.del); return; }
  const sc = e.target.closest('[data-cut]');
  if (sc && !state.ordering) { e.preventDefault(); e.stopPropagation(); startCut(+sc.dataset.cut); return; }
  if (state.mode === 'cut') { cutDown = {p: svgPt(e), free: false}; svg.setPointerCapture(e.pointerId); e.preventDefault(); return; }
  if (state.mode === 'draw' || state.mode === 'field') { drag = {a: svgPt(e)}; svg.setPointerCapture(e.pointerId); e.preventDefault(); return; }
  const pfm = e.target.closest('[data-pf]');
  if (pfm && state.mode === 'select' && !state.ordering) { e.preventDefault(); addPdfField(+pfm.dataset.pf); return; }
  const g = e.target.closest('g[data-id]'); const id = g ? +g.dataset.id : null;
  if (state.ordering) { if (id) addOrder(id); return; }
  state.sel = id; render();
});
svg.addEventListener('dblclick', e => {
  if (state.mode === 'cut') { e.preventDefault(); // the double-click's two clicks added the same point twice
    if (cutPts.length > 1) cutPts.pop(); if (cutPts.length >= 3) finishCut(); return; }
  const g = e.target.closest('g[data-id]'); if (!g || state.ordering) return;
  const r = cur().regions.find(r => r.id === +g.dataset.id);
  if (r && r.kind === 'table') openTable(r);
  else if (r && r.kind === 'math') openMath(r);
  else if (r && (r.kind === 'ul' || r.kind === 'ol')) openList(r);
});
// Stop the browser's or desktop app's own right-click menu anywhere over the page, then show ours.
svg.addEventListener('contextmenu', e => {
  e.preventDefault(); e.stopPropagation();
  const g = e.target.closest('g[data-id]'); if (!g || state.ordering || state.mode === 'draw') return; state.sel = +g.dataset.id; render(); openMenu(+g.dataset.id, e.clientX, e.clientY, null);
});
$('#orderList').addEventListener('contextmenu', e => {
  const b = e.target.closest('.pick'); if (!b || state.ordering) return;
  e.preventDefault(); const id = +b.dataset.id; state.sel = id; render();
  const after = document.querySelector(`.pick[data-id="${id}"]`), rc = after.getBoundingClientRect();
  openMenu(id, e.clientX || rc.left + 20, e.clientY || rc.bottom, after);
});

/* ---------- right-click menu ---------- */
const menu = $('#ctx'); let menuReturn = null;
function openMenu(id, x, y, ret){
  const r = cur().regions.find(r => r.id === id); if (!r) return;
  htmlMenu(r, id, x, y, ret);
}
function htmlMenu(r, id, x, y, ret){
  menuReturn = ret;
  menu.innerHTML = `<p class="mh" id="ctxH">Change to</p>
    <div role="group" aria-labelledby="ctxH">${Object.entries(KINDS).map(([k, v]) => `<button type="button" role="menuitemradio" aria-checked="${k === r.kind}" data-kind="${k}"><i style="background:${v.c}"></i>${v.label}</button>`).join('')}</div>
    <hr>
    ${r.kind === 'table' ? '<button type="button" role="menuitem" data-act="table">Edit table…</button>' : ''}
    ${r.kind === 'ul' || r.kind === 'ol' ? '<button type="button" role="menuitem" data-act="list">Edit list…</button>' : ''}
    ${r.kind === 'img' ? '<button type="button" role="menuitem" data-act="alt">Add or edit alt text…</button>' : ''}
    <button type="button" role="menuitem" data-act="skip">${r.skip ? 'Include in Word file' : 'Leave out of Word file'}</button>
    <button type="button" role="menuitem" data-act="del" class="danger">Delete block</button>`;
  menu.dataset.id = id; menu.hidden = false; menu.openedAt = performance.now();
  const mw = menu.offsetWidth, mh = menu.offsetHeight;
  menu.style.left = Math.max(8, Math.min(x, innerWidth - mw - 8)) + 'px';
  menu.style.top = Math.max(8, Math.min(y, innerHeight - mh - 8)) + 'px';
  (menu.querySelector('[aria-checked=true]') || menu.querySelector('button')).focus();
}
function closeMenu(back = true){
  if (menu.hidden) return; menu.hidden = true;
  if (back && menuReturn && document.contains(menuReturn)) menuReturn.focus();
}
function menuDo(id, kind, act){
  const r = cur().regions.find(r => r.id === id); if (!r) return;
  if (kind) setKind(r, kind);
  else if (act === 'del') deleteRegion(r.id);
  else if (act === 'skip') { commit(r.skip ? 'Included a block' : 'Left out a block'); r.skip = !r.skip; const pg = cur(); pg.regions = [...pg.regions.filter(x => !x.skip), ...pg.regions.filter(x => x.skip)]; render(); }
  else if (act === 'table') openTable(r);
  else if (act === 'list') openList(r);
  else if (act === 'alt') { state.sel = r.id; render(); $('#dAlt')?.focus(); }
}
menu.addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  const id = +menu.dataset.id; closeMenu(false);
  menuDo(id, b.dataset.kind, b.dataset.act);
});
menu.addEventListener('keydown', e => {
  const items = [...menu.querySelectorAll('button')], i = items.indexOf(document.activeElement);
  if (e.key === 'ArrowDown') { e.preventDefault(); items[(i + 1) % items.length].focus(); }
  else if (e.key === 'ArrowUp') { e.preventDefault(); items[(i - 1 + items.length) % items.length].focus(); }
  else if (e.key === 'Home') { e.preventDefault(); items[0].focus(); }
  else if (e.key === 'End') { e.preventDefault(); items[items.length - 1].focus(); }
  else if (e.key === 'Escape' || e.key === 'Tab') { e.preventDefault(); closeMenu(); }
});
addEventListener('pointerdown', e => { if (!menu.hidden && !menu.contains(e.target)) closeMenu(false); }, true);
addEventListener('scroll', () => { if (performance.now() - (menu.openedAt || 0) > 300) closeMenu(false); }, true); // opening can re-lay out the side panel, which scrolls it
svg.addEventListener('pointermove', e => {
  if (cutDown) {
    const p = svgPt(e), q = cutDown.p, k = cur().w / svg.clientWidth;
    if (!cutDown.free && Math.hypot(p[0] - q[0], p[1] - q[1]) > 5 * k) { cutDown.free = true; cutPts = [q]; }
    if (cutDown.free) { const l = cutPts[cutPts.length - 1]; if (Math.hypot(p[0] - l[0], p[1] - l[1]) > 2 * k) { cutPts.push(p); drawCut(); } }
    return;
  }
  if (!drag) return;
  const b = svgPt(e), a = drag.a, d = $('#draft');
  drag.box = {x: Math.min(a[0], b[0]), y: Math.min(a[1], b[1]), w: Math.abs(a[0] - b[0]), h: Math.abs(a[1] - b[1])};
  d.setAttribute('x', drag.box.x); d.setAttribute('y', drag.box.y); d.setAttribute('width', drag.box.w); d.setAttribute('height', drag.box.h); d.setAttribute('visibility', 'visible');
});
svg.addEventListener('pointerup', () => {
  if (cutDown) {
    const d = cutDown; cutDown = null;
    if (d.free) { if (cutPts.length >= 3) finishCut(); else { cutPts = []; drawCut(); } return; }
    const k = cur().w / svg.clientWidth, f = cutPts[0];
    if (cutPts.length >= 3 && Math.hypot(d.p[0] - f[0], d.p[1] - f[1]) < 8 * k) { finishCut(); return; }
    cutPts.push(d.p); drawCut(); return;
  }
  if (!drag) return;
  const box = drag.box, a = drag.a; drag = null;
  if (state.mode === 'field') { if (!box || box.w < 4 || box.h < 4) { render(); addFieldAt(a); } else addDrawnField(box); return; }
  if (!box || box.w < 6 || box.h < 6) { render(); return; }
  addDrawn(box);
});

/* ---------- scissors: cut a block, or new content, to any shape ---------- */
let cutPts = [], cutDown = null;
function startCut(id){ state.mode = 'cut'; state.cutTarget = id; state.ordering = null; state.sel = id; cutPts = []; render(); say('Scissors on. Outline what to keep.'); }
function drawCut(){
  const g = $('#cutDraft'); if (!g) return;
  if (state.mode !== 'cut' || !cutPts.length) { g.innerHTML = ''; return; }
  const rad = cur().w / 160;
  g.innerHTML = `<polyline class="cutline" points="${cutPts.map(p => p.join(',')).join(' ')}"></polyline>` + (cutPts.length < 40 ? cutPts.map((p, i) => `<circle class="cutdot${i ? '' : ' first'}" cx="${p[0]}" cy="${p[1]}" r="${i ? rad * 0.6 : rad}"></circle>`).join('') : `<circle class="cutdot first" cx="${cutPts[0][0]}" cy="${cutPts[0][1]}" r="${rad}"></circle>`);
}
function finishCut(){
  if (cutPts.length < 3) { say('A shape needs at least three points.'); return; }
  const pg = cur(), poly = cutPts.map(p => [Math.max(0, Math.min(pg.w, p[0])), Math.max(0, Math.min(pg.h, p[1]))]), box = polyBox(poly);
  cutPts = [];
  const t = state.cutTarget && pg.regions.find(r => r.id === state.cutTarget);
  state.cutTarget = null;
  if (t) {
    commit('Cut a block to shape');
    Object.assign(t, box); t.poly = poly;
    const its = pg.items.filter(it => inPoly(center(it), poly));
    if (t.kind === 'ul' || t.kind === 'ol') { t.text = listItems(toLines(its)).join('\n'); applyList(t, parseList(toLines(its))); ensureList(t); }
    else if (t.kind === 'table') makeTable(pg, t);
    else if (t.kind === 'poem') makePoem(pg, t);
    else if (t.kind !== 'img') t.text = orderedText(its);
    t.note = 'Cut to shape by you. Only what is inside the shape is kept.';
    state.mode = 'select'; state.sel = t.id; render(); say('Block cut to shape.');
  } else addDrawn(box, poly);
}

/* ---------- poems: every line stays a line, stanzas come from the larger gaps, indents are kept ---------- */
const POEM_STEP = '    '; // in the text field, 4 spaces at the start of a line = one indent step
const NUMONLY = /^\s*\d{1,4}\s*$/;
function poemRows(pg, shape){
  const pieces = toLines(pg.items.filter(it => inShape(center(it), shape)));
  const words = pieces.filter(p => !NUMONLY.test(p.text));
  if (!words.length) return null;
  const minX = Math.min(...words.map(p => p.x)), size = words.map(p => p.size).sort((a, b) => a - b)[words.length >> 1];
  // line numbers in the margin (5, 10, 15…): a piece that is only a number, standing apart from the lines
  const rows = [];
  for (const p of pieces.slice().sort((a, b) => a.y - b.y || a.x - b.x)) {
    const row = rows.find(r => Math.abs((r.y + r.h / 2) - (p.y + p.h / 2)) < Math.min(r.h, p.h) * 0.5);
    if (NUMONLY.test(p.text) && (p.x > minX + size * 2 || p.x + p.w < minX)) { (row || (rows[rows.length] = {y: p.y, h: p.h, ps: [], nums: []})).nums.push(p); continue; }
    if (row) row.ps.push(p); else rows.push({y: p.y, h: p.h, ps: [p], nums: []});
  }
  const lines = rows.filter(r => r.ps.length).map(r => { r.ps.sort((a, b) => a.x - b.x);
    return {text: r.ps.map(p => p.text).join(' ').replace(/\s+/g, ' ').trim(), x: r.ps[0].x, right: Math.max(...r.ps.map(p => p.x + p.w)), y: Math.min(...r.ps.map(p => p.y)), h: Math.max(...r.ps.map(p => p.y + p.h)) - Math.min(...r.ps.map(p => p.y)), nums: r.nums}; })
    .sort((a, b) => a.y - b.y);
  const gaps = lines.slice(1).map((l, i) => l.y - lines[i].y), pitch = gaps.slice().sort((a, b) => a - b)[gaps.length >> 1] || size * 1.2;
  // indent steps: the distinct starting positions, left to right
  const offs = []; for (const o of lines.map(l => l.x - minX).sort((a, b) => a - b)) if (!offs.length || o - offs[offs.length - 1] > size * 0.8) offs.push(o);
  let st = 0;
  lines.forEach((l, i) => { if (i && l.y - lines[i - 1].y > pitch * 1.45) st++; l.st = st; l.lvl = Math.max(0, offs.findIndex((o, k) => k === offs.length - 1 || (l.x - minX) < (o + offs[k + 1]) / 2)); });
  return {lines, indents: offs, stanzas: st + 1, dropped: rows.flatMap(r => r.nums)};
}
const poemText = P => P.lines.map((l, i) => (i && l.st !== P.lines[i - 1].st ? '\n' : '') + POEM_STEP.repeat(l.lvl) + l.text).join('\n');
function parsePoem(text){ // [[{t, lvl}]] per stanza
  return String(text || '').replace(/\r/g, '').split(/\n[ \t]*\n/).map(st => st.split('\n').filter(l => l.trim()).map(l => {
    const lead = l.match(/^[ \t]*/)[0]; return {t: l.trim(), lvl: Math.min(8, (lead.match(/\t/g) || []).length + Math.ceil(lead.replace(/\t/g, '').length / 4))}; })).filter(st => st.length);
}
// where indent step k sits, in points from the left: the poem's own indents when known, else half an inch a step
const poemIndent = (r, k) => !k ? 0 : (r.indents && r.indents[k] != null && r.indents[k] > 0 ? r.indents[k] : (r.indents && r.indents.length > 1 ? r.indents[r.indents.length - 1] + (k - r.indents.length + 1) * 36 : k * 36));
function makePoem(pg, r){ const P = poemRows(pg, r); if (P) { r.text = poemText(P); r.indents = P.indents.map(v => +v.toFixed(1)); } return r; }
// a box drawn around verse: most lines stop well short of the longest one, and start with a capital or an indent
function looksPoem(pg, shape){
  const P = poemRows(pg, shape); if (!P || P.lines.length < 4) return false;
  const maxR = Math.max(...P.lines.map(l => l.right)), minX = Math.min(...P.lines.map(l => l.x)), w = maxR - minX;
  const inner = P.lines.filter((l, i) => i < P.lines.length - 1 && P.lines[i + 1].st === l.st);
  const short = inner.filter(l => l.right < maxR - w * 0.2).length, caps = P.lines.filter(l => /^[\p{Lu}"'“‘(]/u.test(l.text) || l.lvl > 0).length;
  return inner.length >= 3 && short >= inner.length * 0.4 && caps >= P.lines.length * 0.7;
}
/* ---------- languages: the document's, a block's own, and which language data OCR uses ---------- */
const LANGS = [['en-US','English (United States)','eng'],['en-GB','English (United Kingdom)','eng'],['en-AU','English (Australia)','eng'],['en-CA','English (Canada)','eng'],
  ['fr-FR','French','fra'],['fr-CA','French (Canada)','fra'],['es-ES','Spanish (Spain)','spa'],['es-US','Spanish (United States)','spa'],['es-MX','Spanish (Mexico)','spa'],
  ['de-DE','German','deu'],['it-IT','Italian','ita'],['pt-BR','Portuguese (Brazil)','por'],['pt-PT','Portuguese (Portugal)','por'],['nl-NL','Dutch','nld'],['pl-PL','Polish','pol'],
  ['ru-RU','Russian','rus'],['uk-UA','Ukrainian','ukr'],['el-GR','Greek','ell'],['la','Latin','lat'],['ar','Arabic','ara'],['he-IL','Hebrew','heb'],['hi-IN','Hindi','hin'],
  ['zh-CN','Chinese (Simplified)','chi_sim'],['ja-JP','Japanese','jpn'],['ko-KR','Korean','kor'],['vi-VN','Vietnamese','vie'],['tl-PH','Filipino (Tagalog)','tgl']].map(([code, name, ocr]) => ({code, name, ocr}));
const OCRLANGS = [...new Map(LANGS.map(l => [l.ocr, l.name.replace(/ \(.*\)$/, '')])).entries()].map(([ocr, name]) => ({ocr, name: ocr === 'tgl' ? 'Filipino (Tagalog)' : ocr === 'chi_sim' ? 'Chinese (Simplified)' : name}));
const isRtl = code => /^(ar|he|fa|ur)\b/.test(code || '');
const langName = code => (LANGS.find(l => l.code === code) || {name: code}).name;
const langOpts = (sel, first = '') => first + LANGS.map(l => `<option value="${l.code}"${l.code === sel ? ' selected' : ''}>${esc(l.name)}</option>`).join('');
$('#docLang').innerHTML = langOpts('en-US');
$('#ocrLang').innerHTML = OCRLANGS.map(l => `<option value="${l.ocr}">${esc(l.name)}</option>`).join('');
state.lang = 'en-US';
try { const v = localStorage.getItem('pdf2word:lang'); if (v && LANGS.some(l => l.code === v)) state.lang = v; } catch {}
function setDocLang(code, remember = true){
  if (!LANGS.some(l => l.code === code)) return; state.lang = code; $('#docLang').value = code;
  if (remember) { try { localStorage.setItem('pdf2word:lang', code); } catch {} scheduleSave(); }
}
setDocLang(state.lang, false);
$('#docLang').addEventListener('change', () => setDocLang($('#docLang').value));
// a PDF that says its language (Lang in the file) starts with that one
function langFromPdf(v){ if (!v) return null; v = String(v).trim().toLowerCase(); return (LANGS.find(l => l.code.toLowerCase() === v) || LANGS.find(l => l.code.toLowerCase().split('-')[0] === v.split('-')[0]) || {}).code || null; }
function textIn(pg, shape){ return orderedText(pg.items.filter(it => inShape(center(it), shape))); }
function addDrawn(box, poly){
  const pg = cur();
  commit(poly ? 'Cut a new shape' : 'Drew a box');
  const shape = poly ? {...box, poly} : box;
  const swallowed = pg.regions.filter(r => inShape(center(r), shape));
  const imgArea = swallowed.filter(r => r.kind === 'img').reduce((s, r) => s + overlapArea(r, box), 0);
  const its = pg.items.filter(it => inShape(center(it), shape));
  let r;
  // on a slide, a box around one shape's text takes that shape's own type and text
  const fromSlide = (pg.slide || pg.docx) && !poly ? (pg.docx ? detectDocx(pg) : detectSlide(pg)).filter(x => inShape(center(x), shape)) : [];
  if (fromSlide.length === 1 && imgArea <= area(box) * 0.3) { const {id, x, y, w, h, ...rest} = fromSlide[0]; r = {...rest, skip: false, note: pg.docx ? 'Drawn by you. Type and text taken from the Word file.' : 'Drawn by you. Type and text taken from the slide.'}; }
  else if (imgArea > area(box) * 0.3 || !its.length) r = {kind: 'img', text: '', skip: false, note: 'Drawn by you. Exported as a picture of this area.'};
  else {
    const lines = toLines(its), t = findTables(lines, pg)[0];
    const ruled = pg.rules.v.filter(l => inside([l.x, (l.y0 + l.y1) / 2], box)).length >= 2;
    if (ruled || (t && t.lines.length > lines.length * 0.7)) { r = {kind: 'table', text: '', skip: false}; makeTable(pg, Object.assign(r, shape)); }
    else if (looksMath(orderedText(its)) && lines.length <= 4) r = {kind: 'math', text: orderedText(its), skip: false};
    else if (looksPoem(pg, shape)) { r = makePoem(pg, Object.assign({kind: 'poem', text: '', skip: false}, shape)); delete r.x; delete r.y; delete r.w; delete r.h; delete r.poly; }
    else { r = classify(lines, box, pg); r.skip = false; if (r.kind !== 'ul' && r.kind !== 'ol') r.text = textIn(pg, shape); }
    r.note = poly ? 'Cut to shape by you. Only what is inside the shape is kept.' : 'Drawn by you. Type guessed from what is inside.';
  }
  if (poly && r.kind === 'img') r.note = 'Cut to shape by you. Exported as a picture of just this shape.';
  const alt = swallowed.find(s => s.alt)?.alt || '';
  const reg = {id: uid++, ...box, alt, deco: false, ...r, ...(poly ? {poly} : {})};
  // place it where the first swallowed block was, or by auto order
  const firstIdx = pg.regions.findIndex(x => swallowed.includes(x) && !x.skip);
  pg.regions = pg.regions.filter(x => !swallowed.includes(x));
  if (firstIdx >= 0) pg.regions.splice(Math.min(firstIdx, pg.regions.length), 0, reg);
  else { pg.regions.push(reg); autoOrder(pg); }
  state.sel = reg.id;
  render();
}


/* ---------- Word view: the document as the Word file will show it, rebuilt as you work ---------- */
state.view = 'page';
const wvImgs = new Map(); // picture of a block, kept so the view does not flicker when it is rebuilt
let wvT = 0, wvLastSel = null, wvLastPage = null, wvOnePage = null;
function setView(v){
  if (!state.doc) return;
  state.view = v;
  document.querySelectorAll('[data-view]').forEach(b => b.setAttribute('aria-pressed', b.dataset.view === v));
  const word = v === 'word';
  $('#wordView').hidden = !word; $('#pagewrap').hidden = word; $('#modeBanner').hidden = word; $('#pageWarn').hidden = word;
  if (word) { if (state.mode !== 'select') setMode('select'); wvLastPage = null; wvOnePage = null; wordView(); const el = $('#wvDoc').querySelector('.b.sel') || ($('#wvOne').checked ? null : $('#wvDoc').querySelector(`[data-pi="${state.cur}"]`)); el ? el.scrollIntoView({block: el.classList.contains('sel') ? 'center' : 'start'}) : $('#wordView').scrollIntoView({block: 'start'}); say('Word view, ' + (state.slides ? 'slide ' : 'page ') + (state.cur + 1) + '.'); }
  else { drawCanvas(); render(); say('Page view.'); }
}
document.querySelectorAll('[data-view]').forEach(b => b.onclick = () => setView(b.dataset.view));
const wvSoon = () => { if (state.view !== 'word') return; clearTimeout(wvT); wvT = setTimeout(wordView, 60); };
$('#side').addEventListener('input', wvSoon);
['#wvTags', '#wvOut'].forEach(id => $(id).onchange = wordView);
try { if (localStorage.getItem('pdf2word:wvAll') === '1') $('#wvOne').checked = false; } catch {}
$('#wvOne').onchange = () => { try { localStorage.setItem('pdf2word:wvAll', $('#wvOne').checked ? '0' : '1'); } catch {} wvLastPage = null; wordView(); if ($('#wvOne').checked) $('#stage').scrollTop = 0; };
['#noteMode', '#pageBreaks', '#pnOn', '#spkNotes', '#docLang', '#autoLinks', '#mathGuess'].forEach(id => $(id)?.addEventListener('change', wvSoon));
$('#wvSettings').onclick = () => $('#exportBtn').click();
$('#exportDlg').addEventListener('close', wvSoon);
const wvSty = {h1: 'Heading 1', h2: 'Heading 2', h3: 'Heading 3', p: 'Normal', poem: 'Poem', math: 'Equation', ul: 'List', ol: 'List', notes: 'Note Text', table: 'Table', img: 'Picture'};
function wordView(){
  const doc = $('#wvDoc'); if (!doc || !state.doc) return;
  doc.classList.toggle('tags', $('#wvTags').checked);
  doc.lang = $('#docLang').value || 'en';
  const showOut = $('#wvOut').checked, breaks = $('#pageBreaks').checked, noteMode = $('#noteMode').value;
  const flow = docFlow(), findNote = noteTargets(flow), posOf = new Map(flow.map((f, i) => [f.r, i]));
  const liveIds = new Set(); state.pages.forEach(pg => pg.regions.forEach(r => { if (!r.skip) liveIds.add(r.id); }));
  const fns = [], inFn = new Set();
  const TOK = new RegExp(XLINK.source + '|' + REFTOK.source + '|' + ELINK.source + '|(' + URLRE.source + ')', 'g'), autoLinks = $('#autoLinks').checked;
  const mm = (latex, display) => window.MathLive ? (() => { try { return mathML(latex, display); } catch { return esc(latex); } })() : `<code>${esc(latex)}</code>`;
  if (!window.MathLive && hasMath()) loadMath().then(() => wvSoon()).catch(() => {});
  const rich = (text, pos) => { text = String(text || ''); if (!INMATH.test(text)) return richT(text, pos);
    let out = '', at = 0; for (const m of text.matchAll(/\\\((.+?)\\\)/g)) { out += richT(text.slice(at, m.index), pos) + mm(m[1], false); at = m.index + m[0].length; } return out + richT(text.slice(at), pos); };
  const richT = (text, pos) => {
    let out = '', at = 0; text = String(text || '');
    for (const m of text.matchAll(TOK)) {
      out += esc(text.slice(at, m.index)); at = m.index + m[0].length;
      if (m[5] !== undefined) { out += `<span class="lnk" title="Web link: ${esc(m[6])}">${esc(m[5])}</span>`; continue; }
      if (m[7] !== undefined) { out += autoLinks ? `<span class="lnk" title="Web link: ${esc(urlHref(m[7]))}">${esc(m[7])}</span>` : esc(m[7]); continue; }
      if (m[1] !== undefined) { out += liveIds.has(+m[2]) ? `<span class="lnk" data-go="${+m[2]}" title="Link to another part of the document">${esc(m[1])}</span>` : esc(m[1]); continue; }
      const n = m[3], L = pos === undefined ? null : findNote(n, pos, m[4]), note = L && L.notes.find(x => x.n === n);
      if (!note || noteMode === 'plain') { out += `<sup>${esc(n)}</sup>`; continue; }
      if (noteMode === 'footnotes') { fns.push({t: note.t, pi: curPi}); inFn.add(L.i + '|' + n); out += `<sup class="lnk" title="Footnote ${fns.length}">${fns.length}</sup>`; continue; }
      out += `<sup class="lnk" title="Link to note ${esc(n)}">${esc(n)}</sup>`;
    }
    return out + esc(text.slice(at));
  };
  const one = $('#wvOne').checked, parts = [];
  let h = '', any = false, curPi = 0;
  state.pages.forEach((pg, pi) => {
    curPi = pi; parts[pi] = ''; const h0 = h.length;
    const blocks = pg.regions.filter(r => (showOut || !r.skip) && r.kind !== 'field'); // form fields are for the tagged PDF only
    if (breaks && pi > 0 && any && !one) h += '<hr class="brk">';
    if (!one && $('#wvTags').checked) h += `<div class="pgmark" data-pi="${pi}"><span>${state.slides ? 'Slide' : 'PDF page'} ${pi + 1}</span></div>`;
    const lbl = pn.on ? pageLabel(pi + 1) : null;
    if (lbl !== null) { h += `<p data-pi="${pi}">[${esc(lbl)}]</p>`; any = true; }
    for (const r of blocks) {
      any = true;
      const pos = posOf.get(r), out = r.skip ? ' out' : '', sel = r.id === state.sel ? ' sel' : '';
      const at = (sty, cls = '') => `class="b${out}${sel}${cls}" data-pi="${pi}" data-id="${r.id}" data-sty="${esc(sty)}${r.lang ? ' · ' + esc(langName(r.lang)) : ''}${r.skip ? ' (left out)' : ''}"${r.lang ? ` lang="${esc(r.lang)}"${isRtl(r.lang) ? ' dir="rtl"' : ''}` : ''}`;
      if (r.kind === 'h1' || r.kind === 'h2' || r.kind === 'h3') h += `<${r.kind === 'h1' ? 'h1' : r.kind === 'h2' ? 'h2' : 'h3'} ${at(wvSty[r.kind])}>${rich(r.text.replace(/\s*\n\s*/g, ' ').trim(), pos) || '&nbsp;'}</${r.kind === 'h1' ? 'h1' : r.kind === 'h2' ? 'h2' : 'h3'}>`;
      else if (r.kind === 'p') h += `<div ${at('Normal')}>${r.text.split(/\n\s*\n|\n/).map(t => t.trim()).filter(Boolean).map(t => `<p>${rich(t, pos)}</p>`).join('') || '<p>&nbsp;</p>'}</div>`;
      else if (r.kind === 'math') h += `<div ${at(r.latex ? 'Equation' : 'Equation (not checked yet)', r.latex ? '' : ' miss')}>${r.latex ? mm(r.latex, true) : `<p>${esc(r.text || '')}</p>`}</div>`;
      else if (r.kind === 'poem') h += `<div ${at('Poem')}>${parsePoem(r.text).map(st => `<p class="poem">${st.map(l => `<span style="padding-inline-start:${poemIndent(r, l.lvl) / 72}in">${rich(l.t, pos)}</span>`).join('<br>')}</p>`).join('') || '<p>&nbsp;</p>'}</div>`;
      else if (r.kind === 'notes') h += `<div ${at('Note Text')}>${notesOf(r).filter(x => !(noteMode === 'footnotes' && inFn.has(pos + '|' + x.n))).map(x => `<p class="note">${esc(x.n + (/^\d+$/.test(x.n) ? '. ' : ' '))}${rich(x.t)}${noteMode === 'links' ? ' <span class="lnk">Back to reference ' + esc(x.n) + '</span>' : ''}</p>`).join('')}</div>`;
      else if (r.kind === 'ul' || r.kind === 'ol') {
        ensureList(r); const its = r.items.filter(it => it.t.trim()), mk = contMarkers(r, its, r.levels, r.start);
        let own = 0;
        h += `<div ${at(r.kind === 'ol' ? 'Numbered list' : 'Bulleted list')}>${its.map((it, k) => { if (!it.cont) own = Math.min(5, it.lvl);
          return it.cont ? `<p class="li c" style="--l:${own + 1}">${rich(it.t.trim(), pos)}</p>` : `<p class="li" style="--l:${own + 1}"><span class="mk">${esc(mk[k])}</span>${rich(it.t.trim(), pos)}</p>`; }).join('')}</div>`;
      } else if (r.kind === 'table') {
        const g = r.grid || [], st = r.titleStyle || 'caption';
        const title = r.title ? (st === 'h2' || st === 'h3' || st === 'h4' ? `<${st}>${rich(r.title, pos)}</${st}>` : `<p class="${st === 'caption' ? 'cap' : ''}">${rich(r.title, pos)}</p>`) : '';
        h += `<div ${at('Table' + (r.desc ? '' : ' · no description'), r.desc ? '' : ' miss')} title="${esc(r.desc ? 'Table description: ' + r.desc : 'No table description yet')}">${title}<div style="overflow-x:auto"><table>${g.map(row => `<tr>${row.map(c => c.h ? `<th scope="${c.s === 'row' ? 'row' : 'col'}">${rich(c.t, pos)}</th>` : `<td>${rich(c.t, pos)}</td>`).join('')}</tr>`).join('')}</table></div></div>`;
      } else if (r.kind === 'img') {
        const k = wvKey(pi, r), url = wvImgs.get(k), wpct = Math.min(100, r.w * 96 / 72 / 624 * 100).toFixed(1);
        const sty = r.deco ? 'Picture · decorative' : r.alt ? 'Picture' : 'Picture · no alt text';
        h += `<figure ${at(sty, (r.deco ? ' deco' : '') + (!r.deco && !r.alt ? ' miss' : ''))} title="${esc(r.deco ? 'Decorative: screen readers skip it' : r.alt ? 'Alt text: ' + r.alt : 'No alt text yet')}">${url
          ? `<img src="${url}" alt="${esc(r.deco ? '' : r.alt || '')}" style="width:${wpct}%">`
          : `<div class="ph" data-k="${esc(k)}" data-pi="${pi}" data-rid="${r.id}" style="width:${wpct}%;aspect-ratio:${Math.max(1, r.w).toFixed(1)}/${Math.max(1, r.h).toFixed(1)}">Picture</div>`}</figure>`;
      }
    }
    if (state.slides && $('#spkNotes').checked && pg.notes && !(pg.hidden && !pg.regions.some(r => !r.skip)))
      h += pg.notes.split('\n').map((t, k) => `<p class="spk" data-pi="${pi}">${k ? '' : '<b>Speaker notes: </b>'}${esc(t)}</p>`).join('');
    parts[pi] = h.slice(h0);
  });
  const fnHTML = list => list.length ? `<hr class="fns"><div class="b" data-sty="Footnotes">${list.map(f => `<p class="note"><sup>${fns.indexOf(f) + 1}</sup> ${rich(f.t)}</p>`).join('')}</div>` : '';
  if (one) {
    const pi = state.cur, label = `${state.slides ? 'Slide' : 'PDF page'} ${pi + 1} of ${state.pages.length}`;
    h = parts[pi] ? parts[pi] + fnHTML(fns.filter(f => f.pi === pi)) : `<p class="empty">Nothing from ${label.toLowerCase().replace(/ of \d+$/, '')} goes into Word yet. Tag it with Auto tag, or draw boxes, and it shows up here.</p>`;
    if (breaks && pi > 0 && parts[pi]) h = '<hr class="brk first">' + h;
    $('#wvPage').textContent = label + (breaks ? '' : '. In Word this runs straight on from the page before.');
  } else {
    h += fnHTML(fns);
    if (!any) h = '<p class="empty">Nothing goes into Word yet. Tag pages with Auto tag, or draw boxes, and they show up here.</p>';
    $('#wvPage').textContent = `All ${state.pages.length} ${state.slides ? 'slides' : 'pages'} as one Word document.`;
  }
  const y = $('#stage').scrollTop;
  doc.innerHTML = h;
  wvFit();
  $('#stage').scrollTop = y;
  if (!one && state.cur !== wvLastPage) { wvLastPage = state.cur; if (state.sel === wvLastSel) doc.querySelector(`[data-pi="${state.cur}"]`)?.scrollIntoView({block: 'start'}); }
  if (one) { wvLastPage = null; if (state.cur !== wvOnePage) { wvOnePage = state.cur; if (state.sel === wvLastSel) $('#wordView').scrollIntoView({block: 'start'}); } } else wvOnePage = null;
  if (state.sel !== wvLastSel) { wvLastSel = state.sel; const el = doc.querySelector('.b.sel'); if (el) { const b = el.getBoundingClientRect(); if (b.bottom < 160 || b.top > innerHeight - 40) el.scrollIntoView({block: 'center'}); } }
  wvFill();
}
const wvKey = (pi, r) => `${pi}:${r.x.toFixed(1)},${r.y.toFixed(1)},${r.w.toFixed(1)},${r.h.toFixed(1)}:${r.poly ? r.poly.length + ':' + r.poly.flat().reduce((a, b) => a + b, 0).toFixed(1) : ''}`;
let wvBusy = false;
async function wvFill(){ // draw the pictures one at a time, from the PDF or slide
  if (wvBusy) return; wvBusy = true;
  try {
    for (let el; state.view === 'word' && (el = $('#wvDoc').querySelector('.ph[data-k]:not([data-busy])'));) {
      el.dataset.busy = '1';
      const pi = +el.dataset.pi, r = state.pages[pi]?.regions.find(x => x.id === +el.dataset.rid);
      if (!r) continue;
      const k = el.dataset.k;
      if (!wvImgs.has(k)) {
        try {
          const page = await state.doc.getPage(state.pages[pi].n + 1), scale = Math.min(3, Math.max(1.5, 900 / Math.max(1, r.w)));
          const vp = page.getViewport({scale, offsetX: -r.x * scale, offsetY: -r.y * scale});
          const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(r.w * scale)); c.height = Math.max(1, Math.round(r.h * scale));
          const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
          await page.render({canvasContext: ctx, viewport: vp}).promise;
          let out = c;
          if (r.poly) { out = document.createElement('canvas'); out.width = c.width; out.height = c.height; const o = out.getContext('2d'); o.fillStyle = '#fff'; o.fillRect(0, 0, c.width, c.height);
            o.beginPath(); r.poly.forEach(([px, py], i) => o[i ? 'lineTo' : 'moveTo']((px - r.x) * scale, (py - r.y) * scale)); o.closePath(); o.clip(); o.drawImage(c, 0, 0); }
          const blob = await new Promise(res => out.toBlob(res, 'image/png'));
          wvImgs.set(k, URL.createObjectURL(blob));
        } catch (e) { console.error(e); continue; }
      }
      const img = document.createElement('img'); img.src = wvImgs.get(k); img.alt = r.deco ? '' : r.alt || ''; img.style.width = el.style.width;
      el.replaceWith(img);
      if ($('#wvOne').checked) img.decode().then(wvFit, () => {});
    }
  } finally { wvBusy = false; }
}
// Word view size: like the page view, zoom 1 shows the whole sheet in the window with no scrolling.
// One page at a time: the whole sheet (at least one Letter page, taller if the text runs on) fits.
// All pages: the sheet fits the window's width and the document scrolls.
function wvFit(){
  const st = $('#stage'), doc = $('#wvDoc'), wv = $('#wordView');
  if (!doc || wv.hidden) return;
  const one = $('#wvOne').checked;
  doc.classList.toggle('one', one);
  doc.style.zoom = 1;
  const top = doc.getBoundingClientRect().top - st.getBoundingClientRect().top + st.scrollTop;
  const availW = st.clientWidth - 32 - 190, availH = Math.max(200, st.clientHeight - top - 20); // 190: room for the style names on the left
  const fit = one ? Math.min(availW / 816, availH / Math.max(1056, doc.offsetHeight)) : Math.min(availW / 816, 1.25);
  doc.style.zoom = Math.max(0.15, fit * (state.wvZoom || 1)).toFixed(4);
}
$('#wvDoc').addEventListener('click', async e => {
  const go = e.target.closest('[data-go]');
  if (go) { const b = blockById(+go.dataset.go); if (b) { if (b.pi !== state.cur) await showPage(b.pi); state.sel = b.r.id; render(); $('#wvDoc').querySelector('.b.sel')?.scrollIntoView({block: 'center', behavior: 'smooth'}); } return; }
  const el = e.target.closest('.b[data-id]'); if (!el) return;
  const pi = +el.dataset.pi, id = +el.dataset.id;
  if (pi !== state.cur) await showPage(pi);
  state.sel = id; render();
});
$('#wvDoc').addEventListener('dblclick', e => { const el = e.target.closest('.b[data-id]'); if (!el) return; setView('page'); jumpTo(+el.dataset.pi, +el.dataset.id); });

/* ---------- web links in a block's text: [words](https://…) ---------- */
function webLinksOf(text){
  const out = [], TOK = new RegExp(ELINK.source + '|(' + URLRE.source + ')', 'g');
  for (const m of String(text || '').matchAll(TOK)) out.push(m[1] !== undefined ? {text: m[1], url: m[2], at: m.index, raw: m[0]} : {text: m[3], url: urlHref(m[3]), at: m.index, raw: m[0], bare: true});
  return out;
}
function webLinksPanel(r){
  const ls = webLinksOf(r.text); if (!ls.length) return '';
  return `<div class="lkbox"><b>Web links in this block (${ls.length})</b><ul>${ls.map((l, k) => `<li><span>${l.bare ? 'Address' : '"' + esc(l.text) + '"'}</span> <span class="hint" style="flex-basis:auto;word-break:break-all">${esc(l.url)}</span>
    <span class="row" style="gap:4px;flex-basis:100%">${l.bare ? `<button type="button" class="lk" data-wl="name" data-k="${k}">Give it link text</button>` : `<button type="button" class="lk" data-wl="edit" data-k="${k}">Edit</button>`}${l.bare ? '' : `<button type="button" class="lk" data-wl="off" data-k="${k}">Remove link</button>`}</span></li>`).join('')}</ul>
    ${ls.some(l => l.bare) ? `<p class="hint" style="margin-top:6px">Bare addresses become links in Word${$('#autoLinks').checked ? '' : ' only if that export setting is on'}. Screen readers read them letter by letter, so link text is better.</p>` : ''}</div>`;
}
function wireWebLinks(r){
  const ta = $('#dText'), form = $('#dLinkForm'); if (!ta || !form) return;
  let range = null;
  const open = (text, url, rg) => { range = rg; form.hidden = false; $('#dLinkText').value = text; $('#dLinkUrl').value = url; ($('#dLinkText').value ? $('#dLinkUrl') : $('#dLinkText')).focus(); };
  $('#dAddLink').onclick = () => { const a = ta.selectionStart, b = ta.selectionEnd, sel = ta.value.slice(a, b).trim();
    const lead = ta.value.slice(a, b).length - ta.value.slice(a, b).trimStart().length, a2 = a + lead, b2 = a2 + sel.length;
    const isUrl = /^(https?:\/\/|www\.)\S+$/i.test(sel); open(isUrl ? '' : sel, isUrl ? urlHref(sel) : '', [a2, b2]); };
  $('#dLinkNo').onclick = () => { form.hidden = true; ta.focus(); };
  const ok = () => {
    let text = $('#dLinkText').value.trim().replace(/[\[\]]/g, ''), url = $('#dLinkUrl').value.trim();
    if (!url) { $('#dLinkTip').textContent = 'Type or paste the web address.'; $('#dLinkUrl').focus(); return; }
    if (!/^(https?:|mailto:)/i.test(url)) url = /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(url) ? 'mailto:' + url : 'https://' + url.replace(/^\/+/, '');
    url = url.replace(/\s/g, '%20').replace(/\)/g, '%29');
    if (!text) text = url.replace(/^mailto:/, '');
    const [a, b] = range || [ta.selectionStart, ta.selectionEnd];
    commit('Added a link'); r.text = r.text.slice(0, a) + `[${text}](${url})` + r.text.slice(b);
    render(); say('Link added: ' + text); $('#dText')?.focus();
  };
  $('#dLinkOk').onclick = ok;
  form.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); ok(); } else if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); form.hidden = true; ta.focus(); } });
  document.querySelectorAll('[data-wl]').forEach(btn => btn.onclick = () => {
    const l = webLinksOf(r.text)[+btn.dataset.k]; if (!l) return;
    if (btn.dataset.wl === 'off') { commit('Removed a link'); r.text = r.text.slice(0, l.at) + l.text + r.text.slice(l.at + l.raw.length); render(); say('Link removed. The words stay.'); return; }
    open(l.bare ? '' : l.text, l.url, [l.at, l.at + l.raw.length]);
  });
}
/* ---------- keyboard ---------- */
/* Shortcuts people can change in Settings. Each action has one key (or none). Keys that type text (no Ctrl or Alt)
   do nothing while you type in a box. Fixed keys stay as they are: Esc, Enter and Backspace while cutting, Backspace to
   delete a block, Ctrl+Shift+Z for redo, and the keys inside the table, list, OCR and formula editors. */
const KEYACTS = [
  {g: 'Tools', id: 'select', label: 'Select tool', key: 'V', run: () => !state.ordering && setMode('select')},
  {g: 'Tools', id: 'draw', label: 'Draw box', key: 'B', run: () => !state.ordering && setMode('draw')},
  {g: 'Tools', id: 'cut', label: 'Cut shape (scissors)', key: 'S', run: () => !state.ordering && setMode('cut')},
  {g: 'Tools', id: 'order', label: 'Click to order', key: 'O', run: () => !state.ordering && setMode('order')},
  {g: 'Tools', id: 'field', label: 'Form field tool', key: 'F', run: () => !state.ordering && setMode('field')},
  {g: 'Tools', id: 'forms', label: 'Form fields window', key: '', run: () => openForms()},
  {g: 'Tools', id: 'tag', label: 'Auto tag this page', key: 'A', run: () => autoTag([cur()])},
  {g: 'Tools', id: 'tagAll', label: 'Auto tag all pages', key: '', run: () => $('#tagAll').click()},
  {g: 'Tools', id: 'autoOrder', label: 'Auto order this page', key: '', run: () => $('#autoPage').click()},
  {g: 'Tools', id: 'ocr', label: 'Read text (OCR)', key: '', run: () => $('#ocrBtn').click()},
  {g: 'Tools', id: 'verify', label: 'Verify text', key: '', run: () => !$('#verifyBtn').disabled && $('#verifyBtn').click()},
  {g: 'Tools', id: 'notes', label: 'Link notes', key: '', run: () => $('#refsBtn').click()},
  {g: 'Tools', id: 'xref', label: 'Cross-references', key: '', run: () => $('#xrefBtn').click()},
  {g: 'Tools', id: 'caps', label: 'Fix capitals', key: '', run: () => $('#capsBtn').click()},
  {g: 'Pages and view', id: 'view', label: 'Swap page view and Word view', key: 'W', run: () => setView(state.view === 'word' ? 'page' : 'word')},
  {g: 'Pages and view', id: 'next', label: 'Next page', key: 'PageDown', any: true, run: () => showPage(state.cur + 1)},
  {g: 'Pages and view', id: 'prev', label: 'Previous page', key: 'PageUp', any: true, run: () => showPage(state.cur - 1)},
  {g: 'Pages and view', id: 'goto', label: 'Go to a page number', key: 'Ctrl+G', typing: true, run: () => $('#goPage').focus()},
  {g: 'Pages and view', id: 'zoomIn', label: 'Zoom in', key: '=', run: () => $('#zoomIn').click()},
  {g: 'Pages and view', id: 'zoomOut', label: 'Zoom out', key: '-', run: () => $('#zoomOut').click()},
  {g: 'Pages and view', id: 'zoomFit', label: 'Fit the page in the window', key: '0', run: () => $('#zoomFit').click()},
  {g: 'Editing', id: 'undo', label: 'Undo', key: 'Ctrl+Z', run: () => undo()},
  {g: 'Editing', id: 'redo', label: 'Redo', key: 'Ctrl+Y', run: () => redo()},
  {g: 'Editing', id: 'del', label: 'Delete the selected block', key: 'Delete', run: () => state.sel && state.mode !== 'cut' && deleteSel()},
  {g: 'Files and help', id: 'open', label: 'Open a file', key: 'Ctrl+O', typing: true, noDoc: true, run: () => $('#openBtn').click()},
  {g: 'Files and help', id: 'export', label: 'Export', key: 'Ctrl+E', typing: true, run: () => !$('#exportBtn').disabled && $('#exportBtn').click()},
  {g: 'Files and help', id: 'manual', label: 'User manual', key: 'F1', typing: true, noDoc: true, run: () => openManual()},
  {g: 'Files and help', id: 'keys', label: 'Show the shortcut list', key: '?', noDoc: true, run: () => showKeys()},
  {g: 'Files and help', id: 'settings', label: 'Settings', key: 'Ctrl+,', typing: true, noDoc: true, run: () => openSettings()},
  {g: 'Files and help', id: 'layout', label: 'Customize layout', key: 'Ctrl+Shift+L', typing: true, noDoc: true, run: () => openSettings('layout')},
];
// Keys the app or Windows already uses, or that every window needs
const KEYRESERVED = {'Escape': 'closes windows and goes back to Select', 'Tab': 'moves between buttons', 'Shift+Tab': 'moves between buttons', 'Enter': 'presses buttons',
  'Space': 'presses buttons', 'Ctrl+C': 'is Copy', 'Ctrl+V': 'is Paste', 'Ctrl+X': 'is Cut', 'Ctrl+A': 'is Select all', 'Ctrl+R': 'reloads the app', 'F5': 'reloads the app',
  'Ctrl+0': 'resets the app zoom', 'Ctrl+=': 'is the app zoom', 'Ctrl+-': 'is the app zoom', 'Ctrl+Shift+I': 'opens developer tools', 'F11': 'is full screen', 'F12': 'opens developer tools',
  'Alt+F4': 'closes the app', 'Backspace': 'deletes text', 'Ctrl+Shift+Z': 'is Redo', 'Alt': 'opens the menu bar'};
const KEYNAMES = {' ': 'Space', 'ArrowLeft': 'Left', 'ArrowRight': 'Right', 'ArrowUp': 'Up', 'ArrowDown': 'Down', 'Esc': 'Escape', 'Del': 'Delete', '+': '='};
function comboOf(e){
  let k = e.key; if (!k || /^(Control|Shift|Alt|Meta|AltGraph|CapsLock|NumLock|Dead|Unidentified|Process)$/.test(k)) return null;
  k = KEYNAMES[k] || k;
  const named = k.length > 1, letter = /^[a-z]$/i.test(k);
  if (letter) k = k.toUpperCase();
  const mods = [];
  if (e.ctrlKey || e.metaKey) mods.push('Ctrl');
  if (e.altKey) mods.push('Alt');
  if (e.shiftKey && (named || letter || mods.length)) mods.push('Shift'); // shift is part of a symbol like ? or *, so it is left out there
  return [...mods, k].join('+');
}
const keyLabel = c => !c ? 'Not set' : c.replace(/\+/g, ' + ').replace(/ \+  \+ /, ' + +').replace(/^=$/, '= or +').replace(/PageDown/, 'Page Down').replace(/PageUp/, 'Page Up');
let keymap = {};
function loadKeys(){ let saved = {}; try { saved = JSON.parse(localStorage.getItem('pdf2word:keys') || '{}') || {}; } catch {}
  keymap = {}; KEYACTS.forEach(a => keymap[a.id] = a.id in saved ? saved[a.id] : a.key); }
function saveKeys(){ const out = {}; KEYACTS.forEach(a => { if (keymap[a.id] !== a.key) out[a.id] = keymap[a.id]; }); try { localStorage.setItem('pdf2word:keys', JSON.stringify(out)); } catch {} applyKeyLabels(); }
const actFor = combo => KEYACTS.find(a => keymap[a.id] && keymap[a.id] === combo);
// Button tooltips show the current key, like "Select blocks (V)"
const KEYHINTS = {select: '[data-mode=select]', draw: '[data-mode=draw]', cut: '[data-mode=cut]', order: '[data-mode=order]', tag: '#tagPage', undo: '#undoBtn', redo: '#redoBtn',
  next: '#next', prev: '#prev', zoomIn: '#zoomIn', zoomOut: '#zoomOut', zoomFit: '#zoomFit', keys: '#keysBtn', open: '#openBtn', export: '#exportBtn', view: '[data-view=word]', manual: '#manualBtn', settings: '#setBtn'};
function applyKeyLabels(){
  for (const [id, q] of Object.entries(KEYHINTS)) document.querySelectorAll(q).forEach(b => {
    const base = (b.dataset.tip ||= (b.title || b.getAttribute('aria-label') || '').replace(/\s*\([^)]*\)\s*$/, ''));
    const c = keymap[id]; b.title = c ? `${base} (${keyLabel(c)})` : base;
    if (c) b.setAttribute('aria-keyshortcuts', c.replace(/Ctrl/g, 'Control').replace(/^=$/, '=')); else b.removeAttribute('aria-keyshortcuts');
  });
  if ($('#keysList')) renderKeysList();
  document.querySelectorAll('kbd[data-act]').forEach(k => k.textContent = keyLabel(keymap[k.dataset.act]));
}
loadKeys();

addEventListener('keydown', e => {
  if (keyCapture) return;
  if ($('#exportDlg').open || tdlg.open || ldlg.open || $('#capsDlg').open || $('#refsDlg').open || $('#xrefDlg').open || $('#keysDlg').open || $('#ocrDlg').open || $('#ocrRunDlg').open || $('#mathDlg').open || $('#setDlg').open || $('#manDlg').open || !menu.hidden) return;
  const typing = /INPUT|TEXTAREA|SELECT/.test(document.activeElement?.tagName) || document.activeElement?.isContentEditable;
  const combo = comboOf(e), act = combo && actFor(combo);
  if (act) {
    const plainKey = !/^(Ctrl|Alt)\+/.test(combo) && !/^F\d+$/.test(combo);
    if (typing && !act.typing && (plainKey || act.id === 'undo' || act.id === 'redo')) return; // let the box have its own keys
    if (!state.doc && !act.noDoc) return;
    e.preventDefault(); act.run(); return;
  }
  if (!state.doc) return;
  if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 'z' && !typing) { e.preventDefault(); redo(); }
  else if (e.key === 'Backspace' && !typing && state.sel && state.mode !== 'cut') { e.preventDefault(); deleteSel(); }
  else if (state.mode === 'cut' && e.key === 'Enter' && !typing) { e.preventDefault(); finishCut(); }
  else if (state.mode === 'cut' && e.key === 'Backspace' && !typing && cutPts.length) { e.preventDefault(); cutPts.pop(); drawCut(); }
  else if (e.key === 'Escape' && state.mode !== 'select') { cutPts = []; state.cutTarget = null; setMode('select'); }
});

$('#goForm').addEventListener('submit', e => {
  e.preventDefault();
  const n = parseInt($('#goPage').value, 10), N = state.pages.length;
  if (!(n >= 1 && n <= N)) { say(`Type a page number from 1 to ${N}.`); $('#goPage').value = state.cur + 1; return; }
  $('#goPage').blur(); showPage(n - 1); say(`Page ${n} of ${N}.`);
});
$('#goPage').addEventListener('focus', e => e.target.select());
$('#keysBtn').onclick = () => showKeys();
$('#keysClose').onclick = () => $('#keysDlg').close();

/* ---------- remember work on each PDF in this browser ---------- */
let saveKey = null, saveT = null;
function scheduleSave(){ if (!saveKey) return; clearTimeout(saveT); saveT = setTimeout(saveNow, 800); saveMark(true); }
function saveNow(){
  if (!saveKey) return;
  try { localStorage.setItem(saveKey, JSON.stringify({v: 1, at: Date.now(), n: state.pages.length, regions: state.pages.map(p => p.regions), pn, title: state.title, lang: state.lang})); saveMark(false); }
  catch { saveMark(null); /* storage full or blocked: work still continues, it just is not remembered */ }
}
function offerRestore(key){
  saveKey = null; let saved = null;
  try { saved = JSON.parse(localStorage.getItem(key) || 'null'); } catch {}
  const bar = $('#restoreBar');
  if (!saved || saved.n !== state.pages.length || !saved.regions.some(r => r.length)) { bar.innerHTML = ''; saveKey = key; return; }
  const when = new Date(saved.at).toLocaleString([], {dateStyle: 'medium', timeStyle: 'short'});
  const blocks = saved.regions.reduce((s, r) => s + r.length, 0);
  bar.innerHTML = `<div class="banner" role="status"><b>You worked on this PDF before (${blocks} blocks, last saved ${esc(when)}).</b><button type="button" id="rsYes">Restore my work</button><button type="button" id="rsNo">Start fresh</button></div>`;
  $('#rsYes').onclick = () => {
    saved.regions.forEach((r, i) => state.pages[i].regions = r);
    uid = 1 + Math.max(0, ...saved.regions.flat().map(r => r.id));
    if (saved.pn && saved.pn.segs) { pn.on = saved.pn.on; pn.first = saved.pn.first || 1; pn.broken = !!saved.pn.broken; pn.segs = saved.pn.segs; }
    if (saved.title) state.title = saved.title;
    if (saved.lang) setDocLang(saved.lang, false);
    bar.innerHTML = ''; saveKey = key; render(); say('Your earlier work is back.');
  };
  $('#rsNo').onclick = () => { try { localStorage.removeItem(key); } catch {} bar.innerHTML = ''; saveKey = key; say('Starting fresh.'); };
}

$('#legend').innerHTML = Object.values(KINDS).map(k => `<span style="--c:${k.c}">${esc(k.label)}</span>`).join('');

/* ---------- page number lines ---------- */
const pn = {on: false, first: 1, broken: false, segs: []};
const roman = n => { let o = ''; for (const [v, r] of [[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']]) while (n >= v) { o += r; n -= v; } return o; };
const fmt = (n, st) => st === 'i' ? roman(n) : st === 'I' ? roman(n).toUpperCase() : String(n);
/* Print page numbers run in order through the PDF pages: the first range's numbers first, then the next range's, and so on. */
function pageLabel(i){ // i is the PDF page, counted from 1
  let k = i - pn.first; if (k < 0) return null;
  for (const sg of (pn.broken ? pn.segs : pn.segs.slice(0, 1))) {
    const len = Math.max(0, sg.end - sg.start + 1);
    if (k < len) return fmt(sg.start + k, sg.style);
    k -= len;
  }
  return null;
}
function drawPn(){
  $('#pnBox').hidden = !pn.on;
  $('#pnFirst').value = pn.first; $('#pnFirst').max = state.pages.length;
  $('#pnBreak').checked = pn.broken; $('#pnAddRow').hidden = !pn.broken;
  const segs = pn.broken ? pn.segs : pn.segs.slice(0, 1);
  $('#pnRanges').innerHTML = segs.map((sg, k) => `<div class="pnrow" role="group" aria-label="${k ? 'Range ' + (k + 1) : 'Page numbers'}">
    <b style="min-width:5.5em">${k ? 'Then range ' + (k + 1) : pn.broken ? 'Range 1' : 'Numbers'}</b>
    <label for="ps${k}">start page</label><input type="number" id="ps${k}" data-k="${k}" data-f="start" min="1" value="${sg.start}">
    <label for="pe${k}">end page</label><input type="number" id="pe${k}" data-k="${k}" data-f="end" min="1" value="${sg.end}">
    <label class="sr" for="py${k}">Number style</label><select id="py${k}" data-k="${k}" data-f="style">
      ${[['1','1, 2, 3'],['i','i, ii, iii'],['I','I, II, III']].map(([v, t]) => `<option value="${v}"${sg.style === v ? ' selected' : ''}>${t}</option>`).join('')}</select>
    ${k ? `<button type="button" data-rm="${k}" aria-label="Remove range ${k + 1}">Remove</button>` : ''}</div>`).join('');
  pnPreview();
}
function pnPreview(){
  scheduleSave();
  const N = state.pages.length, segs = pn.broken ? pn.segs : pn.segs.slice(0, 1), out = [];
  let p = pn.first, bad = false;
  for (const sg of segs) {
    const len = sg.end - sg.start + 1;
    if (len < 1) { out.push(`One range ends before it starts (${fmt(sg.start, sg.style)} to ${fmt(sg.end, sg.style)}).`); bad = true; continue; }
    if (p > N) { out.push(`The range [${fmt(sg.start, sg.style)}] to [${fmt(sg.end, sg.style)}] has no PDF pages left to number.`); continue; }
    const last = Math.min(N, p + len - 1);
    out.push(`PDF pages ${p} to ${last} become [${fmt(sg.start, sg.style)}] to [${fmt(sg.start + last - p, sg.style)}].`);
    p += len;
  }
  const used = p - pn.first;
  if (!bad && p <= N) out.push(`PDF pages ${p} to ${N} get no number, because the ranges cover ${used} pages and the PDF has ${N - pn.first + 1} pages to number.`);
  else if (!bad && p - 1 > N) out.push(`The ranges cover ${used} pages but only ${N - pn.first + 1} PDF pages are left, so the last ${p - 1 - N} numbers are not used.`);
  else if (!bad) out.push('That matches the PDF exactly.');
  $('#pnPrev').textContent = out.join(' ');
}
$('#pnOn').onchange = e => { pn.on = e.target.checked; drawPn(); };
$('#pnFirst').addEventListener('input', e => { pn.first = Math.max(1, parseInt(e.target.value, 10) || 1); pnPreview(); });
$('#pnBreak').onchange = e => {
  pn.broken = e.target.checked;
  if (pn.broken && pn.segs.length < 2) { const a = pn.segs[0]; pn.segs.push({start: a.end + 1, end: a.end + 10, style: a.style}); }
  drawPn(); if (pn.broken) $('#ps1')?.focus();
};
$('#pnRanges').addEventListener('input', e => {
  const t = e.target, k = t.dataset.k; if (k === undefined) return;
  const sg = pn.segs[k], f = t.dataset.f, v = f === 'style' ? t.value : Math.max(1, parseInt(t.value, 10) || 1);
  if (f === 'start' && !sg.endSet) { sg.end = v + (sg.end - sg.start); $('#pe' + k).value = sg.end; } // end follows start until you type an end yourself
  if (f === 'end') sg.endSet = true;
  sg[f] = v;
  pnPreview();
});
$('#pnRanges').addEventListener('click', e => { const b = e.target.closest('[data-rm]'); if (!b) return; pn.segs.splice(+b.dataset.rm, 1); if (pn.segs.length < 2) pn.broken = false; drawPn(); $('#pnBreak').focus(); });
$('#pnAdd').onclick = () => { const l = pn.segs[pn.segs.length - 1]; pn.segs.push({start: l.end + 1, end: l.end + 10, style: l.style}); drawPn(); $(`#ps${pn.segs.length - 1}`)?.focus(); };

/* ---------- export ---------- */
const dlg = $('#exportDlg');
$('#exportBtn').onclick = () => { let m = 'word'; try { const d = localStorage.getItem('pdf2word:exDefault') || 'last'; m = d === 'last' ? localStorage.getItem('pdf2word:exType') || 'word' : d; } catch {} openExport(m); };
$('#exType').addEventListener('change', () => { const m = $('#exType').value; try { localStorage.setItem('pdf2word:exType', m); } catch {} openExport(m); });
function openExport(mode){
  if (mode === 'pdf' && (state.slides || state.docx)) mode = 'word';
  const reopen = dlg.open;
  dlg.dataset.mode = mode;
  $('#exType').value = mode; $('#exType').options[1].disabled = !!(state.slides || state.docx);
  $('#exTypeHint').textContent = state.slides ? 'Tagged PDF is for PDF files, so it is not offered for PowerPoint.' : state.docx ? 'Tagged PDF is for PDF files, so it is not offered for Word.' : mode === 'pdf' ? '' : '';
  $('#exTitle').textContent = 'Export';
  $('#doExport').textContent = mode === 'pdf' ? 'Create tagged PDF' : 'Create Word file';
  $('#docTitle').previousElementSibling.textContent = mode === 'pdf' ? 'Document title (shown in the PDF reader\'s title bar)' : 'Document title (saved in the Word file properties)';
  $('#saveDirLbl').textContent = mode === 'pdf' ? 'Save the PDF in this folder' : 'Save the Word file in this folder';
  $('#tagReport').hidden = true; fontHint();
  const word = state.slides ? 'slide' : 'page', Np = state.pages.length;
  $('#rangeLegend').textContent = state.slides ? 'Slides to export' : 'Pages to export';
  $('#rgAllTxt').textContent = `The whole document (${Np} ${word}${Np > 1 ? 's' : ''})`;
  $('#rgCurTxt').textContent = `Only the ${word} you are on (${word} ${state.cur + 1})`;
  $('#rgHint').textContent = state.slides ? 'Slide numbers. Separate with commas; use a dash for a range, like 1-5, 8.' : 'PDF page numbers (the page box in the toolbar), not print numbers. Separate with commas; use a dash for a range.';
  rangeUi();
  if (state.ordering) finishOrdering();
  if (!reopen) $('#docTitle').value = state.title;
  const missing = [], empty = [], scanned = [];
  state.pages.forEach((pg, i) => {
    const live = pg.regions.filter(r => !r.skip && !(r.kind === 'img' && r.deco));
    if (!live.length) empty.push(i + 1);
    if (pg.scanned) scanned.push(i + 1);
    pg.regions.forEach(r => { if (r.kind === 'img' && !r.skip && !r.deco && !r.alt.trim()) missing.push([i, r.id]); });
  });
  const hasH = state.pages.some(pg => pg.regions.some(r => !r.skip && /^h/.test(r.kind)));
  const notes = [];
  if (missing.length) notes.push(`<li>${missing.length} image${missing.length > 1 ? 's have' : ' has'} no alt text. <button type="button" id="goMissing">Show the first one</button></li>`);
  if (!hasH) notes.push('<li>No headings are set. Screen reader users rely on headings to move around.</li>');
  if (empty.length) notes.push(`<li>Nothing is included from page ${empty.join(', ')}.</li>`);
  { const names = fieldNames(); let nf = 0, bad = 0, un = 0; state.pages.forEach(pg => { un += pfUnplaced(pg).length; pg.regions.forEach(r => { if (!isField(r) || r.f.remove) return; nf++; if (fieldIssues(r, pg, names).some(x => x.sev === 'err')) bad++; }); });
    if (mode !== 'pdf' && nf + un) notes.push(`<li>This document has ${nf + un} form field${nf + un > 1 ? 's' : ''}. Word export leaves fields out: export a tagged PDF to keep them fillable.</li>`);
    else if (bad || un) notes.push(`<li>${bad ? `${bad} form field${bad > 1 ? 's need' : ' needs'} a fix (tooltip, unique name or choices). ` : ''}${un ? `${un} field${un > 1 ? 's' : ''} from the PDF ${un > 1 ? 'are' : 'is'} not in the reading order, so ${un > 1 ? 'they go' : 'it goes'} at the end. ` : ''}<button type="button" onclick="document.getElementById('formsBtn').click()">Open Form fields</button></li>`); }
  { const unm = []; state.pages.forEach((pg, i) => pg.regions.forEach(r => { if (r.kind === 'math' && !r.skip && !r.latex) unm.push(i + 1); })); if (unm.length) notes.push(`<li>${unm.length} formula${unm.length > 1 ? 's are' : ' is'} not checked yet (page ${[...new Set(unm)].join(', ')}). Open Edit formula on each, so Word gets a real equation and screen readers hear the math.</li>`); }
  if (scanned.length) notes.push(`<li>Page ${scanned.join(', ')} looks scanned and has no real text, so ${mode === 'pdf' ? 'a screen reader has nothing to read there' : 'it has no words to export'}. Use Read text (OCR) first.</li>`);
  { const unchecked = ocrPages().reduce((n, pi) => n + ocrFlagged(state.pages[pi]).length, 0); if (unchecked) notes.push(`<li>${unchecked} word${unchecked > 1 ? 's' : ''} that OCR may have misread ${unchecked > 1 ? 'are' : 'is'} not checked yet. Use Verify text.</li>`); }
  { const hs = []; state.pages.forEach((pg, i) => pg.regions.forEach(r => { if (r.skip) return; if (/^h\d$/.test(r.kind)) hs.push([+r.kind[1], i + 1]); else if (r.kind === 'table' && r.title && /^h\d$/.test(r.titleStyle || '')) hs.push([+r.titleStyle[1], i + 1]); }));
    let bad = hs.length && hs[0][0] !== 1 ? `The first heading (page ${hs[0][1]}) is Heading ${hs[0][0]}, not Heading 1.` : '';
    for (let k = 1; !bad && k < hs.length; k++) if (hs[k][0] > hs[k - 1][0] + 1) bad = `Heading levels skip on page ${hs[k][1]}: Heading ${hs[k - 1][0]} is followed by Heading ${hs[k][0]}.`;
    if (bad) notes.push(`<li>${bad} Screen readers, and the PDF/UA check, expect headings to go down one level at a time.</li>`); }
  if (mode === 'pdf') {
    const out = []; state.pages.forEach((pg, i) => { if (!pg.regions.length) return; const n = pg.items.filter(it => !pg.regions.some(r => inShape(center(it), r))).length; if (n) out.push(`${i + 1} (${n})`); });
    if (out.length) notes.push(`<li>Some text is outside every block, so it becomes background that screen readers skip. Pages (pieces of text): ${out.slice(0, 12).join(', ')}${out.length > 12 ? '…' : ''}. That is right for running headers and page numbers; draw a block for anything that should be read.</li>`);
    const tbl = []; state.pages.forEach((pg, i) => pg.regions.forEach(r => { if (r.kind === 'table' && !r.skip && !(r.grid || []).some(row => row.some(c => c.h))) tbl.push(i + 1); }));
    if (tbl.length) notes.push(`<li>A table on page ${[...new Set(tbl)].join(', ')} has no header cells. Mark them in the table editor.</li>`);
    const one = [], empt = []; state.pages.forEach((pg, i) => pg.regions.forEach(r => { if (r.kind !== 'table' || r.skip || !r.grid) return;
      if (r.grid.every(row => row.length < 2)) one.push(i + 1); if (r.grid.some(emptyRow)) empt.push(i + 1); }));
    if (one.length) notes.push(`<li>A table on page ${[...new Set(one)].join(', ')} has only one column. Screen readers announce it as a table; if it is really a list of points, right-click it and make it a bulleted list.</li>`);
    if (empt.length) notes.push(`<li>A table on page ${[...new Set(empt)].join(', ')} has an empty row. It is left out of the tags; you can also delete it in the table editor.</li>`);
  }
  $('#checks').innerHTML = notes.length ? `<p style="margin:0 0 6px;font-weight:600">Before you export</p><ul>${notes.join('')}</ul>` : '<p class="hint">All images have alt text and headings are set.</p>';
  $('#goMissing')?.addEventListener('click', async () => { dlg.close(); const [i, id] = missing[0]; await showPage(i); state.sel = id; render(); $('#dAlt')?.focus(); });
  $('#exStatus').textContent = ''; $('#exDone').hidden = true;
  if (mode === 'pdf') state.doc.getMarkInfo?.().then(mi => { if (mi && mi.Marked && dlg.open && dlg.dataset.mode === 'pdf') $('#checks').insertAdjacentHTML('beforeend', '<p class="hint">This PDF already has tags. They will be replaced by tags made from your blocks.</p>'); }).catch(() => {});
  if (desk && desk.fs) { $('#saveBox').hidden = false; let d = ''; try { d = localStorage.getItem('pdf2word:saveDir') || ''; } catch {} if (!$('#saveDir').value) $('#saveDir').value = d || '~/Downloads'; }
  const N = state.pages.length;
  if (!pn.segs.length) pn.segs = [{start: 1, end: N, style: '1'}];
  $('#pnOn').checked = pn.on; drawPn();
  if (!reopen) dlg.showModal();
}
$('#exCancel').onclick = () => dlg.close();
$('#exportForm').addEventListener('submit', async e => {
  e.preventDefault();
  const btn = $('#doExport'); btn.disabled = true;
  try {
    let only; try { only = exportRange(); } catch (e2) { $('#exStatus').textContent = e2.message; $('#rgCustom').focus(); btn.disabled = false; return; }
    const base = (($('#docTitle').value.trim() || state.title).replace(/[\\/:*?"<>|]+/g, '').slice(0, 110) || 'document') + rangeName(only);
    if (dlg.dataset.mode === 'pdf') {
      const res = await buildTaggedPdf(t => $('#exStatus').textContent = t, only);
      await saveFile(base + ' (tagged).pdf', new Blob([res.bytes], {type: 'application/pdf'}));
      tagReport(res);
    } else {
      const blob = await buildDocx(t => $('#exStatus').textContent = t, only);
      await saveFile(base + '.docx', blob);
    }
  } catch (err) {
    console.error(err);
    $('#exDone').hidden = true;
    $('#exStatus').textContent = err && err.code === 'declined' ? 'Save cancelled. No file was created.' : (dlg.dataset.mode === 'pdf' ? (err && err.message === 'encrypted' ? 'This PDF is password protected or encrypted, so tags cannot be added. Remove the security in Acrobat (File, Properties, Security) and open it here again.' : 'The tagged PDF could not be made: ' + (err && err.message || err)) : 'The Word file could not be made: ' + (err && err.message || err));
  }
  btn.disabled = false;
});

let desk = null;
(async () => {
  try {
    const d = window.claude && claude.use ? await claude.use('desktop') : null;
    if (d && d.Menu && d.app) { desk = d; document.documentElement.classList.add('desk'); logoIcon().then(u => d.app.dock.setIcon(u)).catch(() => d.app.dock.setIcon(drawIcon()).catch(() => {})); recentShow(); }
  } catch {}
})();
function drawIcon(){
  const c = document.createElement('canvas'); c.width = c.height = 256; const x = c.getContext('2d');
  x.fillStyle = '#4fb3e8'; x.fillRect(0, 0, 256, 256);
  x.fillStyle = '#fff'; x.fillRect(58, 34, 140, 188);
  x.fillStyle = '#10223a'; x.fillRect(78, 62, 100, 16);
  x.fillStyle = '#9cc9e6'; [96, 118, 140].forEach(y => x.fillRect(78, y, 100, 9));
  x.fillStyle = '#ff7a1a'; x.beginPath(); x.arc(178, 182, 40, 0, Math.PI * 2); x.fill();
  x.fillStyle = '#10223a'; x.font = '600 44px Outfit, Inter, sans-serif'; x.textAlign = 'center'; x.textBaseline = 'middle'; x.fillText('W', 178, 184);
  return c.toDataURL('image/png');
}
let dl = null;
(async () => { try { if (window.claude && claude.use) dl = await claude.use('downloads'); } catch {} })();
/* Save the Word file, then say plainly that it was made and where it is. In the installed desktop app the tool writes the file
   itself, so it knows the exact folder; in a browser the browser picks the folder and does not tell the page. */
async function saveFile(name, blob){
  const size = blob.size;
  let fell = '';
  if (desk && desk.fs && !$('#saveBox').hidden) {
    try {
      const dir = ($('#saveDir').value.trim() || '~/Downloads').replace(/^"|"$/g, '').replace(/(.)[\\/]+$/, '$1');
      if (!(await desk.fs.exists(dir))) await desk.fs.mkdir(dir, {recursive: true});
      const ext = (name.match(/\.[a-z0-9]+$/i) || [''])[0], sep = /\\/.test(dir) && !/\//.test(dir) ? '\\' : '/', base = name.slice(0, name.length - ext.length);
      let file = dir + sep + name, k = 2;
      while (await desk.fs.exists(file)) file = `${dir}${sep}${base} (${k++})${ext}`;
      await desk.fs.writeFile(file, new Uint8Array(await blob.arrayBuffer()));
      const full = await desk.fs.realpath(file), st = await desk.fs.stat(full);
      if (!st.isFile || st.size !== size) throw new Error('the saved file does not match (' + st.size + ' of ' + size + ' bytes)');
      try { localStorage.setItem('pdf2word:saveDir', dir); } catch {}
      const leaf = full.split(/[\\/]/).pop();
      showDone({name: leaf, size, folder: full.slice(0, full.length - leaf.length).replace(/[\\/]$/, ''), full, renamed: leaf !== name});
      return;
    } catch (err) {
      console.error(err);
      const m = String(err && err.message || err);
      fell = /^EPERM/.test(m) ? 'The app was not allowed to save straight to your folder, so the file went to the normal download instead.'
        : 'Saving straight to the folder did not work (' + m.replace(/^[A-Z]+:\s*/, '') + '), so the file went to the normal download instead.';
    }
  }
  if (dl) await dl.save({filename: name, data: blob});
  else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); }
  showDone({name, size, note: fell});
}
function showDone({name, size, folder, full, renamed, note}){
  const box = $('#exDone'); box.replaceChildren(); box.hidden = false;
  const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text !== undefined) e.textContent = text; box.append(e); return e; };
  const kb = size < 1024 * 1024 ? Math.max(1, Math.round(size / 1024)) + ' KB' : (size / 1048576).toFixed(1) + ' MB';
  const time = new Date().toLocaleTimeString([], {hour: 'numeric', minute: '2-digit'});
  el('div', 'head', '✓ File created');
  el('div', '', `${name} (${kb}), at ${time}.` + (renamed ? ' A file with the same name was already there, so a number was added.' : ''));
  if (folder) {
    el('div', '', 'Location:'); el('div', 'path', folder);
    const row = el('div', 'row');
    const btn = (label, fn) => { const b = document.createElement('button'); b.type = 'button'; b.textContent = label; b.onclick = async () => { try { await fn(); } catch (e) { say('That did not work: ' + (e && e.message || e)); } }; row.append(b); };
    btn('Open the file', () => desk.shell.openPath(full));
    btn('Show in folder', () => desk.shell.showItemInFolder(full));
    btn('Copy location', async () => { await navigator.clipboard.writeText(full); say('Location copied.'); });
  } else {
    el('div', '', 'Location: your downloads folder (usually Downloads). A browser does not tell web pages the exact folder, so check your browser\'s downloads list (Ctrl+J) to open it.' +
      (desk ? '' : ' In the installed desktop app, the tool saves straight to a folder you choose and shows the full path here.'));
  }
  if (note) el('div', 'hint', note);
  $('#exStatus').textContent = '';
  say('File created: ' + name + (folder ? ', in ' + folder : ', in your downloads folder') + '.');
  box.focus();
}

async function cropper(pgIdx){
  const pg = state.pages[pgIdx];
  const page = await state.doc.getPage(pg.n + 1);
  const scale = 2.5;
  const vp = page.getViewport({scale});
  const c = document.createElement('canvas'); c.width = Math.round(vp.width); c.height = Math.round(vp.height);
  const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  await page.render({canvasContext: ctx, viewport: vp}).promise;
  return async r => {
    const o = document.createElement('canvas');
    o.width = Math.max(1, Math.round(r.w * scale)); o.height = Math.max(1, Math.round(r.h * scale));
    const oc = o.getContext('2d');
    if (r.poly) { oc.fillStyle = '#fff'; oc.fillRect(0, 0, o.width, o.height); oc.beginPath(); r.poly.forEach(([px, py], i) => oc[i ? 'lineTo' : 'moveTo']((px - r.x) * scale, (py - r.y) * scale)); oc.closePath(); oc.clip(); }
    oc.drawImage(c, r.x * scale, r.y * scale, o.width, o.height, 0, 0, o.width, o.height);
    const b = await new Promise(res => o.toBlob(res, 'image/png'));
    return new Uint8Array(await b.arrayBuffer());
  };
}

async function buildDocx(say, only = null){
  const D = window.docx;
  const lang = $('#docLang').value, breaks = $('#pageBreaks').checked;
  const title = $('#docTitle').value.trim() || state.title;
  const LF = {bullet: D.LevelFormat.BULLET, decimal: D.LevelFormat.DECIMAL, lowerLetter: D.LevelFormat.LOWER_LETTER, upperLetter: D.LevelFormat.UPPER_LETTER, lowerRoman: D.LevelFormat.LOWER_ROMAN, upperRoman: D.LevelFormat.UPPER_ROMAN};
  const listConfigs = [];
  const children = []; const lastRef = {}, lastLvl = {}; let listNo = 0, imgNo = 0, tblNo = 0, pageBreakNext = false;
  const H = {h1: D.HeadingLevel.HEADING_1, h2: D.HeadingLevel.HEADING_2, h3: D.HeadingLevel.HEADING_3};
  // Word equations: MathML from the formula, turned into Word's own equation format
  // a formula nobody opened in Edit formula still goes to Word as a real equation, from the first guess (Export setting)
  const guessUnchecked = $('#mathGuess') ? $('#mathGuess').checked : true;
  let M2O = null; if (hasMath()) { try { await loadMath(); M2O = (await loadOmml()).mml2omml; } catch (e) { console.error(e); } }
  const omml = (latex, display) => { latex = xmlSafe(latex); try { let x = fixOmml(M2O(mathML(latex, display))).replace(/(<m:t(?:\s[^>]*)?>)([^]*?)(<\/m:t>)/g, (m, a, t, b) => a + t.replace(/&(?![a-z]+;|#\d+;)/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') + b); if (display) x = x.replace(/<m:naryPr>[^]*?<\/m:naryPr>/g, pr => /m:chr m:val="[∑∏∐⋃⋂⨁⨂⨀⋁⋀]"/.test(pr) ? pr.replace('<m:limLoc m:val="subSup"/>', '<m:limLoc m:val="undOvr"/>') : pr); // a sum on its own line has its limits under and over it, as in print
    if (display) x = '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' + x + '</m:oMathPara>'; return D.ImportedXmlComponent.fromXmlString(x).root[0]; } catch (e) { console.error(e); return new D.TextRun(latex); } };
  let blockRun = {}, blockRtl = isRtl($('#docLang').value); // a block in its own language: its runs say so (and right-to-left ones read that way)
  let pendingBm = null, xbm = 5000; // a place that something links to gets a bookmark on its first paragraph
  const para = opts => {
    if (pendingBm && opts.children) { const id = ++xbm; opts = {...opts, children: [new D.BookmarkStart(pendingBm, id), new D.BookmarkEnd(id), ...opts.children]}; pendingBm = null; }
    const p = new D.Paragraph({...(blockRtl ? {bidirectional: true} : {}), ...opts, ...(pageBreakNext ? {pageBreakBefore: true} : {})}); pageBreakNext = false; children.push(p); };
  /* notes: each [^n] in the text becomes a link to its note (and the note links back), or a real Word footnote */
  const noteMode = $('#noteMode').value, flow = docFlow(), findNote = noteTargets(flow), posOf = new Map(flow.map((f, i) => [f.r, i]));
  const footnotes = {}, inFootnote = new Set(), backDone = new Set(), referenced = new Set(); let fnNo = 0, bmId = 1000;
  flow.forEach((f, i) => textsOf(f.r).forEach(t => { for (const m of t.matchAll(REFTOK)) { const L = findNote(m[1], i, m[2]); if (L) referenced.add(L.i + '|' + m[1]); } }));
  const safe = n => String(n).replace(/[^A-Za-z0-9]/g, c => '_' + c.charCodeAt(0));
  const noteAnchor = (li, n) => `Note_${li}_${safe(n)}`, backAnchor = (li, n) => `NoteRef_${li}_${safe(n)}`;
  const xTargets = new Set(); allBlocks().forEach(({r}) => textSlots(r).forEach(sl => { for (const m of sl.get().matchAll(XLINK)) xTargets.add(+m[2]); }));
  const liveIds = new Set(); state.pages.forEach(pg => pg.regions.forEach(r => { if (!r.skip) liveIds.add(r.id); }));
  const TOK = new RegExp(XLINK.source + '|' + REFTOK.source + '|' + ELINK.source + '|(' + URLRE.source + ')', 'g'), autoLinks = $('#autoLinks').checked;
  const rich = (text, pos, base = {}) => { // math written as \( … \) inside the text becomes a small Word equation
    text = xmlSafe(text); if (!M2O || !INMATH.test(text)) return richT(text, pos, base);
    const out = []; let at = 0;
    for (const m of text.matchAll(/\\\((.+?)\\\)/g)) { if (m.index > at) out.push(...richT(text.slice(at, m.index), pos, base)); out.push(omml(m[1], false)); at = m.index + m[0].length; }
    if (at < text.length) out.push(...richT(text.slice(at), pos, base)); return out;
  };
  const richT = (text, pos, base = {}) => {
    base = {...blockRun, ...base};
    const out = []; let at = 0; text = fixAccents(xmlSafe(text));
    for (const m of text.matchAll(TOK)) {
      if (m.index > at) out.push(new D.TextRun({text: text.slice(at, m.index), ...base}));
      at = m.index + m[0].length;
      if (m[5] !== undefined) { out.push(new D.ExternalHyperlink({link: m[6], children: [new D.TextRun({text: m[5], style: 'Hyperlink', ...base})]})); continue; }
      if (m[7] !== undefined) { out.push(autoLinks ? new D.ExternalHyperlink({link: urlHref(m[7]), children: [new D.TextRun({text: m[7], style: 'Hyperlink', ...base})]}) : new D.TextRun({text: m[7], ...base})); continue; }
      if (m[1] !== undefined) { // a cross-reference: link to the bookmark on the place it names
        out.push(liveIds.has(+m[2]) ? new D.InternalHyperlink({anchor: 'Go_r' + m[2], children: [new D.TextRun({text: m[1], style: 'Hyperlink', ...base})]}) : new D.TextRun({text: m[1], ...base}));
        continue;
      }
      m[1] = m[3]; m[2] = m[4];
      const n = m[1], L = pos === undefined ? null : findNote(n, pos, m[2]), note = L && L.notes.find(x => x.n === n);
      if (!note || noteMode === 'plain') { out.push(new D.TextRun({text: n, superScript: true, ...base})); continue; }
      if (noteMode === 'footnotes') {
        footnotes[++fnNo] = {children: [new D.Paragraph({children: rich(note.t)})]}; inFootnote.add(L.i + '|' + n);
        out.push(new D.FootnoteReferenceRun(fnNo)); continue;
      }
      const link = new D.InternalHyperlink({anchor: noteAnchor(L.i, n), children: [new D.TextRun({text: n, superScript: true, style: 'Hyperlink', ...base})]});
      const key = L.i + '|' + n;
      if (!backDone.has(key)) { backDone.add(key); const id = ++bmId; out.push(new D.BookmarkStart(backAnchor(L.i, n), id), link, new D.BookmarkEnd(id)); }
      else out.push(link);
    }
    if (at < text.length || !out.length) out.push(new D.TextRun({text: text.slice(at), ...base}));
    return out;
  };
  // a paragraph cut by a column or page end (marked "carries on") is joined back into the paragraph it continues
  const carried = new Set(), carryText = new Map();
  { let head = null; const join = (a, b) => { a = a.replace(/\s+$/, ''); b = b.replace(/^\s+/, ''); return /[A-Za-z]-$/.test(a) && /^[a-z]/.test(b) ? a.slice(0, -1) + b : a + ' ' + b; };
    state.pages.forEach((pg, i) => { if (only && !only.has(i)) { head = null; return; }
      for (const r of pg.regions) { if (r.skip || r.kind === 'field') continue;
        if (r.kind === 'p' && r.carry && head) { carried.add(r); carryText.set(head, join(carryText.get(head) ?? head.text, r.text || '')); continue; }
        if (r.kind === 'p') { if (!(head && r.hs && r.hs.size < state.body * 0.88)) head = r; } else if (!/^(notes|img|table)$/.test(r.kind)) head = null; } }); } // small print (a footnote) beside the text does not take over
  for (let i = 0; i < state.pages.length; i++) {
    if (only && !only.has(i)) continue;
    say(`Building page ${i + 1} of ${state.pages.length}…`);
    const pg = state.pages[i];
    const live = pg.regions.filter(r => !r.skip && r.kind !== 'field'); // form fields are for the tagged PDF only
    if (breaks && i > 0 && children.length) pageBreakNext = true;
    const lbl = pn.on ? pageLabel(i + 1) : null;
    if (lbl !== null) para({children: [new D.TextRun(`[${lbl}]`)]});
    let crop = null;
    const spk = state.slides && $('#spkNotes').checked && pg.notes && !(pg.hidden && !live.length) ? pg.notes : '';
    for (const r of live) {
      const pos = posOf.get(r);
      pendingBm = xTargets.has(r.id) ? 'Go_r' + r.id : null;
      { const bl = r.lang || lang; blockRtl = isRtl(bl); blockRun = r.lang ? {language: {value: r.lang, ...(isRtl(r.lang) ? {bidirectional: r.lang} : {})}, ...(isRtl(r.lang) ? {rightToLeft: true} : {})} : isRtl(lang) ? {rightToLeft: true} : {}; }
      if (H[r.kind]) para({heading: H[r.kind], children: rich(r.text.replace(/\s*\n\s*/g, ' ').trim(), pos)});
      else if (r.kind === 'p') { if (carried.has(r)) continue; (carryText.get(r) ?? r.text).split(/\n\s*\n|\n/).map(s => s.trim()).filter(Boolean).forEach(t => para({children: rich(t, pos)})); }
      else if (r.kind === 'math') { const lx = r.latex || (M2O && guessUnchecked ? await guessMath(pg, r).catch(() => '') : '');
        if (lx && M2O) para({children: [omml(lx, true)]}); else if ((r.text || '').trim()) para({children: rich(r.text.replace(/\s+/g, ' ').trim(), pos)}); }
      else if (r.kind === 'poem') { // one paragraph per stanza: a line break after each line, tabs for indents (tab stops where the poem's indents are)
        const sts = parsePoem(r.text), deep = Math.max(0, ...sts.flat().map(l => l.lvl));
        const tabStops = Array.from({length: deep}, (_, k) => ({type: D.TabStopType.LEFT, position: Math.round(poemIndent(r, k + 1) * 20)}));
        sts.forEach(st => { const kids = []; st.forEach((l, i) => { if (i) kids.push(new D.TextRun({break: 1})); for (let k = 0; k < l.lvl; k++) kids.push(new D.TextRun({children: [new D.Tab()]})); kids.push(...rich(l.t, pos)); });
          para({style: 'Poem', ...(tabStops.length ? {tabStops} : {}), children: kids}); }); }
      else if (r.kind === 'notes') {
        const L = flow[pos] ? {i: pos} : null;
        notesOf(r).forEach(x => {
          const key = pos + '|' + x.n;
          if (noteMode === 'footnotes' && inFootnote.has(key)) return; // it became a Word footnote
          if (noteMode === 'links' && L) {
            const id = ++bmId, kids = [new D.BookmarkStart(noteAnchor(pos, x.n), id), new D.TextRun(x.n + (/^\d+$/.test(x.n) ? '. ' : ' ')), new D.BookmarkEnd(id), ...rich(x.t)];
            if (referenced.has(key)) kids.push(new D.TextRun(' '), new D.InternalHyperlink({anchor: backAnchor(pos, x.n), children: [new D.TextRun({text: `Back to reference ${x.n}`, style: 'Hyperlink'})]}));
            para({style: 'NoteText', children: kids});
          } else para({style: 'NoteText', children: [new D.TextRun(x.n + (/^\d+$/.test(x.n) ? '. ' : ' ')), ...rich(x.t)]});
        });
      }
      else if (r.kind === 'ul' || r.kind === 'ol') {
        ensureList(r); const cont = r.cont && lastRef[r.kind], ref = cont ? lastRef[r.kind] : 'list' + (++listNo); lastRef[r.kind] = ref;
        if (!cont) listConfigs.push({reference: ref, levels: [0, 1, 2, 3, 4, 5].map(l => { const sty = r.levels[l] || 'bullet';
          return {level: l, format: LF[sty], text: sty === 'bullet' ? BCH[l % 3] : `%${l + 1}.`, alignment: D.AlignmentType.LEFT, start: l === 0 ? (r.start || 1) : 1,
            style: {paragraph: {indent: {left: 720 * (l + 1), hanging: 360}}}}; })});
        let own = cont ? (lastLvl[ref] ?? 0) : 0;
        r.items.filter(it => it.t.trim()).forEach(it => {
          if (it.cont) para({children: rich(it.t.trim(), pos), indent: {left: 720 * (own + 1)}}); // a further paragraph of the item: indented, no number
          else { own = Math.min(5, it.lvl); para({children: rich(it.t.trim(), pos), numbering: {reference: ref, level: own}}); }
        });
        lastLvl[ref] = own;
      } else if (r.kind === 'table') {
        const g = r.grid, top = headRows(g);
        if (r.title) {
          const st = r.titleStyle || 'caption', HL = {h2: D.HeadingLevel.HEADING_2, h3: D.HeadingLevel.HEADING_3, h4: D.HeadingLevel.HEADING_4};
          para({...(HL[st] ? {heading: HL[st]} : st === 'caption' ? {style: 'Caption'} : {}), keepNext: true, children: rich(r.title, pos)});
        } else if (pageBreakNext || pendingBm || children[children.length-1] instanceof D.Table) para({children: []});
        // Screen readers (JAWS, NVDA) read a Word table's headers from a bookmark in its first cell:
        // ColumnTitle = header row(s) at the top, RowTitle = header column on the left, Title = both.
        const rowHeads = g.slice(top).filter(row => row[0].h && row[0].s === 'row').length > (g.length - top) / 2;
        const bm = top && rowHeads ? 'Title' : top ? 'ColumnTitle' : rowHeads ? 'RowTitle' : null;
        tblNo++;
        const tbl = new D.Table({width: {size: 100, type: D.WidthType.PERCENTAGE}, rows: g.map((row, ri) => new D.TableRow({...(ri < top ? {tableHeader: true} : {}), cantSplit: true,
          children: row.map((c, ci) => {
            const runs = rich(c.t, pos, {bold: c.h});
            return new D.TableCell({...(c.h ? {shading: {fill: c.s === 'row' ? 'ECE3F7' : 'DCE6F2', type: D.ShadingType.CLEAR, color: 'auto'}} : {}),
              children: [new D.Paragraph({children: ri === 0 && ci === 0 && bm ? [new D.BookmarkStart(bm + '_' + tblNo, 100 + tblNo), ...runs, new D.BookmarkEnd(100 + tblNo)] : runs})]});
          })}))});
        // Word's own table settings: Table Style Options (Header Row, First Column, no banding) and the table's Alt Text.
        const look = {'w:firstRow': top ? '1' : '0', 'w:lastRow': '0', 'w:firstColumn': rowHeads ? '1' : '0', 'w:lastColumn': '0', 'w:noHBand': '1', 'w:noVBand': '1'};
        look['w:val'] = ((top ? 0x20 : 0) | (rowHeads ? 0x80 : 0) | 0x600).toString(16).toUpperCase().padStart(4, '0');
        const tp = tbl.root.find(x => x && x.rootKey === 'w:tblPr');
        if (tp) {
          tp.root.push(new D.ImportedXmlComponent('w:tblLook', look));
          if (r.title) tp.root.push(new D.ImportedXmlComponent('w:tblCaption', {'w:val': r.title}));
          if (r.desc) tp.root.push(new D.ImportedXmlComponent('w:tblDescription', {'w:val': r.desc}));
        }
        children.push(tbl);

      } else if (r.kind === 'img') {
        crop = crop || await cropper(i);
        const data = await crop(r);
        let w = r.w * 96 / 72, h = r.h * 96 / 72; const max = 624;
        if (w > max) { h = h * max / w; w = max; }
        imgNo++;
        const run = new D.ImageRun({data, transformation: {width: Math.round(w), height: Math.round(h)},
          altText: {name: (r.deco ? 'Decorative image ' : 'Image ') + imgNo, title: '', description: r.deco ? '' : (r.alt || '').trim()}});
        const findK = (o, k) => { if (!o) return null; if (o.rootKey === k) return o; for (const c of (Array.isArray(o.root) ? o.root : [])) { const f = findK(c, k); if (f) return f; } return null; };
        const dp = findK(run, 'wp:docPr');
        const idAttr = dp?.root?.[0]?.root?.id; if (idAttr) idAttr.value = imgNo; // every picture needs its own id, or Word may repair the file and drop pictures
        if (r.deco) { // Word's own "Mark as decorative" setting, so screen readers skip the picture
          if (dp) { const lst = new D.ImportedXmlComponent('a:extLst', {'xmlns:a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}), ext = new D.ImportedXmlComponent('a:ext', {uri: '{C183D7F6-B498-43B3-948B-1728B52AA6E4}'});
            ext.push(new D.ImportedXmlComponent('adec:decorative', {'xmlns:adec': 'http://schemas.microsoft.com/office/drawing/2017/decorative', val: '1'})); lst.push(ext); dp.root.push(lst); }
        }
        para({children: [run]});
      }
    }
    if (spk) spk.split('\n').forEach((t, k) => para({children: k ? [new D.TextRun(t)] : [new D.TextRun({text: 'Speaker notes: ', bold: true}), new D.TextRun(t)]}));
  }
  if (!children.length || children[children.length-1] instanceof D.Table) children.push(new D.Paragraph(''));
  say('Packing the Word file…');
  const doc = new D.Document({
    title, creator: '', description: 'Converted from ' + state.name,
    styles: {default: {document: {run: {font: 'Calibri', size: 22, language: {value: lang}}},
      heading1: {run: {font: 'Calibri', size: 36, bold: true, color: '1F3864', language: {value: lang}}, paragraph: {spacing: {before: 240, after: 120}}},
      heading2: {run: {font: 'Calibri', size: 30, bold: true, color: '1F3864', language: {value: lang}}, paragraph: {spacing: {before: 240, after: 100}}},
      heading3: {run: {font: 'Calibri', size: 26, bold: true, color: '1F3864', language: {value: lang}}, paragraph: {spacing: {before: 200, after: 80}}}},
      paragraphStyles: [{id: 'Poem', name: 'Poem', basedOn: 'Normal', next: 'Normal', quickFormat: true, paragraph: {spacing: {before: 0, after: 240, line: 264}}},
        {id: 'Caption', name: 'Caption', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: {bold: true, size: 22, color: '1F3864', language: {value: lang}}, paragraph: {spacing: {before: 160, after: 80}, keepNext: true}},
        {id: 'Normal', name: 'Normal', run: {font: 'Calibri', size: 22, language: {value: lang}}, paragraph: {spacing: {after: 160, line: 276}}},
        {id: 'NoteText', name: 'Note Text', basedOn: 'Normal', next: 'NoteText', quickFormat: true, run: {size: 20, language: {value: lang}}, paragraph: {spacing: {after: 100}}}],
      characterStyles: [{id: 'Hyperlink', name: 'Hyperlink', basedOn: 'DefaultParagraphFont', run: {color: '0563C1', underline: {type: D.UnderlineType.SINGLE}}}]},
    ...(fnNo ? {footnotes} : {}),
    numbering: {config: [...listConfigs,
      {reference: 'bul', levels: [{level: 0, format: D.LevelFormat.BULLET, text: '•', alignment: D.AlignmentType.LEFT, style: {paragraph: {indent: {left: 720, hanging: 360}}}}]},
      {reference: 'num', levels: [{level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.LEFT, style: {paragraph: {indent: {left: 720, hanging: 360}}}}]}]},
    sections: [{children}],
  });
  return D.Packer.toBlob(doc);
}

/* ---------- tagged PDF ----------
   Keeps the original PDF exactly as it looks and adds real tags from the blocks: their order, kinds, alt text, tables and lists.
   Every piece of page content is either tagged (inside a block) or marked as an artifact (outside every block, or a left-out block). */
const LISTNUM = {bullet: 'Disc', decimal: 'Decimal', lowerLetter: 'LowerAlpha', upperLetter: 'UpperAlpha', lowerRoman: 'LowerRoman', upperRoman: 'UpperRoman'};
const emptyRow = row => !!row && row.every(c => !String(c.t || '').replace(/\[\^[^\]]*\]/g, '').trim());
function regionLines(pg, r){ // the region's text as lines, each with the PDF text pieces on it
  const its = pg.items.filter(it => inShape(center(it), r)).slice().sort((a, b) => a.base - b.base);
  const rows = [];
  for (const it of its) { const w = rows[rows.length - 1]; if (w && Math.abs(it.base - w.base) < Math.max(2, Math.min(it.size, w.size) * 0.45)) w.items.push(it); else rows.push({base: it.base, size: it.size, items: [it]}); }
  return rows.map(w => { w.items.sort((a, b) => a.x - b.x); const top = Math.min(...w.items.map(i => i.y)), bottom = Math.max(...w.items.map(i => i.y + i.h));
    return {items: w.items, top, bottom, x: w.items[0].x, size: w.size, text: w.items.map(i => i.str).join(' ').replace(/\s+/g, ' ').trim()}; });
}
const lineAt = (lines, pt) => { let best = -1, bd = 1e9; lines.forEach((l, i) => { const d = pt[1] < l.top ? l.top - pt[1] : pt[1] > l.bottom ? pt[1] - l.bottom : 0; if (d < bd) { bd = d; best = i; } }); return best; };
function paraGroups(lines, notes){ // which paragraph each line belongs to: a new one after extra space, or (for notes) at each note number
  const grp = []; let g = 0;
  lines.forEach((l, i) => { const p = lines[i - 1];
    if (p && (notes ? /^\s*\d{1,3}[.)]?\s/.test(l.text) : (l.top - p.bottom) > Math.max(l.size, p.size) * 0.65)) g++;
    grp.push(g); });
  return grp;
}
function tagModel(pg, pi){
  // per block: what its tags look like, and a function that says which tag a point on the page belongs to
  const models = new Map();
  for (const r of pg.regions) {
    const K = 'r' + r.id, m = {r};
    if (r.skip || (r.kind === 'img' && r.deco) || r.kind === 'field') m.at = () => null; // a field's printed box is background: the field itself gets the Form tag
    else if (r.kind === 'img') m.at = () => K;
    else if (/^h\d$/.test(r.kind)) m.at = () => K;
    else if (r.kind === 'poem') { // one P per stanza; margin line numbers are background
      const P = poemRows(pg, r), L = P ? P.lines : [];
      m.paras = P ? P.stanzas : 1;
      m.at = pt => { if (P && P.dropped.some(d => pt[0] >= d.x - 1 && pt[0] <= d.x + d.w + 1 && pt[1] >= d.y - 1 && pt[1] <= d.y + d.h + 1)) return null;
        if (!L.length) return K + ':p0'; let best = L[0], bd = Infinity; for (const l of L) { const d = pt[1] < l.y ? l.y - pt[1] : pt[1] > l.y + l.h ? pt[1] - l.y - l.h : 0; if (d < bd) { bd = d; best = l; } } return K + ':p' + best.st; };
    } else if (r.kind === 'p' || r.kind === 'notes') {
      const lines = regionLines(pg, r), grp = r.kind === 'notes' ? paraGroups(lines, true) : lines.map(() => 0); m.paras = lines.length ? grp[grp.length - 1] + 1 : 1; // a paragraph block is one P
      m.at = pt => { const i = lineAt(lines, pt); return K + ':p' + (i < 0 ? 0 : grp[i]); };
    } else if (r.kind === 'table') {
      const lay = r.layout || {xs: [], ys: [], titleY: null}, top = lay.titleY ?? r.y;
      const yb = [top, ...lay.ys.filter(y => y > top + 2 && y < r.y + r.h - 2).sort((a, b) => a - b), r.y + r.h];
      const xb = [r.x, ...lay.xs.filter(x => x > r.x + 2 && x < r.x + r.w - 2).sort((a, b) => a - b), r.x + r.w];
      m.hasCap = lay.titleY != null && lay.titleY > r.y + 1;
      m.at = pt => { if (pt[1] < top) return m.hasCap ? K + ':cap' : K + ':c0_0';
        let i = yb.findIndex((y, k) => k < yb.length - 1 && pt[1] >= y && pt[1] < yb[k + 1]); if (i < 0) i = pt[1] < top ? 0 : yb.length - 2;
        let j = xb.findIndex((x, k) => k < xb.length - 1 && pt[0] >= x && pt[0] < xb[k + 1]); if (j < 0) j = pt[0] < r.x ? 0 : xb.length - 2;
        i = Math.min(i, (r.grid?.length || 1) - 1); j = Math.min(j, (r.grid?.[i]?.length || 1) - 1);
        if (r.grid && emptyRow(r.grid[i])) return null; // an empty row (only spaces) is left out of the table
        return `${K}:c${i}_${j}`; };
    } else if (r.kind === 'ul' || r.kind === 'ol') {
      ensureList(r);
      const lines = regionLines(pg, r), li = []; let cur = -1;
      const bareN = lines.filter(l => BARE.test(l.text) && !(MK.test(l.text) && l.text.match(MK)[0].trim())).length >= 2;
      lines.forEach(l => {
        const mm = l.text.match(MK), marked = mm && mm[0].trim() ? mm[0] : bareN && BARE.test(l.text) ? l.text.match(BARE)[1] : null;
        if (marked) { cur++;
          // the number or bullet gets its own Lbl tag when it is a separate piece of text in the PDF
          let acc = '', right = null; for (const it of l.items) { acc += it.str; if (acc.replace(/\s/g, '') === marked.replace(/\s/g, '')) { right = it.x + it.w; break; } if (acc.replace(/\s/g, '').length >= marked.replace(/\s/g, '').length) break; }
          li.push({x: l.x, lblRight: right, lines: [l]}); l.li = cur;
        } else { if (cur >= 0) li[cur].lines.push(l); l.li = cur; }
      });
      m.li = li; m.lead = lines.some(l => l.li < 0);
      m.at = pt => { const i = lineAt(lines, pt); if (i < 0) return K + ':lead'; const l = lines[i];
        if (l.li < 0) return K + ':lead'; const it = li[l.li]; return `${K}:i${l.li}:` + (it.lblRight !== null && it.lines[0] === l && pt[0] < it.lblRight + 0.5 ? 'l' : 'b'); };
      // levels: from the list editor when its items match what is on the page, otherwise from how far each marker is indented
      const own = r.items.filter(x => !x.cont);
      if (own.length === li.length) li.forEach((x, k) => x.lvl = own[k].lvl);
      else { const xs = clusterPos(li.map(x => x.x), 6); li.forEach(x => { const k = xs.findIndex(v => Math.abs(v - x.x) < 6); x.lvl = Math.max(0, Math.min(5, k)); }); }
    } else m.at = () => K;
    // math found inside the text: its glyphs get their own Formula tag inside the paragraph or list item
    if (IMATHKINDS.test(r.kind) && r.imath && r.imath.some(b => b.rects)) {
      const base = m.at, fs = []; r.imath.forEach((b, j) => { if (!b.rects || !b.rects.length) return; const q = b.rects[0], pk = base([q.x + q.w / 2, q.y + q.h / 2]); if (pk) fs.push({key: pk + ':f' + j, parent: pk, j, b}); });
      m.fk = fs;
      m.at = pt => { for (const f of fs) if (f.b.rects.some(q => pt[0] >= q.x - 0.3 && pt[0] <= q.x + q.w + 0.3 && pt[1] >= q.y - 0.5 && pt[1] <= q.y + q.h + 0.5)) return f.key; return base(pt); };
    }
    models.set(r.id, m);
  }
  const live = pg.regions.slice().sort((a, b) => area(a.poly ? polyBox(a.poly) : a) - area(b.poly ? polyBox(b.poly) : b));
  const textKinds = /^(h\d|p|notes|poem|ul|ol|table)$/;
  let untagged = 0;
  const classify = (pt, kind) => {
    let r = live.find(x => inShape(pt, x));
    // a picture is one whole figure: text and drawing inside it belong to the picture, even where a smaller block overlaps it
    const pic = live.find(x => x.kind === 'img' && !x.skip && !x.deco && x !== r && inShape(pt, x));
    if (r && pic && r.kind !== 'img') { const b = r.poly ? polyBox(r.poly) : r, pb = pic.poly ? polyBox(pic.poly) : pic; if (overlapArea(b, pb) > area(b) * 0.6) r = pic; }
    if (!r && (kind === 'text' || kind === 'annot')) r = live.find(x => !x.poly && pt[0] >= x.x - 2 && pt[0] <= x.x + x.w + 2 && pt[1] >= x.y - 2 && pt[1] <= x.y + x.h + 2);
    if (!r) { if (kind === 'text') untagged++; return null; }
    const m = models.get(r.id);
    if (r.kind !== 'img') { const pic = live.find(x => x.kind === 'img' && !x.skip && !x.deco && inShape(pt, x)); if (pic && (kind === 'path' || kind === 'image' || kind === 'form')) return models.get(pic.id).at(pt); }
    if (textKinds.test(r.kind) && (kind === 'path' || kind === 'image')) return null; // lines, boxes and shading around text are decoration
    return m.at(pt);
  };
  return {models, classify, untagged: () => pg.items.filter(it => !pg.regions.some(r => inShape(center(it), r))).length};
}

async function buildTaggedPdf(say, only = null){
  if (!window.TagPDF) throw new Error('the tagged PDF part of the tool did not load.');
  const lang = $('#docLang').value, title = $('#docTitle').value.trim() || state.title;
  say('Reading the original PDF…');
  if (hasMath()) { try { await loadMath(); } catch {} }
  if (state.pages.some(pg => pg.regions.some(r => r.kind === 'math' && r.latex && !r.say))) { try { await loadMath(); state.pages.forEach(pg => pg.regions.forEach(r => { if (r.kind === 'math' && r.latex && !r.say) { r.say = mathSpeech(r.latex); if (!r.ownWords) r.alt = r.say; } })); } catch {} }
  const bytes = await state.doc.getData();
  const tagOfKey = new Map(), tree = [], outlines = [], pages = [];
  const tagged = (tag, key, extra = {}) => { if (key) tagOfKey.set(key, tag); return {tag, key, ...extra}; };
  const lastLangCheck = []; // [first tree entry of a block, block]: a block in its own language gets Lang on its elements
  const lastList = {}; // per list kind: where a "Continued from previous list" list carries on
  const forms = []; // per page: the form fields set up in the tool
  for (let pi = 0; pi < state.pages.length; pi++) {
    if (only && !only.has(pi)) { pages.push(null); continue; }
    say(`Tagging page ${pi + 1} of ${state.pages.length}…`);
    const pg = state.pages[pi], page = await state.doc.getPage(pg.n + 1), vpT = page.getViewport({scale: 1}).transform;
    pg.regions.forEach(r => { if (IMATHKINDS.test(r.kind) && (r.imath || imTexts(r).some(t => INMATH.test(t)))) syncInlineMath(pg, r); });
    const {models, classify, untagged} = tagModel(pg, pi);
    // OCR'd page: invisible words and figure pieces are added to the page by the tagger
    const inMathBlk = it => pg.regions.some(r => r.kind === 'math' && !r.skip && inShape(center(it), r));
    const ocr = pg.ocrd ? {words: pg.items.filter(it => it.ocr && !inMathBlk(it)).map((it, k, a) => ({t: it.str, x0: it.x, y0: it.base, x1: it.x + it.w, y1: it.base, size: it.size, sp: !!a[k + 1] && a[k + 1].ocr.ln === it.ocr.ln})),
      figs: pg.regions.filter(r => (r.kind === 'img' && !r.deco || r.kind === 'math') && !r.skip).map(r => ({key: 'r' + r.id, ...(r.poly ? polyBox(r.poly) : {x: r.x, y: r.y, w: r.w, h: r.h})}))} : null;
    pages.push({vpT, area: pg.w * pg.h, classify, untagged, ocr, inline: [...models.values()].some(m => m.fk && m.fk.length)});
    const iv = (x, y) => { const [a, b, c, d, e, f] = vpT, det = a * d - b * c; return [(d * (x - e) - c * (y - f)) / det, (-b * (x - e) + a * (y - f)) / det]; };
    forms[pi] = pg.regions.filter(r => isField(r) && !r.skip).map(r => { const p1 = iv(r.x, r.y + r.h), p2 = iv(r.x + r.w, r.y);
      return {id: r.id, ...r.f, opts: (r.f.opts || []).map(o => ({...o})), name: (r.f.name || '').trim(), rect: [Math.min(p1[0], p2[0]), Math.min(p1[1], p2[1]), Math.max(p1[0], p2[0]), Math.max(p1[1], p2[1])]}; });
    for (const r of pg.regions) {
      if (r.skip || (r.kind === 'img' && r.deco)) continue;
      const K = 'r' + r.id, m = models.get(r.id), t0 = tree.length;
      if (isField(r)) { if (!r.f.remove) tree.push({tag: 'Form', field: r.id, pi, alt: (r.f.tu || '').trim() ? undefined : (fieldLabelOf(pg, r) || r.f.name)}); continue; }
      lastLangCheck.push([t0, r]);
      if (/^h\d$/.test(r.kind)) {
        tree.push(tagged(r.kind.toUpperCase(), K, {pi}));
        const t = plainText(r.text).replace(/\s+/g, ' ').trim(); if (t) outlines.push({title: t, pi, x: r.x, y: r.y, level: +r.kind[1]});
      } else if (r.kind === 'math') { // a formula: its spoken form is the alt text screen readers use
        const b = r.poly ? polyBox(r.poly) : r, p1 = iv(b.x, b.y + b.h), p2 = iv(b.x + b.w, b.y);
        tree.push(tagged('Formula', K, {pi, alt: mathAlt(r) || plainText(r.text || '').replace(/\s+/g, ' ').trim() || 'Formula', attrs: [{O: 'Layout', BBox: [Math.min(p1[0], p2[0]), Math.min(p1[1], p2[1]), Math.max(p1[0], p2[0]), Math.max(p1[1], p2[1])], Placement: 'Block'}]}));
      } else if (r.kind === 'img') {
        const b = r.poly ? polyBox(r.poly) : r, p1 = iv(b.x, b.y + b.h), p2 = iv(b.x + b.w, b.y);
        tree.push(tagged('Figure', K, {pi, alt: (r.alt || '').trim() || undefined, attrs: [{O: 'Layout', BBox: [Math.min(p1[0], p2[0]), Math.min(p1[1], p2[1]), Math.max(p1[0], p2[0]), Math.max(p1[1], p2[1])], Placement: 'Block'}]}));
      } else if (r.kind === 'p' || r.kind === 'notes' || r.kind === 'poem') {
        for (let k = 0; k < m.paras; k++) tree.push(tagged('P', `${K}:p${k}`, {pi}));
      } else if (r.kind === 'table') {
        const g = r.grid || [[{t: '', h: false}]], top = headRows(g), st = r.titleStyle || 'caption';
        const kids = [];
        if (m.hasCap) { if (/^h\d$/.test(st)) { tree.push(tagged(st.toUpperCase(), K + ':cap', {pi})); if (r.title) outlines.push({title: plainText(r.title), pi, x: r.x, y: r.y, level: +st[1]}); } else if (st === 'caption') kids.push(tagged('Caption', K + ':cap', {pi})); else tree.push(tagged('P', K + ':cap', {pi})); }
        const rows = g.map((row, i) => emptyRow(row) ? null : ({tag: 'TR', pi, keepEmpty: true, children: row.map((c, j) => tagged(c.h ? 'TH' : 'TD', `${K}:c${i}_${j}`, {pi, keepEmpty: true, ...(c.h ? {attrs: [{O: 'Table', Scope: c.s === 'row' ? 'Row' : 'Column'}]} : {})}))}));
        if (top && top < g.length) kids.push({tag: 'THead', pi, children: rows.slice(0, top).filter(Boolean)}, {tag: 'TBody', pi, children: rows.slice(top).filter(Boolean)}); else kids.push(...rows.filter(Boolean));
        tree.push({tag: 'Table', pi, keepEmpty: true, children: kids, ...(r.desc ? {attrs: [{O: 'Table', Summary: r.desc}]} : {})});
      } else if (r.kind === 'ul' || r.kind === 'ol') {
        const levels = r.levels || defLevels(r.kind);
        const mkL = lvl => ({tag: 'L', pi, children: [], attrs: [{O: 'List', ListNumbering: LISTNUM[levels[lvl]] || 'None'}]});
        const prev = r.cont && lastList[r.kind];
        let st = prev ? prev.stack : [{L: mkL(0), lvl: 0}];
        if (m.lead) { const k = K + ':lead'; const lastLI = prev && prev.lastBody;
          if (lastLI) lastLI.children.push(tagged('P', k, {pi})); else tree.push(tagged('P', k, {pi})); }
        if (!prev) tree.push(st[0].L);
        let lastBody = prev ? prev.lastBody : null;
        m.li.forEach((x, k) => {
          while (st.length > 1 && st[st.length - 1].lvl > x.lvl) st.pop();
          if (x.lvl > st[st.length - 1].lvl && lastBody) { const L = mkL(Math.min(5, x.lvl)); lastBody.children.push(L); st.push({L, lvl: x.lvl}); }
          const body = tagged('LBody', `${K}:i${k}:b`, {pi, children: []});
          st[st.length - 1].L.children.push({tag: 'LI', pi, children: [...(x.lblRight !== null ? [tagged('Lbl', `${K}:i${k}:l`, {pi})] : []), body]});
          lastBody = body;
        });
        lastList[r.kind] = {stack: st, lastBody};
      } else tree.push(tagged('P', K, {pi}));
      if (m && m.fk && m.fk.length) { // math inside the text: a Formula inside the P (or list item body) it sits in
        const byParent = new Map(); m.fk.forEach(f => { if (!byParent.has(f.parent)) byParent.set(f.parent, []); byParent.get(f.parent).push(f); });
        const walk = spec => { if (!spec) return; if (spec.key && byParent.has(spec.key)) { spec.ordered = true; spec.children = spec.children || [];
            for (const f of byParent.get(spec.key)) { const qs = f.b.rects, x0 = Math.min(...qs.map(q => q.x)), y0 = Math.min(...qs.map(q => q.y)), x1 = Math.max(...qs.map(q => q.x + q.w)), y1 = Math.max(...qs.map(q => q.y + q.h));
              const p1 = iv(x0, y1), p2 = iv(x1, y0);
              spec.children.push(tagged('Formula', f.key, {pi, alt: (window.MathLive && mathSpeech(f.b.latex)) || f.b.latex, attrs: [{O: 'Layout', BBox: [Math.min(p1[0], p2[0]), Math.min(p1[1], p2[1]), Math.max(p1[0], p2[0]), Math.max(p1[1], p2[1])], Placement: 'Inline'}]})); }
            byParent.delete(spec.key); }
          (spec.children || []).forEach(walk); };
        for (let t = t0; t < tree.length; t++) walk(tree[t]);
        if (r.cont && lastList[r.kind]) lastList[r.kind].stack.forEach(x => walk(x.L));
      }
    }
  }
  lastLangCheck.forEach(([t0, r], k) => { if (!r.lang || r.lang === lang) return; const t1 = k + 1 < lastLangCheck.length ? lastLangCheck[k + 1][0] : tree.length; for (let t = t0; t < t1; t++) tree[t].lang = r.lang; });
  say('Writing the tagged PDF…');
  const usedFonts = [];
  // text mappings for fonts that have none, from what the reader saw on each page
  const toUnicode = {};
  for (let i = 0; i < state.pages.length; i++) { const d = await mathData(i).catch(() => null); if (d && d.umap) for (const [f, m] of Object.entries(d.umap)) Object.assign(toUnicode[f] ||= {}, m); }
  const res = await TagPDF.build(new Uint8Array(bytes), {pages, tree, lang, title, toUnicode, outlines: $('#pdfMarks').checked ? outlines : [], only, forms,
    getFont: $('#pdfFonts').checked ? async (name, o) => { const f = await findFont(name, o.flags); if (f) usedFonts.push(name + ' (from ' + f.from.split(/[\\/]/).pop() + ')'); return f ? f.bytes : null; } : null,
    tagOf: key => tagOfKey.get(key) || 'P'});
  res.fontsUsed = usedFonts;
  return res;
}

function tagReport(res){
  const box = $('#tagReport'), st = res.stats, li = [];
  li.push(`${st.pages} page${st.pages > 1 ? 's' : ''} tagged: ${st.mcids} tagged pieces of content, ${st.artifacts} marked as background.`);
  if (res.fontsUsed && res.fontsUsed.length) li.push(`Fonts embedded: ${res.fontsUsed.map(esc).join(', ')}.`);
  if (res.fontsMissing.length) li.push(`<strong>Fonts still not embedded:</strong> ${res.fontsMissing.map(esc).join(', ')}. PDF/UA needs every font inside the file. ${desk && desk.fs ? 'They were not found in this computer\'s font folders. ' : ''}Add their .ttf files with "Add font files…" and export again. The tags are fine either way.`);
  if (st.untaggedText) li.push(`${st.untaggedText} piece${st.untaggedText > 1 ? 's' : ''} of text outside every block became background.`);
  res.warnings.forEach(w => li.push(esc(w)));
  li.push('Check it with Acrobat\'s Accessibility Checker or PAC 2024. Acrobat\'s Reading Order and Tags panels show the new tags.');
  box.innerHTML = `<p style="margin:0;font-weight:600">Tagging report</p><ul>${li.map(x => `<li>${x}</li>`).join('')}</ul>`;
  box.hidden = false;
}


/* ---------- fonts to embed in a tagged PDF ----------
   A PDF that only names its fonts fails PDF/UA. The installed desktop app looks for the same font in the computer's font folders;
   anywhere, font files can be added by hand. Only TrueType fonts whose licence allows embedding are used. */
const FONTPREFIX = {timesnewroman: ['times'], arial: ['arial'], lucidasans: ['lsans'], lucidasansunicode: ['l_10646'], couriernew: ['cour'], calibri: ['calibri'],
  cambria: ['cambria'], verdana: ['verdana'], tahoma: ['tahoma'], georgia: ['georgia'], segoeui: ['segoeui'], trebuchetms: ['trebuc'], garamond: ['gara'],
  microsoftsansserif: ['micross'], centurygothic: ['gothic'], bookantiqua: ['bkant', 'antqua'], palatinolinotype: ['pala'], comicsansms: ['comic'],
  arialnarrow: ['arialn'], arialblack: ['ariblk'], franklingothicmedium: ['framd'], franklingothicbook: ['frabk'], candara: ['candara'], constantia: ['constan'],
  corbel: ['corbel'], consolas: ['consola'], symbol: ['symbol'], wingdings: ['wingding'], gillsansmt: ['gil'], gillsans: ['gil'], bookmanoldstyle: ['bookos'],
  centuryschoolbook: ['schlbk'], century: ['century'], lucidaconsole: ['lucon'], impact: ['impact'], aptos: ['aptos'], helvetica: ['arial'], timesroman: ['times'], times: ['times'], courier: ['cour']};
const famKey = n => n.toLowerCase().replace(/[^a-z0-9]/g, '').replace(/(psmt|mt|ps)$/, '');
function wantedFont(name, flags){
  let n = name.replace(/^[A-Z]{6}\+/, ''), fam = n, sty = '';
  const m = n.match(/^(.*?)[,-](.*)$/); if (m) { fam = m[1]; sty = m[2]; }
  else { const m2 = n.match(/^(.*?)(BoldItalic|BoldOblique|Bold|Italic|Oblique)(MT|PS)?$/); if (m2 && m2[1]) { fam = m2[1]; sty = m2[2]; } }
  return {fam: famKey(fam), bold: /bold|demi|black|heavy|semibold/i.test(sty) || !!(flags & 262144), italic: /italic|oblique/i.test(sty) || (!!(flags & 64) && !sty), ps: famKey(n)};
}
function ttfInfo(u8){ // names, style and licence of a TrueType font; null when it is not one this tool can embed
  if (u8.length < 12) return null;
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength), ver = dv.getUint32(0);
  if (ver !== 0x00010000 && ver !== 0x74727565) return null; // OpenType CFF (OTTO) and collections (ttcf) are not embeddable here
  const nt = dv.getUint16(4), tables = {};
  for (let i = 0; i < nt; i++) { const o = 12 + i * 16; if (o + 16 > u8.length) return null; tables[String.fromCharCode(u8[o], u8[o + 1], u8[o + 2], u8[o + 3])] = {off: dv.getUint32(o + 8), len: dv.getUint32(o + 12)}; }
  if (!tables.name || !tables.glyf) return null;
  const names = {}, nm = tables.name.off, cnt = dv.getUint16(nm + 2), so = nm + dv.getUint16(nm + 4);
  for (let i = 0; i < cnt; i++) { const r = nm + 6 + i * 12, pid = dv.getUint16(r), lid = dv.getUint16(r + 4), id = dv.getUint16(r + 6), len = dv.getUint16(r + 8), off = dv.getUint16(r + 10);
    if (![1, 2, 4, 6, 16, 17].includes(id)) continue; const b = u8.subarray(so + off, so + off + len);
    let t = ''; if (pid === 3 || pid === 0) { for (let k = 0; k + 1 < b.length; k += 2) t += String.fromCharCode((b[k] << 8) | b[k + 1]); if (pid === 3 && lid !== 0x409 && names[id]) continue; }
    else if (pid === 1) { if (names[id]) continue; t = String.fromCharCode(...b); } else continue;
    names[id] = t; }
  const fsType = tables['OS/2'] ? dv.getUint16(tables['OS/2'].off + 8) : 0;
  const sub = names[17] || names[2] || '', fam = names[16] || names[1] || '';
  return {fam: famKey(fam), fam1: famKey(names[1] || ''), ps: famKey(names[6] || ''), bold: /bold|demi|black|heavy|semibold/i.test(sub), italic: /italic|oblique/i.test(sub),
    restricted: (fsType & 0x000f) === 2, label: (names[4] || fam + ' ' + sub).trim()};
}
const fontPool = []; // fonts found or added: {info, bytes, from}
if (/[?&]debug/.test(location.search)) { window.__fontPool = fontPool; window.__ttfInfo = ttfInfo; window.__guess = (pg, r) => guessLatex(pg, r); } // for testing only
const fontDirsRead = new Set(), fontFileSeen = new Set();
function poolMatch(w){
  const ok = fontPool.filter(f => !f.info.restricted);
  return ok.find(f => f.info.ps && f.info.ps === w.ps) ||
    ok.find(f => (f.info.fam === w.fam || f.info.fam1 === w.fam) && f.info.bold === w.bold && f.info.italic === w.italic) ||
    (FAMALIAS[w.fam] ? poolMatch({...w, fam: FAMALIAS[w.fam], ps: ''}) : null);
}
// the PDF standard fonts are shown with these Windows fonts, which have the same letter widths
const FAMALIAS = {helvetica: 'arial', timesroman: 'timesnewroman', times: 'timesnewroman', courier: 'couriernew'};
async function fontDirs(){
  if (!(desk && desk.fs)) return [];
  let pf = ''; try { pf = await desk.os.platform(); } catch {}
  return pf === 'win32' ? ['C:/Windows/Fonts', '~/AppData/Local/Microsoft/Windows/Fonts']
    : pf === 'darwin' ? ['~/Library/Fonts', '/Library/Fonts', '/System/Library/Fonts/Supplemental', '/Applications/Microsoft Word.app/Contents/Resources/DFonts']
    : ['~/.fonts', '~/.local/share/fonts', '/usr/share/fonts/truetype'];
}
const dirList = new Map();
async function findFont(name, flags){
  const w = wantedFont(name, flags);
  let hit = poolMatch(w); if (hit) return hit;
  if (!(desk && desk.fs)) return null;
  const prefixes = (FONTPREFIX[w.fam] || [w.fam.slice(0, 5)]).map(p => p.toLowerCase());
  for (const dir of await fontDirs()) {
    let list = dirList.get(dir);
    if (!list) { try { list = (await desk.fs.readdir(dir)).filter(e => e.isFile && /\.(ttf|otf)$/i.test(e.name)).map(e => e.name); } catch { list = []; } dirList.set(dir, list); }
    for (const f of list) {
      if (!prefixes.some(p => f.toLowerCase().startsWith(p))) continue;
      const path = dir + '/' + f; if (fontFileSeen.has(path)) continue; fontFileSeen.add(path);
      try { const bytes = await desk.fs.readFile(path), info = ttfInfo(bytes); if (info) fontPool.push({info, bytes, from: path}); } catch {}
    }
    hit = poolMatch(w); if (hit) return hit;
  }
  return null;
}
$('#pdfFontPick').onclick = () => $('#pdfFontFiles').click();
$('#pdfFontFiles').addEventListener('change', async e => {
  const added = [], bad = [];
  for (const f of e.target.files) { const bytes = new Uint8Array(await f.arrayBuffer()), info = ttfInfo(bytes);
    if (!info) bad.push(f.name); else if (info.restricted) bad.push(f.name + ' (its licence does not allow embedding)'); else { fontPool.push({info, bytes, from: f.name}); added.push(info.label); } }
  e.target.value = '';
  $('#pdfFontHint').textContent = (added.length ? 'Added: ' + added.join(', ') + '. ' : '') + (bad.length ? 'Not usable: ' + bad.join(', ') + ' (only TrueType .ttf files can be embedded).' : '');
});
function fontHint(){
  if ($('#pdfFontHint').textContent.startsWith('Added')) return;
  $('#pdfFontHint').textContent = desk && desk.fs ? 'The app looks for missing fonts in your computer\'s font folders. Add .ttf files here only if one is not found.'
    : 'A browser cannot read your installed fonts. To embed them, add the .ttf files here (on Windows they are in C:\\Windows\\Fonts), or use the installed desktop app, which finds them itself.';
}

/* which pages an export covers: a Set of page indexes (from 0), or null for all of them */
function rangeUi(){ const v = document.querySelector('input[name=exRange]:checked').value; $('#rgCustom').disabled = v !== 'custom'; }
document.querySelectorAll('input[name=exRange]').forEach(r => r.addEventListener('change', () => { rangeUi(); if (r.value === 'custom' && r.checked) $('#rgCustom').focus(); }));
$('#rgCustom').addEventListener('focus', () => { document.querySelector('input[name=exRange][value=custom]').checked = true; rangeUi(); });
function parseRange(t, n){
  const set = new Set(); t = t.trim(); if (!t) throw new Error('Type the pages to export, like 1-5, 8.');
  for (const part of t.split(/[,;]+/).map(x => x.trim()).filter(Boolean)) {
    const m = part.match(/^(\d+)\s*(?:[-–—]|to)\s*(\d+|end)$/i) || part.match(/^(\d+)$/);
    if (!m) throw new Error(`"${part}" is not a page or a range. Use numbers like 3 or 3-7.`);
    const a = +m[1], b = m[2] === undefined ? a : /end/i.test(m[2]) ? n : +m[2];
    if (a < 1 || b < 1 || a > n || b > n) throw new Error(`Page ${Math.max(a, b) > n ? Math.max(a, b) : Math.min(a, b)} does not exist. This document has ${n} page${n > 1 ? 's' : ''}.`);
    for (let i = Math.min(a, b); i <= Math.max(a, b); i++) set.add(i - 1);
  }
  return set;
}
function exportRange(){
  const v = document.querySelector('input[name=exRange]:checked').value, n = state.pages.length;
  if (v === 'all') return null;
  const set = v === 'cur' ? new Set([state.cur]) : parseRange($('#rgCustom').value, n);
  return set.size === n ? null : set;
}
function rangeName(set){ // " (pages 1-5, 8)" for the file name
  if (!set) return '';
  const a = [...set].sort((x, y) => x - y).map(i => i + 1), parts = [];
  for (let i = 0; i < a.length; i++) { let j = i; while (j + 1 < a.length && a[j + 1] === a[j] + 1) j++; parts.push(j > i ? `${a[i]}-${a[j]}` : `${a[i]}`); i = j; }
  return ` (${state.slides ? 'slide' : 'page'}${a.length > 1 ? 's' : ''} ${parts.join(', ')})`;
}

/* ---------- OCR: read the words on scanned pages, then verify the ones it may have misread ---------- */
const ocrOpt = {min: 80, dict: true, mixed: true, odd: true, marks: true};
try { Object.assign(ocrOpt, JSON.parse(localStorage.getItem('pdf2word:ocrOpt') || '{}')); } catch {}
const ocrSaveOpt = () => { try { localStorage.setItem('pdf2word:ocrOpt', JSON.stringify(ocrOpt)); } catch {} };
let ocrKey = null, ocrSaveT = null, ocrStop = false, ocrBusy = false;
async function pageCanvas(pi, sc){
  const pg = state.pages[pi], page = await state.doc.getPage(pg.n + 1), vp = page.getViewport({scale: sc});
  const c = document.createElement('canvas'); c.width = Math.round(vp.width); c.height = Math.round(vp.height);
  const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  await page.render({canvasContext: ctx, viewport: vp}).promise; return c;
}
// OCR word boxes (pixels) to text pieces on the page (points), shaped like the ones read from real PDF text
function ocrToItems(pg, res, sc, keepOut){
  const out = []; let id = 0;
  // lines of one paragraph share a size (OCR measures each line a little differently); sizes snap to half points like real fonts
  // font size from each word's height and which letters it has: tall letters (b, d, A) reach about 0.7 of the size,
  // small ones (a, e) about 0.5, and tails (g, p, y) go 0.21 below the line
  const wordEm = w => { const t = w.t.replace(/[^\p{L}\p{N}]/gu, ''); if (!t || t.length < 2) return 0;
    const up = /[\p{Lu}\p{N}bdfhijklt]/u.test(t), dn = /[gjpqy]/.test(t), mid = /[acemnorsuvwxz]/.test(t) || up;
    return mid ? (w.y1 - w.y0) / ((up ? 0.70 : 0.50) + (dn ? 0.21 : 0)) : 0; };
  const lineEm = l => { const a = l.words.map(wordEm).filter(Boolean).sort((x, y) => x - y); return a.length ? a[a.length >> 1] : l.rowH * 1.03; };
  const med = new Map(); res.lines.forEach(l => { l.em = lineEm(l); const a = med.get(l.par) || []; a.push(l.em); med.set(l.par, a); });
  for (const [k, a] of med) { a.sort((x, y) => x - y); med.set(k, a[a.length >> 1]); }
  res.lines.forEach((l, li) => {
    const m = med.get(l.par), em = m && Math.abs(l.em - m) / m < 0.12 ? m : l.em;
    const size = Math.max(4, Math.round(em * 0.94 / sc * 2) / 2), b = l.base && l.base.has_baseline !== false && l.base.x1 !== l.base.x0 ? l.base : null;
    const baseAt = x => b ? b.y0 + (b.y1 - b.y0) * (x - b.x0) / (b.x1 - b.x0) : l.y1 - l.rowH * 0.2;
    const line = {x: l.x0 / sc, y: l.y0 / sc, w: (l.x1 - l.x0) / sc, h: (l.y1 - l.y0) / sc};
    l.words.forEach((w, wi) => {
      let t = w.t;
      // a bullet is often read as « © ° e or o: a lone small mark that starts a line is a bullet
      let bul = false;
      if (wi === 0 && l.words.length > 1 && t.length === 1 && /[«»©®°¢*+•·■□▪oeO]/.test(t) && (w.y1 - w.y0) < l.rowH * 0.6) { t = '•'; bul = true; }
      const base = baseAt((w.x0 + w.x1) / 2) / sc, x = w.x0 / sc, wd = Math.max(1, (w.x1 - w.x0) / sc);
      const it = {str: t, x, base, y: base - size * 0.88, w: wd, h: size * 1.12, size, bold: false, ang: 0, ox: x, oy: base,
        ocr: {id: id++, conf: bul ? 100 : w.conf, dict: w.dict, orig: w.t, alt: w.alt || [], ln: li, line, st: 0, ...(res.cjk ? {cjk: 1} : {}), ...(res.rtl && /[\u0590-\u08ff]/.test(t) ? {rtl: 1} : {})}};
      if (keepOut.some(k => inShape(center(it), k))) return; // real text is already there
      if (!bul && w.conf < 60 && !/[\p{L}\p{N}]/u.test(t)) return; // specks and smudges read as stray marks
      out.push(it);
    });
  });
  return out;
}
let ocrLangPick = null; // what was chosen in the OCR window this session
const ocrLangs = () => { const l = $('#ocrLang').value || 'eng'; return l !== 'eng' && $('#ocrEng').checked ? [l, 'eng'] : [l]; };
async function ocrPage(pi, onProg, langs = ['eng']){
  const pg = state.pages[pi];
  const sc = Math.min(300 / 72, 5000 / Math.max(pg.w, pg.h), Math.sqrt(24e6 / (pg.w * pg.h)));
  const c = await pageCanvas(pi, sc);
  const res = await OCR.read(c, {langs, onProgress: m => m.status === 'recognizing text' && onProg && onProg(m.progress)});
  res.cjk = langs[0] === 'chi_sim' || langs[0] === 'jpn'; res.rtl = langs[0] === 'ara' || langs[0] === 'heb';
  const real = pg.items.filter(it => !it.ocr);
  const words = ocrToItems(pg, res, sc, real);
  pg.items = [...real, ...words]; pg.ocrd = true; pg.scanned = false;
  try { supsCache.delete(pg); } catch {}
  return words;
}
const ocrPages = () => state.pages.map((pg, i) => pg.ocrd ? i : -1).filter(i => i >= 0);
function syncOcrUi(){ $('#verifyBtn').disabled = !ocrPages().length; }

/* which words might be misread, and why */
const OCR_ODD = /[^\p{L}\p{N}\s.,;:!?'"’‘“”()\[\]\-–—\/&%$#@+*=•…§°£€¥]/u;
const ocrCore = s => s.replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, '');
function ocrWhy(it){
  const o = it.ocr; if (!o) return [];
  const f = [], core = ocrCore(it.str);
  if (o.conf < ocrOpt.min) f.push(`OCR is only ${o.conf}% sure`);
  if (ocrOpt.mixed && /\p{L}/u.test(core) && /\d/.test(core) && !/^\d+(st|nd|rd|th|s|am|pm|km|kg|cm|mm|m|g|lb|lbs|ft|in)$/i.test(core) && !/^[A-Z]{1,4}-?\d{1,4}[A-Z]?$/.test(core)) f.push('Letters and numbers mixed');
  if (ocrOpt.dict && !o.dict && /^\p{L}{2,}$/u.test(core) && /\p{Ll}/u.test(core) && o.conf < 95) f.push('Not a dictionary word');
  if (ocrOpt.odd && (OCR_ODD.test(it.str) || /^[|]$/.test(it.str))) f.push('Unusual character');
  return f;
}
const ocrFlagged = (pg, all = false) => pg.ocrd ? pg.items.filter(it => it.ocr && !pg.regions.some(r => r.kind === 'math' && inShape(center(it), r)) && (all ? it.ocr.st || ocrWhy(it).length : !it.ocr.st && ocrWhy(it).length)) : [];
function ocrMarks(pg){
  if (!pg.ocrd || !ocrOpt.marks || state.ordering) return '';
  return ocrFlagged(pg).map(it => `<rect class="ocrflag" data-ocr="${it.ocr.id}" x="${it.x - 0.8}" y="${it.y - 0.5}" width="${it.w + 1.6}" height="${it.h + 1}" rx="1.5"><title>Check this word: ${esc(it.str)} (${esc(ocrWhy(it).join(', '))}). Click to verify it.</title></rect>`).join('');
}

/* suggestions: OCR's own second guesses, look-alike swaps, and near matches among words read clearly elsewhere in this document */
function lev(a, b, cap = 2){
  if (Math.abs(a.length - b.length) > cap) return cap + 1;
  let prev = Array.from({length: b.length + 1}, (_, j) => j);
  for (let i = 1; i <= a.length; i++) { const row = [i]; let best = i;
    for (let j = 1; j <= b.length; j++) { row[j] = Math.min(prev[j] + 1, row[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); best = Math.min(best, row[j]); }
    if (best > cap) return cap + 1; prev = row; }
  return prev[b.length];
}
let vocabCache = null;
function ocrVocab(){
  if (vocabCache) return vocabCache;
  const m = new Map();
  for (const pg of state.pages) for (const it of pg.items) {
    if (it.ocr && !(it.ocr.st === 2 || (it.ocr.conf >= 90 && it.ocr.dict))) continue;
    for (const w of it.str.split(/[^\p{L}'’-]+/u)) if (w.length > 2) m.set(w, (m.get(w) || 0) + 1);
  }
  return vocabCache = m;
}
function ocrSuggest(it){
  const s = it.str, core = ocrCore(s), pre = s.slice(0, s.indexOf(core)), post = s.slice(s.indexOf(core) + core.length), out = [];
  const add = c => { if (c && c !== s && !out.includes(c)) out.push(c); };
  (it.ocr.alt || []).forEach(add);
  if (it.ocr.orig !== s) add(it.ocr.orig);
  if (core) {
    const digits = (core.match(/\d/g) || []).length, letters = (core.match(/\p{L}/gu) || []).length;
    if (digits && letters && digits >= letters) add(pre + core.replace(/[Oo]/g, '0').replace(/[lI|i]/g, '1').replace(/[Ss]/g, '5').replace(/B/g, '8').replace(/Z/g, '2').replace(/g/g, '9') + post);
    if (digits && letters && letters > digits) { const up = core === core.toUpperCase();
      add(pre + core.replace(/0/g, up ? 'O' : 'o').replace(/1/g, (m, i) => up || (i === 0 && /^1\p{Ll}/u.test(core)) ? 'I' : 'l').replace(/5/g, up ? 'S' : 's').replace(/8/g, 'B') + post); }
    if (/rn/.test(core)) add(pre + core.replace(/rn/g, 'm') + post);
    if (/vv/.test(core)) add(pre + core.replace(/vv/g, 'w') + post);
    if (/\p{L}/u.test(core) && core.length > 2) {
      const lc = core.toLowerCase(), near = [];
      for (const [w, n] of ocrVocab()) { if (w === core) continue; const d = lev(lc, w.toLowerCase(), core.length >= 7 ? 2 : 1); if (d <= (core.length >= 7 ? 2 : 1)) near.push([w, n, d]); }
      near.sort((a, b) => a[2] - b[2] || b[1] - a[1]).slice(0, 4).forEach(([w]) => {
        const cased = core[0] === core[0].toUpperCase() && w[0] === w[0].toLowerCase() ? w[0].toUpperCase() + w.slice(1) : w; add(pre + cased + post); });
    }
  }
  if (core && (pre || post)) { if (/[‘“'"(\[|:;,~^`*]/.test(pre)) add(core + post.replace(/[^.,;:!?)\]’”'"]/g, '')); if (/[|~^`*:;]/.test(post) && !pre) add(core); }
  if (it.str === '|') add('I');
  return out.filter(x => x.trim()).slice(0, 6);
}

/* write a fix into the word, and into the blocks already made from it */
const reEsc = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
function fixInBlocks(pg, it, old, neu){
  const c = center(it);
  for (const r of pg.regions) {
    if (r.kind === 'img' || !inShape(c, r)) continue;
    // which copy of the word this is inside the block, counted in reading order
    const same = pg.items.filter(x => x.str === old || x === it).filter(x => inShape(center(x), r)).sort((a, b) => Math.abs(a.base - b.base) > Math.min(a.size, b.size) * 0.45 ? a.base - b.base : a.x - b.x);
    let k = Math.max(0, same.indexOf(it));
    const re = new RegExp(`(?<![\\p{L}\\p{N}])${reEsc(old)}(?![\\p{L}\\p{N}])`, 'gu');
    for (const f of allTexts([{...pg, regions: [r]}])) {
      const v = f.get(), hits = [...v.matchAll(re)];
      if (k < hits.length) { const h = hits[k]; f.set(v.slice(0, h.index) + neu + v.slice(h.index + old.length)); break; }
      k -= hits.length;
    }
  }
}
function ocrSet(pi, it, neu){ const old = it.str; if (old === neu) return; it.str = neu; fixInBlocks(state.pages[pi], it, old, neu); }

/* remember what OCR read, per PDF, in this browser (IndexedDB: it can be large) */
const ocrDB = () => new Promise((ok, no) => { const r = indexedDB.open('pdf2word-ocr', 1); r.onupgradeneeded = () => r.result.createObjectStore('ocr'); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
const packIt = it => [it.str, +it.x.toFixed(2), +it.base.toFixed(2), +it.w.toFixed(2), +it.size.toFixed(2), it.ocr.conf, it.ocr.dict ? 1 : 0, it.ocr.orig, it.ocr.alt, it.ocr.ln, [it.ocr.line.x, it.ocr.line.y, it.ocr.line.w, it.ocr.line.h].map(v => +v.toFixed(2)), it.ocr.st, it.ocr.id, (it.ocr.cjk ? 1 : 0) | (it.ocr.rtl ? 2 : 0)];
const unpackIt = a => ({str: a[0], x: a[1], base: a[2], y: a[2] - a[4] * 0.88, w: a[3], h: a[4] * 1.12, size: a[4], bold: false, ang: 0, ox: a[1], oy: a[2],
  ocr: {conf: a[5], dict: !!a[6], orig: a[7], alt: a[8] || [], ln: a[9], line: {x: a[10][0], y: a[10][1], w: a[10][2], h: a[10][3]}, st: a[11], id: a[12], ...(a[13] & 1 ? {cjk: 1} : {}), ...(a[13] & 2 ? {rtl: 1} : {})}});
function ocrSaveSoon(){ vocabCache = null; clearTimeout(ocrSaveT); ocrSaveT = setTimeout(ocrSave, 600); }
async function ocrSave(){
  if (!ocrKey || !window.indexedDB) return;
  const pages = state.pages.map(pg => pg.ocrd ? pg.items.filter(i => i.ocr).map(packIt) : null);
  try { const db = await ocrDB(), tx = db.transaction('ocr', 'readwrite'); tx.objectStore('ocr').put({v: 1, n: state.pages.length, at: Date.now(), pages}, ocrKey); tx.oncomplete = () => db.close(); } catch {}
}
async function ocrRestore(key){
  ocrKey = key; vocabCache = null; syncOcrUi();
  if (!window.indexedDB) return;
  try {
    const db = await ocrDB();
    const data = await new Promise((ok, no) => { const r = db.transaction('ocr').objectStore('ocr').get(key); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); }); db.close();
    if (ocrKey !== key || !data || data.n !== state.pages.length) return;
    let n = 0;
    data.pages.forEach((list, i) => { if (!list) return; const pg = state.pages[i]; pg.items = [...pg.items.filter(it => !it.ocr), ...list.map(unpackIt)]; pg.ocrd = true; pg.scanned = false; n++; try { supsCache.delete(pg); } catch {} });
    if (n) { state.body = bodySize(); syncOcrUi(); render(); say(`The text OCR read on ${n} page${n > 1 ? 's' : ''} earlier is back.`); }
  } catch {}
}

/* the Read text (OCR) window */
const ocrRun = $('#ocrRunDlg');
function openOcrRun(scope){
  const sc = state.pages.map((pg, i) => pg.scanned ? i + 1 : 0).filter(Boolean), word = state.slides ? 'slide' : 'page';
  $('#ocrCurTxt').textContent = `Only the ${word} you are on (${word} ${state.cur + 1})${cur().ocrd ? ', already read' : ''}`;
  $('#ocrScanTxt').textContent = sc.length ? `Pages that look scanned (${sc.length}: ${sc.slice(0, 10).join(', ')}${sc.length > 10 ? '…' : ''})` : 'Pages that look scanned (none left)';
  ocrRun.querySelector('input[value="scanned"]').disabled = !sc.length;
  const pick = scope || (cur().scanned || !sc.length ? 'cur' : 'scanned');
  ocrRun.querySelectorAll('input[name="ocrScope"]').forEach(r => r.checked = r.value === pick);
  const want = ocrLangPick || (LANGS.find(l => l.code === state.lang) || {ocr: 'eng'}).ocr; $('#ocrLang').value = want; syncOcrEng();
  if (!ocrBusy) { $('#ocrStat').textContent = ''; $('#ocrProgBox').hidden = true; $('#ocrVerifyNow').hidden = true; $('#ocrStart').disabled = false; $('#ocrStart').textContent = 'Start reading'; }
  if (!ocrRun.open) ocrRun.showModal();
}
$('#ocrBtn').onclick = () => state.doc && openOcrRun();
function syncOcrEng(){ $('#ocrEngRow').hidden = $('#ocrLang').value === 'eng'; }
$('#ocrLang').addEventListener('change', () => { ocrLangPick = $('#ocrLang').value; syncOcrEng(); });
$('#ocrCustom').addEventListener('focus', () => ocrRun.querySelector('input[value="custom"]').checked = true);
$('#ocrRunClose').onclick = () => { if (ocrBusy) { ocrStop = true; $('#ocrStat').textContent = 'Stopping after this page…'; } else ocrRun.close(); };
ocrRun.addEventListener('cancel', e => { if (ocrBusy) { e.preventDefault(); ocrStop = true; $('#ocrStat').textContent = 'Stopping after this page…'; } });
$('#ocrVerifyNow').onclick = () => { ocrRun.close(); openVerify(); };
$('#ocrRunForm').addEventListener('submit', async e => {
  e.preventDefault(); if (ocrBusy) return;
  const scope = ocrRun.querySelector('input[name="ocrScope"]:checked').value, redo = $('#ocrRedo').checked;
  let list;
  try {
    list = scope === 'cur' ? [state.cur] : scope === 'scanned' ? state.pages.map((pg, i) => pg.scanned ? i : -1).filter(i => i >= 0)
      : scope === 'all' ? state.pages.map((_, i) => i) : [...parseRange($('#ocrCustom').value, state.pages.length)].sort((a, b) => a - b);
  } catch (err) { $('#ocrStat').textContent = err.message.replace('to export', 'to read'); $('#ocrCustom').focus(); return; }
  const skipped = list.filter(i => state.pages[i].ocrd && !redo); list = list.filter(i => !state.pages[i].ocrd || redo);
  if (!list.length) { $('#ocrStat').textContent = skipped.length ? 'Those pages were already read. Tick "Read again" to read them again.' : 'No pages to read.'; return; }
  ocrBusy = true; ocrStop = false; $('#ocrStart').disabled = true; $('#ocrProgBox').hidden = false; $('#ocrVerifyNow').hidden = true; $('#ocrRunClose').textContent = 'Stop';
  const prog = $('#ocrProg'); let done = 0, words = 0, flags = 0, err = null;
  try {
    $('#ocrStat').textContent = 'Starting the OCR engine (the first time takes a few seconds)…';
    for (const pi of list) {
      if (ocrStop) break;
      const label = `Reading ${state.slides ? 'slide' : 'page'} ${pi + 1} (${done + 1} of ${list.length})…`; $('#ocrStat').textContent = label;
      const ws = await ocrPage(pi, p => { prog.value = (done + p) / list.length; }, ocrLangs());
      done++; words += ws.length; flags += ws.filter(it => ocrWhy(it).length).length; prog.value = done / list.length;
      if (pi === state.cur) render();
      ocrSaveSoon();
    }
  } catch (x) { console.error(x); err = x; }
  ocrBusy = false; $('#ocrStart').disabled = false; $('#ocrRunClose').textContent = 'Close'; vocabCache = null;
  state.body = bodySize(); syncOcrUi(); render(); ocrSave();
  if (err && !done) { $('#ocrStat').textContent = 'OCR could not run: ' + (err.message || err) + '. Try again, or reload the tool.'; return; }
  const what = `Read ${done} ${state.slides ? 'slide' : 'page'}${done !== 1 ? 's' : ''}${ocrStop ? ' before stopping' : ''}: ${words} words.`;
  $('#ocrStat').textContent = what + (flags ? ` ${flags} word${flags > 1 ? 's' : ''} may be misread. Check them with Verify text, then tag the pages.` : ' Nothing looks misread. Tag the pages next (Auto tag page, or draw boxes).') + (err ? ' One page could not be read.' : '');
  $('#ocrVerifyNow').hidden = !flags; $('#ocrStart').textContent = 'Read more pages';
  say(what);
});

/* the Verify text window */
const vdlg = $('#ocrDlg'); let vq = [], vk = 0, vPic = {pi: -1, c: null, sc: 3};
function verifyList(){
  const scope = $('#ocrVScope').value, pages = scope === 'page' ? [state.cur] : ocrPages();
  vq = pages.flatMap(pi => ocrFlagged(state.pages[pi], true).sort((a, b) => a.ocr.ln - b.ocr.ln || a.x - b.x).map(it => ({pi, it})));
}
function openVerify(pi = null, id = null){
  if (!ocrPages().length) return;
  Object.entries({ocrMin: 'min'}).forEach(([el, k]) => $('#' + el).value = ocrOpt[k]);
  $('#ocrUseDict').checked = ocrOpt.dict; $('#ocrUseMixed').checked = ocrOpt.mixed; $('#ocrUseOdd').checked = ocrOpt.odd; $('#ocrMarks').checked = ocrOpt.marks;
  if (pi !== null || !vdlg.open) $('#ocrVScope').value = pi !== null || cur().ocrd && ocrFlagged(cur()).length ? 'page' : 'all';
  if (pi !== null && pi !== state.cur) $('#ocrVScope').value = 'all';
  verifyList();
  vk = id !== null ? Math.max(0, vq.findIndex(q => q.pi === (pi ?? state.cur) && q.it.ocr.id === id)) : Math.max(0, vq.findIndex(q => !q.it.ocr.st));
  if (!vdlg.open) vdlg.showModal();
  drawVerify();
}
$('#verifyBtn').onclick = () => openVerify();
const statusTxt = it => it.ocr.st === 1 ? 'kept' : it.ocr.st === 2 ? 'fixed' : it.ocr.st === 3 ? 'removed' : 'to check';
function drawVerify(){
  const left = vq.filter(q => !q.it.ocr.st).length;
  $('#ocrCount').textContent = vq.length ? `${left} of ${vq.length} word${vq.length > 1 ? 's' : ''} left to check` : 'No words to check';
  $('#ocrList').innerHTML = vq.map((q, k) => `<li class="${q.it.ocr.st ? 'done' : ''}"><button type="button" data-k="${k}"${k === vk ? ' aria-current="true"' : ''}><span class="w">${esc(q.it.str)}</span><span class="hint">p. ${q.pi + 1}</span><span class="s">${statusTxt(q.it)}</span></button></li>`).join('');
  const none = !vq.length || (vk >= vq.length);
  $('#ocrMain').hidden = none; $('#ocrDone').hidden = !none;
  if (none) { $('#ocrDoneTxt').textContent = $('#ocrVScope').value === 'page' ? 'No word on this page looks misread with the current settings. Choose All pages to check the rest of the document.' : 'No word looks misread with the current settings.'; return; }
  const {pi, it} = vq[vk], why = ocrWhy(it);
  $('#ocrPos').textContent = `Word ${vk + 1} of ${vq.length} · ${state.slides ? 'Slide' : 'Page'} ${pi + 1} · ${statusTxt(it)}`;
  $('#ocrWhy').innerHTML = (why.length ? why : ['Checked']).map(w => `<span>${esc(w)}</span>`).join('') + (it.ocr.orig !== it.str ? `<span>OCR read "${esc(it.ocr.orig)}"</span>` : '');
  const f = $('#ocrFix'); f.value = it.str; f.dataset.was = it.str;
  $('#ocrSugg').innerHTML = ocrSuggest(it).map(s => `<button type="button" class="sm" data-s="${esc(s)}">${esc(s)}</button>`).join('') || '<span class="hint">No suggestions. Type the right word if it is wrong.</span>';
  const same = state.pages.reduce((n, pg) => n + (pg.ocrd ? pg.items.filter(x => x.ocr && x !== it && x.str === it.str && !x.ocr.st).length : 0), 0);
  $('#ocrSame').closest('label').hidden = !same; $('#ocrSameTxt').textContent = `Also change the same reading "${it.str}" in ${same} other place${same > 1 ? 's' : ''}`;
  $('#ocrOrig').hidden = it.str === it.ocr.orig || it.ocr.st === 3; $('#ocrDel').hidden = it.ocr.st === 3; $('#ocrOk').disabled = $('#ocrFix').disabled = it.ocr.st === 3;
  syncOkBtn(); drawPics();
  setTimeout(() => { f.focus(); f.select(); }, 0);
  const b = $('#ocrList').querySelector('[aria-current="true"]'); if (b) b.scrollIntoView({block: 'nearest'});
}
function syncOkBtn(){ const ch = $('#ocrFix').value.trim() !== $('#ocrFix').dataset.was; $('#ocrOk').textContent = ch ? 'Save fix' : 'Keep as read'; }
async function drawPics(){
  const q = vq[vk]; if (!q) return; const {pi, it} = q;
  if (vPic.pi !== pi || !vPic.c) { vPic = {pi, c: null, sc: Math.min(3, 4000 / Math.max(state.pages[pi].w, state.pages[pi].h))}; vPic.c = await pageCanvas(pi, vPic.sc); if (vq[vk] !== q) return; }
  const S = vPic.sc, src = vPic.c, L = it.ocr.line, pad = L.h * 0.8;
  // in context: the whole line, at most about 520 points wide around the word
  let x0 = L.x - 6, x1 = L.x + L.w + 6; if (x1 - x0 > 520) { const mid = it.x + it.w / 2; x0 = Math.max(L.x - 6, mid - 260); x1 = x0 + 520; }
  const y0 = L.y - pad, y1 = L.y + L.h + pad;
  const cx = $('#ocrCtx'), cw = Math.round((x1 - x0) * S), ch = Math.round((y1 - y0) * S);
  cx.width = cw; cx.height = ch; const g = cx.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, cw, ch);
  g.drawImage(src, x0 * S, y0 * S, cw, ch, 0, 0, cw, ch);
  g.strokeStyle = '#e66a00'; g.lineWidth = Math.max(2, S * 0.9); g.strokeRect((it.x - x0 - 1.5) * S, (it.y - y0 - 1) * S, (it.w + 3) * S, (it.h + 2) * S);
  // close up: just the word
  const zx = it.x - it.size * 0.4, zy = it.y - it.size * 0.25, zw = it.w + it.size * 0.8, zh = it.h + it.size * 0.5;
  const z = $('#ocrZoom'), zs = Math.max(S, 160 / zh); z.width = Math.round(zw * zs); z.height = Math.round(zh * zs);
  const zg = z.getContext('2d'); zg.fillStyle = '#fff'; zg.fillRect(0, 0, z.width, z.height); zg.imageSmoothingQuality = 'high';
  zg.drawImage(src, zx * S, zy * S, zw * S, zh * S, 0, 0, z.width, z.height);
}
function vGo(k){ vk = Math.max(0, Math.min(vq.length - 1, k)); drawVerify(); }
function vNext(){ const after = vq.findIndex((q, k) => k > vk && !q.it.ocr.st), first = vq.findIndex(q => !q.it.ocr.st); vk = after >= 0 ? after : first >= 0 ? first : vq.length; drawVerify(); if (vk >= vq.length) say('Every word here is checked.'); }
function vCommit(){
  const q = vq[vk]; if (!q) return; const {pi, it} = q, neu = $('#ocrFix').value.trim();
  if (!neu) { say('Type the word, or press Restore the OCR reading.'); return; }
  const was = it.str;
  if (neu === was) { it.ocr.st = 1; }
  else {
    commit('Fixed a word OCR misread');
    const others = $('#ocrSame').checked && !$('#ocrSame').closest('label').hidden ? state.pages.flatMap((pg, i) => pg.ocrd ? pg.items.filter(x => x.ocr && x !== it && x.str === was && !x.ocr.st).map(x => [i, x]) : []) : [];
    for (const [i, x] of [[pi, it], ...others]) { ocrSet(i, x, neu); x.ocr.st = neu === x.ocr.orig ? 1 : 2; try { supsCache.delete(state.pages[i]); } catch {} }
    say(others.length ? `Changed to ${neu} in ${others.length + 1} places.` : `Changed to ${neu}.`);
  }
  ocrSaveSoon(); render(); vNext();
}
$('#ocrFix').addEventListener('input', syncOkBtn);
$('#ocrFix').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); vCommit(); } });
vdlg.addEventListener('keydown', e => { if (e.altKey && (e.key === 'ArrowRight' || e.key === 'ArrowLeft')) { e.preventDefault(); vGo(vk + (e.key === 'ArrowRight' ? 1 : -1)); } });
$('#ocrOk').onclick = vCommit;
$('#ocrSkip').onclick = () => { const after = vq.findIndex((q, k) => k > vk && !q.it.ocr.st); if (after >= 0) vGo(after); else vGo(vk + 1); };
$('#ocrPrev').onclick = () => vGo(vk - 1);
$('#ocrDel').onclick = () => { const q = vq[vk]; if (!q) return; const {pi, it} = q, pg = state.pages[pi];
  commit('Removed a stray OCR word'); const old = it.str; fixInBlocks(pg, it, old, '');
  for (const r of pg.regions) if (inShape(center(it), r)) for (const f of allTexts([{...pg, regions: [r]}])) { const v = f.get(), t = v.replace(/[ \t]{2,}/g, ' ').replace(/^ | $/gm, ''); if (t !== v) f.set(t); }
  pg.items = pg.items.filter(x => x !== it); it.ocr.st = 3; try { supsCache.delete(pg); } catch {} ocrSaveSoon(); render(); say(`Removed "${old}".`); vNext(); };
$('#ocrOrig').onclick = () => { const q = vq[vk]; if (!q) return; commit('Restored the OCR reading'); ocrSet(q.pi, q.it, q.it.ocr.orig); q.it.ocr.st = 0; ocrSaveSoon(); render(); drawVerify(); };
$('#ocrSugg').addEventListener('click', e => { const b = e.target.closest('[data-s]'); if (!b) return; $('#ocrFix').value = b.dataset.s; syncOkBtn(); $('#ocrFix').focus(); });
$('#ocrList').addEventListener('click', e => { const b = e.target.closest('[data-k]'); if (b) vGo(+b.dataset.k); });
$('#ocrJump').onclick = async () => { const q = vq[vk]; if (!q) return; vdlg.close(); if (state.view === 'word') setView('page'); if (q.pi !== state.cur) await showPage(q.pi); say(`The word is marked on ${state.slides ? 'slide' : 'page'} ${q.pi + 1}.`); };
$('#ocrClose').onclick = $('#ocrDoneClose').onclick = () => vdlg.close();
vdlg.addEventListener('close', () => { vPic = {pi: -1, c: null, sc: 3}; render(); });
$('#ocrVScope').onchange = () => { verifyList(); vk = Math.max(0, vq.findIndex(q => !q.it.ocr.st)); drawVerify(); };
const optChange = () => { ocrOpt.min = Math.max(0, Math.min(100, +$('#ocrMin').value || 0)); ocrOpt.dict = $('#ocrUseDict').checked; ocrOpt.mixed = $('#ocrUseMixed').checked; ocrOpt.odd = $('#ocrUseOdd').checked; ocrOpt.marks = $('#ocrMarks').checked; ocrSaveOpt();
  const keep = vq[vk] && vq[vk].it; verifyList(); vk = keep ? Math.max(0, vq.findIndex(q => q.it === keep)) : 0; if (vk < 0 || !vq.length) vk = 0; drawVerify(); render(); };
['#ocrMin', '#ocrUseDict', '#ocrUseMixed', '#ocrUseOdd', '#ocrMarks'].forEach(s => $(s).addEventListener('change', optChange));
syncOcrUi();

/* ---------- math: formulas as real math (Word equations, PDF Formula tags with spoken alt text) ---------- */
let mathLib = null, ommlLib = null;
function loadMath(){
  return mathLib || (mathLib = new Promise((ok, no) => {
    if (window.MathLive) return ok();
    for (const h of ['lib/math/mathlive-fonts.css', 'lib/math/mathlive-static.css']) { const l = document.createElement('link'); l.rel = 'stylesheet'; l.href = h; document.head.appendChild(l); }
    const s = document.createElement('script'); s.src = 'lib/math/mathlive.min.js';
    s.onload = () => { try { MathfieldElement.fontsDirectory = new URL('lib/math/fonts/', document.baseURI).href; MathfieldElement.soundsDirectory = null; } catch {} ok(); };
    s.onerror = () => { mathLib = null; no(new Error('The math part of the tool could not be loaded.')); }; document.head.appendChild(s);
  }));
}
const loadOmml = () => ommlLib || (ommlLib = import(new URL('lib/math/mml2omml.esm.js', document.baseURI).href));
const hasMath = () => state.pages.some(pg => pg.regions.some(r => !r.skip && (r.kind === 'math' || textsOf(r).some(t => INMATH.test(t)))));
const INMATH = /\\\((.+?)\\\)/;
// characters a Word file cannot hold (control characters from PDF math fonts): a damaged .docx otherwise
/* mml2omml leaves loose text in some places (after the first piece of a sum's body: "∑ R⋅Pr" gives <m:e><m:r>R</m:r>⋅Pr</m:e>),
   which Word drops, leaving an empty box. Loose text becomes a proper run; function names (max, lim, Pr…) are set upright. */
const OMFN = /^(max|min|lim|sup|inf|log|ln|exp|sin|cos|tan|cot|sec|csc|sinh|cosh|tanh|arg|det|dim|ker|deg|gcd|Pr|mod|argmax|argmin|limsup|liminf)$/;
const fixOmml = x => x.replace(/(<\/?[a-zA-Z:]+(?:\s[^>]*)?\/?>)([^<]+)(?=<)/g, (m, tag, txt) => /^<(m|w):t[\s>]/.test(tag) || !txt.trim() ? m
    : tag + '<m:r><m:t xml:space="preserve">' + txt.replace(/&(?![a-z]+;|#\d+;)/g, '&amp;').replace(/>/g, '&gt;') + '</m:t></m:r>')
  .replace(/<m:r>(<m:t(?:\s[^>]*)?>)([A-Za-z]{2,7})<\/m:t>/g, (m, t, w) => OMFN.test(w) ? `<m:r><m:rPr><m:sty m:val="p"/></m:rPr>${t}${w}</m:t>` : m);
/* TeX-made PDFs set accents as separate marks before the letter ("Sol´e", "Bogot ´a", "transferˆencias"): put them back on the letter */
const ACC = {'´': '\u0301', '`': '\u0300', 'ˆ': '\u0302', '˜': '\u0303', '¨': '\u0308', '¸': '\u0327', 'ˇ': '\u030C', '˘': '\u0306', '˙': '\u0307', '¯': '\u0304', '˚': '\u030A', '˝': '\u030B'};
const fixAccents = t => /[´`ˆ˜¨¸ˇ˘˙¯˚˝]/.test(t) ? t.replace(/(\p{L})?\s?([´`ˆ˜¨¸ˇ˘˙¯˚˝])\s?([A-Za-zı])/gu, (m, a, acc, l) => (a || '') + ((l === 'ı' ? 'i' : l) + ACC[acc]).normalize('NFC')) : t;
const xmlSafe = t => String(t ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '');
const mathML = (latex, display) => `<math xmlns="http://www.w3.org/1998/Math/MathML"${display ? ' display="block"' : ''}>${MathLive.convertLatexToMathMl(latex)}</math>`;
// what a screen reader should hear: MathLive's spoken form, without its pause marks; a letter stays lower case unless the formula has it in capitals only
function mathSpeech(latex){
  // several lines are read one after another; an equation number is said at the end
  let tag = ''; latex = String(latex).replace(/\\q?quad\s*\(([^()]{1,8})\)\s*$/, (m, t) => { tag = t; return ''; }).trim();
  const env = latex.match(/^\\begin\{(gathered|aligned|gather\*?|align\*?|split|multline\*?)\}([^]*)\\end\{\1\}(.*)$/);
  if (env) { const rows = env[2].split(/\\\\/).map(x => x.replace(/&/g, ' ').trim()).filter(Boolean); if (env[3].trim()) rows[rows.length - 1] += ' ' + env[3];
    return rows.map(r => mathSpeech1(r)).filter(Boolean).join('; then ') + (tag ? `. Equation ${tag}` : ''); }
  const t = mathSpeech1(latex); return t + (tag && t ? `. Equation ${tag}` : '');
}
function mathSpeech1(latex){
  latex = latex.replace(/\\left\.|\\right\./g, '');
  try {
    return MathLive.convertLatexToSpeakableText(latex).replace(/<[^>]+>/g, ' ')
      .replace(/'([A-Za-z])'/g, (m, a) => latex.includes(a.toLowerCase()) || !latex.includes(a.toUpperCase()) ? a.toLowerCase() : 'capital ' + a.toUpperCase())
      .replace(/'/g, '').replace(/\b([a-z])(sine|cosine|tangent|cotangent|secant|cosecant|log|ln)\b/g, '$1 $2').replace(/\s+([.,])/g, '$1').replace(/\.\s*\./g, '.').replace(/\s+/g, ' ').trim();
  } catch { return ''; }
}
const mathAlt = r => (r.alt && r.ownWords ? r.alt : r.say || '').trim();

/* a first guess at the formula from the PDF's own characters: raised = power, lowered = subscript, a bar with text above and below = fraction */
const GREEK = 'alpha α beta β gamma γ delta δ epsilon ε zeta ζ eta η theta θ iota ι kappa κ lambda λ mu μ nu ν xi ξ pi π rho ρ sigma σ tau τ upsilon υ phi φ chi χ psi ψ omega ω Gamma Γ Delta Δ Theta Θ Lambda Λ Xi Ξ Pi Π Sigma Σ Phi Φ Psi Ψ Omega Ω varphi ϕ vartheta ϑ varepsilon ϵ'.split(' ');
const TEXMAP = {'≤': '\\le ', '≥': '\\ge ', '≠': '\\ne ', '±': '\\pm ', '∓': '\\mp ', '×': '\\times ', '÷': '\\div ', '·': '\\cdot ', '⋅': '\\cdot ', '∞': '\\infty ', '∑': '\\sum ', '∏': '\\prod ',
  '∫': '\\int ', '∮': '\\oint ', '∂': '\\partial ', '∇': '\\nabla ', '√': '\\sqrt ', '→': '\\to ', '←': '\\leftarrow ', '⇒': '\\Rightarrow ', '⇔': '\\Leftrightarrow ', '∈': '\\in ', '∉': '\\notin ',
  '⊂': '\\subset ', '⊆': '\\subseteq ', '∪': '\\cup ', '∩': '\\cap ', '≈': '\\approx ', '≡': '\\equiv ', '∝': '\\propto ', '°': '^\\circ ', '−': '-', '–': '-', '′': "'", '″': "''", '∗': '^{*}', '∼': '\\sim ', '≁': '\\nsim ', '…': '\\ldots ',
  '∀': '\\forall ', '∃': '\\exists ', '∅': '\\emptyset ', '∠': '\\angle ', '⊥': '\\perp ', '∥': '\\parallel ', '∧': '\\land ', '∨': '\\lor ', '¬': '\\neg ', 'ℝ': '\\mathbb{R}', 'ℕ': '\\mathbb{N}', 'ℤ': '\\mathbb{Z}', 'ℚ': '\\mathbb{Q}', 'ℂ': '\\mathbb{C}'};
for (let i = 0; i < GREEK.length; i += 2) TEXMAP[GREEK[i + 1]] = '\\' + GREEK[i] + ' ';
const texOf = s => [...s].map(c => TEXMAP[c] || (/[{}#%&_$^\\]/.test(c) ? '\\' + c : c)).join('');
function guessLatex(pg, r){
  const its = pg.items.filter(it => inShape(center(it), r)); if (!its.length) return '';
  const big = Math.max(...its.map(i => i.size));
  const seq = list => { // one line: raised small pieces are powers, lowered ones are subscripts
    if (!list.length) return ''; list = list.slice().sort((a, b) => a.x - b.x);
    const main = list.filter(i => i.size >= big * 0.85), base = (main.length ? main : list).map(i => i.base).sort((a, b) => a - b)[(main.length ? main : list).length >> 1];
    let out = '', last = null;
    for (const it of list) { const d = base - it.base, kind = it.size < big * 0.85 && d > big * 0.18 ? '^' : it.size < big * 0.85 && d < -big * 0.08 ? '_' : '';
      const t = texOf(it.str.trim()); if (!t) { out += ' '; continue; }
      if (kind && kind === last) out = out.slice(0, -1) + t + '}'; else out += kind ? `${kind}{${t}}` : t; last = kind || null; }
    return out.replace(/\s+/g, ' ').trim();
  };
  const bar = (pg.rules.h || []).filter(l => l.x1 - l.x0 > 4 && inside([(l.x0 + l.x1) / 2, l.y], r)).sort((a, b) => (b.x1 - b.x0) - (a.x1 - a.x0))[0];
  if (bar) {
    const inBar = i => i.x + i.w / 2 >= bar.x0 - 1 && i.x + i.w / 2 <= bar.x1 + 1, num = its.filter(i => inBar(i) && i.base <= bar.y + 1), den = its.filter(i => inBar(i) && i.y >= bar.y - 1);
    if (num.length && den.length) { const rest = its.filter(i => !inBar(i)); return tidyTex(seq(rest.filter(i => i.x < bar.x0)) + ` \\frac{${seq(num)}}{${seq(den)}} ` + seq(rest.filter(i => i.x > bar.x1))); }
  }
  // several lines (a worked solution): one row each
  const rows = []; for (const it of its.filter(i => i.size >= big * 0.85).sort((a, b) => a.base - b.base)) { const row = rows.find(w => Math.abs(w.base - it.base) < big * 0.5); if (row) row.its.push(it); else rows.push({base: it.base, its: [it]}); }
  for (const it of its.filter(i => i.size < big * 0.85)) { const row = rows.slice().sort((a, b) => Math.abs(a.base - it.base) - Math.abs(b.base - it.base))[0]; if (row) row.its.push(it); else rows.push({base: it.base, its: [it]}); }
  rows.sort((a, b) => a.base - b.base);
  return tidyTex(rows.length > 1 ? `\\begin{gathered}${rows.map(w => seq(w.its)).join(' \\\\ ')}\\end{gathered}` : seq(rows[0].its));
}
// the real reader: glyphs, ink boxes and bars from the PDF itself (mathread.js); the simple guess above is the fallback
const mathCache = new Map();
function mathData(pi){
  if (!state.doc || state.slides || state.docx || !window.MathRead) return Promise.resolve(null);
  if (mathCache.doc !== state.doc) { mathCache.clear(); mathCache.doc = state.doc; }
  const fresh = () => state.doc.getPage(pi + 1).then(p => MathRead.pageData(p)).catch(e => { console.warn('math data', e); return null; });
  if (!mathCache.has(pi)) mathCache.set(pi, fresh());
  // made before the page's fonts were drawn: exact ink boxes are possible once they are
  return mathCache.get(pi).then(d => { if (d && d.rough && pi === state.cur) { const p = fresh(); mathCache.set(pi, p); return p; } return d; });
}
async function guessMath(pg, r){
  try { const d = await mathData(state.pages.indexOf(pg)); if (d) { const z = r.zone, same = z && !r.poly && Math.abs(z[0] - r.x) < 0.5 && Math.abs(z[1] - r.y) < 0.5 && Math.abs(z[2] - r.w) < 0.5 && Math.abs(z[3] - r.h) < 0.5;
    const {latex, tag} = MathRead.read(d, r.poly ? polyBox(r.poly) : r, same ? z[4] : null); if (latex) return tag ? `${latex}\\qquad (${tag})` : latex; } }
  catch (e) { console.warn('math read', e); }
  return guessLatex(pg, r);
}
if (/[?&]debug/.test(location.search)) { window.__mathRead = async (pi, box) => MathRead.read(await mathData(pi), box); window.__mathZones = async pi => MathRead.zones(await mathData(pi)); window.__mathGuess = (pi, id) => guessMath(state.pages[pi], state.pages[pi].regions.find(r => r.id === id)); }
// function names as \sin, and a root sign followed by brackets as \sqrt{…}
function tidyTex(t){
  t = t.replace(/(^|[^\\a-zA-Z])(sin|cos|tan|cot|sec|csc|log|ln|exp|lim|max|min|det)(?![a-zA-Z])/g, '$1\\$2 ');
  for (let k = 0; k < 5; k++) { const i = t.indexOf('\\sqrt ('); if (i < 0) break; let d = 0, j = i + 6;
    for (; j < t.length; j++) { if (t[j] === '(') d++; else if (t[j] === ')' && --d === 0) break; }
    if (j >= t.length) break; t = t.slice(0, i) + '\\sqrt{' + t.slice(i + 7, j) + '}' + t.slice(j + 1); }
  return t.replace(/\\sqrt\s+([a-zA-Z0-9])/g, '\\sqrt{$1}').replace(/\s+/g, ' ').trim();
}

// does a piece of text look like a formula rather than words?
const MATHFN = /^(sin|cos|tan|cot|sec|csc|log|ln|lim|exp|max|min|det|mod|arg|sup|inf|dx|dy|dt)$/i;
function looksMath(text){
  const t = String(text || '').trim(); if (!t || t.length > 160) return false;
  const words = (t.match(/\p{L}{3,}/gu) || []).filter(w => !MATHFN.test(w) && !GREEK.includes(w));
  const sym = (t.match(/[=<>≤≥≠≈±∓×÷·∑∏∫∂∇√∞→⇒∈⊂∪∩^′]|[α-ωΑ-Ω]/g) || []).length;
  return words.length === 0 && sym >= 1 && /[=<>≤≥≠≈→⇒∈]|[∑∏∫√]/.test(t);
}

/* the formula editor */
const mdlg = $('#mathDlg'); let med = null; // {r, inline, onSave}
async function openMath(r, opts = {}){
  try { await loadMath(); } catch (e) { say(e.message); return; }
  med = {r, inline: !!opts.inline, onSave: opts.onSave || null};
  const latex = opts.inline ? (opts.latex || '') : (r.latex ?? await guessMath(cur(), r));
  $('#mathT').textContent = opts.inline ? 'Math in the text' : 'Formula';
  $('#mathFrom').textContent = !opts.inline && r && r.latex == null ? 'First guess from the PDF. Check it against the picture.' : '';
  let mf = $('#mathField');
  if (!mf) { mf = new MathfieldElement(); mf.id = 'mathField'; mf.setAttribute('aria-labelledby', 'mathFieldLbl'); mf.mathVirtualKeyboardPolicy = 'manual'; $('#mathFieldBox').appendChild(mf);
    mf.addEventListener('input', () => { $('#mathTex').value = mf.value; mathSay(); }); }
  mf.value = latex; $('#mathTex').value = latex;
  const own = !opts.inline && r && r.ownWords; $('#mathOwn').checked = !!own; $('#mathAlt').value = own ? r.alt || '' : ''; $('#mathAlt').hidden = !own; $('#mathOwnRow').hidden = !!opts.inline;
  $('#mathPdfBox').hidden = !r || opts.inline && !opts.box;
  if (!mdlg.open) mdlg.showModal();
  try { window.mathVirtualKeyboard.container = mdlg; } catch {}
  mathSay(); drawMathPdf(opts.box || r); setTimeout(() => mf.focus(), 30);
}
function mathSay(){ const t = $('#mathTex').value.trim(); $('#mathSay').textContent = t ? mathSpeech(t) || '(nothing yet)' : '(nothing yet)'; }
async function drawMathPdf(box){
  const c = $('#mathPdf'); if (!box) return;
  const pg = cur(), b = box.poly ? polyBox(box.poly) : box, pad = 6, S = Math.min(4, 700 / Math.max(1, b.w + pad * 2));
  const page = await state.doc.getPage(pg.n + 1), vp = page.getViewport({scale: S});
  const full = document.createElement('canvas'); full.width = Math.round(vp.width); full.height = Math.round(vp.height);
  const g = full.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, full.width, full.height); await page.render({canvasContext: g, viewport: vp}).promise;
  c.width = Math.round((b.w + pad * 2) * S); c.height = Math.round((b.h + pad * 2) * S);
  const cg = c.getContext('2d'); cg.fillStyle = '#fff'; cg.fillRect(0, 0, c.width, c.height); cg.drawImage(full, (b.x - pad) * S, (b.y - pad) * S, c.width, c.height, 0, 0, c.width, c.height);
}
$('#mathTex').addEventListener('input', () => { const mf = $('#mathField'); if (mf) mf.value = $('#mathTex').value; mathSay(); });
$('#mathOwn').onchange = () => { $('#mathAlt').hidden = !$('#mathOwn').checked; if ($('#mathOwn').checked && !$('#mathAlt').value) $('#mathAlt').value = $('#mathSay').textContent; $('#mathAlt').focus(); };
$('#mathKbd').onclick = () => { try { const k = window.mathVirtualKeyboard; if (k.visible) k.hide(); else { $('#mathField').focus(); k.show(); } } catch {} };
$('#mathCancel').onclick = () => mdlg.close();
mdlg.addEventListener('close', () => { try { window.mathVirtualKeyboard.hide(); } catch {} });
$('#mathOk').onclick = () => {
  const latex = $('#mathTex').value.trim(); if (!med) return;
  if (med.inline) { if (latex && med.onSave) med.onSave(latex); mdlg.close(); return; }
  const r = med.r; commit('Edited a formula');
  r.latex = latex; r.say = latex ? mathSpeech(latex) : ''; if (r.say) r.text = r.say; r.ownWords = $('#mathOwn').checked; r.alt = r.ownWords ? $('#mathAlt').value.trim() : r.say;
  mdlg.close(); render(); say('Formula saved.');
};
function mathPanel(r){
  return `<div class="row"><button type="button" class="go" id="dEditMath">Edit formula</button></div>
    <div class="mathPrev" id="dMathPrev" aria-hidden="true"></div>
    <p class="hint" style="margin:0"><b>Screen readers say:</b> <span id="dMathSay">${esc(mathAlt(r) || (r.latex ? '' : 'Not set yet. Open Edit formula to check the formula.'))}</span></p>`;
}
function wireMathPanel(r){
  $('#dEditMath').onclick = () => openMath(r);
  if (!r.latex) Promise.all([loadMath(), guessMath(cur(), r)]).then(([, g]) => { const el = $('#dMathPrev'); if (el && g && state.sel === r.id) { el.innerHTML = MathLive.convertLatexToMarkup(g); el.title = 'First guess, not checked yet'; } }).catch(() => {});
  if (r.latex) loadMath().then(() => { const el = $('#dMathPrev'); if (el) el.innerHTML = MathLive.convertLatexToMarkup(r.latex); if (!r.say && $('#dMathSay')) { r.say = mathSpeech(r.latex); if (!r.ownWords) r.alt = r.say; $('#dMathSay').textContent = mathAlt(r); } }).catch(() => {});
}
// math inside a sentence: \( ... \) in the text; "Insert math" puts one at the cursor, or turns the selected words into one
function insertInlineMath(r){
  const ta = $('#dText'); if (!ta) return; const a = ta.selectionStart, b = ta.selectionEnd, sel = ta.value.slice(a, b);
  const m = ta.value.slice(0, a).lastIndexOf('\\('), inside = m >= 0 && ta.value.indexOf('\\)', m) >= a ? [m, ta.value.indexOf('\\)', m) + 2] : null;
  const range = inside || [a, b], old = inside ? ta.value.slice(inside[0] + 2, inside[1] - 2) : sel;
  openMath(r, {inline: true, latex: inside ? old : (looksMath(sel) ? texOf(sel) : ''), onSave: latex => {
    commit('Added math to the text'); r.text = r.text.slice(0, range[0]) + `\\(${latex}\\)` + r.text.slice(range[1]); render(); say('Math added to the text.'); }});
}

// a formula is often found in pieces (a fraction's top and bottom, a raised power): join a Math block with what sits right next to it
function mergeMath(pg){
  const near = (a, b) => { const gap = Math.max(a.y - (b.y + b.h), b.y - (a.y + a.h), 0), ov = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x), hgap = Math.max(a.x - (b.x + b.w), b.x - (a.x + a.w), 0);
    return (gap < 8 && ov > -6) || (hgap < 14 && Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > Math.min(a.h, b.h) * 0.3); };
  const small = r => r.kind !== 'img' && r.kind !== 'table' && !r.skip && (r.kind === 'math' || looksMath(r.text) || plainText(r.text || '').replace(/\s/g, '').length <= 4);
  let changed = true;
  while (changed) { changed = false;
    for (const a of pg.regions) { if (a.kind !== 'math' || a.zone) continue;
      const b = pg.regions.find(x => x !== a && small(x) && near(a, x) && !x.zone); if (!b) continue;
      const x = Math.min(a.x, b.x), y = Math.min(a.y, b.y); a.w = Math.max(a.x + a.w, b.x + b.w) - x; a.h = Math.max(a.y + a.h, b.y + b.h) - y; a.x = x; a.y = y;
      a.text = textIn(pg, a); pg.regions = pg.regions.filter(r => r !== b); changed = true; break; }
  }
}

/* ---------- math inside sentences: found in paragraph and list text, written as \( … \) ----------
   A run of variables, numbers and math signs becomes inline math when it has a real math sign with something on both sides,
   a power (a raised number right after a letter), or is a Greek letter on its own. Raised numbers after ordinary words stay note numbers. */
const MREL = /^[=<>≤≥≠≈≡∝→⇒⇔∈∉⊂⊆∼≁]$/, MSTRONG = /^[=<>≤≥≠≈≡∝→⇒⇔∈∉⊂⊆∼≁±∓×÷·⋅∑∏∫√∞∂∇+−]$/, MWEAK = /^[-\/^′″*∗!|]$/;
const MSTOP = new Set('a an as at be by do go he if in is it me my no of on or so to up us we am ok vs id tv uk eu un st nd rd th'.split(' '));
function mathTokens(text, greek){
  const re = mathTokens.re ||= new RegExp(String.raw`\\\(.+?\\\)|\[[^\]]*\]\([^)]*\)|\[\^[^\]]+\]|[${SUPCLS}]+|[${SUBCLS}]+|\d+(?:\.\d+)?[a-zA-Z]{0,3}(?![\p{L}\d])|\d+(?:\.\d+)?|[α-ωΑ-Ωϕϑϵ]|(?:(?![${SUPCLS}${SUBCLS}])\p{L})+|\s+|.`, 'gsu'); re.lastIndex = 0;
  const out = []; let m;
  while ((m = re.exec(text))) { const s = m[0]; let k;
    if (/^\\\(|^\[[^\^]/.test(s) && s.length > 2) k = 'skip';
    else if (/^\[\^(\d+)\]$/.test(s) || [...s].every(c => c in SUPBACK)) k = 'sup';
    else if (/^\[\^/.test(s)) k = 'skip';
    else if ([...s].every(c => c in SUBBACK)) k = 'sub';
    else if (/^\s+$/.test(s)) k = 'sp';
    else if (/^\d+(\.\d+)?$/.test(s)) k = 'num';
    else if (/^\d/.test(s)) k = /^\d+(st|nd|rd|th|s|am|pm)$/i.test(s) ? 'word' : 'nv';
    else if (/^\p{L}+$/u.test(s)) {
      if (/^[α-ωΑ-Ωϕϑϵ]$/.test(s)) k = greek ? 'greek' : 'word';
      else if (/^[a-zA-Z]$/.test(s)) k = 'var';
      else if (MATHFN.test(s) && s.length > 1) k = 'fn';
      else if (/^[a-zA-Z]{2}$/.test(s) && !MSTOP.has(s.toLowerCase()) || /^[b-df-hj-np-tv-z]{3}$/.test(s)) k = 'wv';
      else if (/^[A-Z]{2,4}$/.test(s) && text[re.lastIndex] && (text[re.lastIndex] in SUPBACK || text[re.lastIndex] in SUBBACK)) k = 'wv';
      else k = 'word';
    } else if (MSTRONG.test(s)) k = 'op';
    else if (MWEAK.test(s)) k = 'wop';
    else if (/^[()[\]{}]$/.test(s)) k = 'par';
    else k = 'brk';
    out.push({s, k}); }
  return out;
}
const MOPND = new Set(['num', 'nv', 'var', 'greek', 'fn', 'wv', 'par']);
function mathSpan(toks){ // is this run of tokens math? trims the ends and says why
  let a = 0, b = toks.length;
  const bad = t => t.k === 'sp' || t.k === 'wop' || (t.k === 'op' && !/^[−±∓√∑∏∫∂∇]$/.test(t.s)) || (t.k === 'par' && /[)\]}]/.test(t.s));
  while (a < b && bad(toks[a])) a++;
  const badEnd = t => t.k === 'sp' || t.k === 'wop' && !/^[!′″∗]$/.test(t.s) || (t.k === 'op' && t.s !== '∞') || (t.k === 'par' && /[([{]/.test(t.s));
  while (b > a && badEnd(toks[b - 1])) b--;
  // "a", "A" or "I" before a number is a word ("a 3 × 4 grid")
  if (b - a > 2 && toks[a].k === 'var' && /^[aAI]$/.test(toks[a].s) && toks[a + 1].k === 'sp' && !/op|wop|sup/.test(toks[a + 2].k)) { a += 2; }
  // brackets around the whole formula stay outside it: "(p < 0.05)"
  if (b - a > 2 && toks[a].s === '(' && toks[b - 1].s === ')') { let d = 0, whole = true; for (let i = a; i < b; i++) { if (toks[i].s === '(') d++; else if (toks[i].s === ')') d--; if (d === 0 && i < b - 1) { whole = false; break; } } if (whole) { a++; b--; } }
  const S = toks.slice(a, b); if (!S.length) return null;
  // brackets must pair up inside the run
  let d = 0; for (const t of S) { if (/^[([{]$/.test(t.s)) d++; else if (/^[)\]}]$/.test(t.s)) d--; if (d < 0) return null; } if (d) return null;
  const nonSp = S.filter(t => t.k !== 'sp'), opnd = nonSp.filter(t => MOPND.has(t.k) && t.k !== 'par');
  const letters = opnd.some(t => /var|nv|greek|fn|wv/.test(t.k));
  const power = S.some((t, i) => (t.k === 'sup' || t.k === 'sub') && i > 0 && /var|greek|wv|nv|sup|sub|wop/.test(S[i - 1].k) || t.k === 'sup' && i > 0 && S[i - 1].s === ')');
  const ops = nonSp.filter(t => t.k === 'op');
  const both = ops.some(o => { const i = nonSp.indexOf(o); return i > 0 && i < nonSp.length - 1 || /^[−±√∑∏∫∂∇∞]$/.test(o.s) && nonSp.length > 1; });
  const ok = (both && opnd.length >= 2 && (letters || ops.some(o => MREL.test(o.s) || /^[×÷±∓]$/.test(o.s))))
    || (power && (letters || ops.length))
    || (nonSp.length === 1 && nonSp[0].k === 'greek');
  if (!ok) return null;
  if (nonSp.every(t => t.k === 'var' || t.k === 'wv' || t.k === 'sp')) return null;
  return {a, b};
}
function mathTex(S){
  let out = '';
  for (const t of S) {
    if (t.k === 'sp') { out += ' '; continue; }
    if (t.k === 'sup' || t.k === 'sub') { const n = t.s.startsWith('[^') ? t.s.slice(2, -1) : texOf([...t.s].map(c => (t.k === 'sup' ? SUPBACK : SUBBACK)[c]).join('')), mark = t.k === 'sup' ? '^' : '_';
      out = out.replace(/\s+$/, '') + `${mark}{${n}}`; continue; }
    out += t.k === 'fn' ? '\\' + t.s + ' ' : texOf(t.s);
  }
  return tidyTex(out);
}
// finds math in one piece of text; returns the text with \( … \) around each formula, and what was found
function findInlineMath(text, greek = true){
  const toks = mathTokens(String(text || ''), greek), found = []; let out = '', run = [];
  const flush = () => { if (!run.length) return; const sp = mathSpan(run);
    if (!sp) { out += run.map(t => t.s).join(''); run = []; return; }
    const S = run.slice(sp.a, sp.b), raw = S.map(t => t.s).join(''), latex = mathTex(S);
    out += run.slice(0, sp.a).map(t => t.s).join('') + `\\(${latex}\\)` + run.slice(sp.b).map(t => t.s).join('');
    found.push({raw, latex}); run = []; };
  for (const t of toks) {
    const mathy = MOPND.has(t.k) || t.k === 'op' || t.k === 'wop' || t.k === 'sp' || (t.k === 'sup' || t.k === 'sub') && run.length && /var|greek|wv|nv|num|sup|sub|wop/.test(run[run.length - 1].k) || t.k === 'sup' && run.length && run[run.length - 1].s === ')';
    if (mathy) run.push(t); else { flush(); out += t.s; }
  }
  flush();
  return {text: out, found};
}
const greekIsMath = r => !/^el/i.test((r && r.lang) || state.lang || '');
// where each formula sits on the page: one box per line it covers, so its glyphs can get their own Formula tag
function locateMath(pg, r, raws){
  const its = markSups(pg.items.filter(it => inShape(center(it), r)));
  const rows = []; for (const it of its.slice().sort((a, b) => a.base - b.base)) { const w = rows[rows.length - 1]; if (w && Math.abs(it.base - w.base) < Math.max(2, Math.min(it.size, w.size) * 0.45)) w.items.push(it); else rows.push({base: it.base, size: it.size, items: [it]}); }
  // each letter's place along its piece of text, from the letter widths of the PDF's own font where the browser has it
  const g = (locateMath.cv ||= document.createElement('canvas')).getContext('2d');
  const ch = []; rows.forEach((w, ri) => w.items.sort((a, b) => a.x - b.x).forEach(it => { const cs = [...it.str];
    g.font = `100px ${it.fn ? `"${it.fn}", ` : ''}sans-serif`; const ws = cs.map(c => Math.max(1, g.measureText(c).width)), tot = ws.reduce((a, b) => a + b, 0) || 1;
    let acc = 0; cs.forEach((c, i) => { const x0 = it.x + it.w * acc / tot; acc += ws[i]; if (/\s/.test(c)) return; ch.push({c, x0, x1: it.x + it.w * acc / tot, y: it.y, h: it.h, ri}); }); }));
  const S = ch.map(c => c.c).join(''); let cur = 0;
  return raws.map(raw => {
    const need = String(raw || '').replace(/\[\^(\d+)[^\]]*\]/g, '$1').replace(/\s+/g, ''); if (!need) return null;
    let i = S.indexOf(need, cur); if (i < 0) i = S.indexOf(need); if (i < 0) return null; cur = i + need.length;
    const rects = []; for (const c of ch.slice(i, i + need.length)) { const q = rects.find(x => x.ri === c.ri);
      if (q) { q.x0 = Math.min(q.x0, c.x0); q.x1 = Math.max(q.x1, c.x1); q.y0 = Math.min(q.y0, c.y); q.y1 = Math.max(q.y1, c.y + c.h); } else rects.push({ri: c.ri, x0: c.x0, x1: c.x1, y0: c.y, y1: c.y + c.h}); }
    return rects.map(q => ({x: q.x0, y: q.y0, w: q.x1 - q.x0, h: q.y1 - q.y0}));
  });
}
const IMATHKINDS = /^(p|notes|ul|ol)$/;
// one block: wrap its math, and remember where on the page each formula is
function autoInlineMath(pg, r){
  if (!IMATHKINDS.test(r.kind) || r.skip) return 0;
  const g = greekIsMath(r), found = []; let n = 0;
  if (r.kind === 'ul' || r.kind === 'ol') { ensureList(r); r.items.forEach(it => { const f = findInlineMath(it.t, g); if (f.found.length) { it.t = f.text; n += f.found.length; found.push(...f.found); } }); }
  else { const f = findInlineMath(r.text, g); if (f.found.length) { r.text = f.text; n = f.found.length; found.push(...f.found); } }
  if (!n) return 0;
  const q = found.slice(); syncInlineMath(pg, r, q);
  return n;
}
const imTexts = r => r.kind === 'ul' || r.kind === 'ol' ? ensureList(r).items.map(i => i.t) : [r.text || ''];
// r.imath lines up with the \( … \) pieces of the block's text, in order: {latex, raw (the PDF text it came from), rects (where it is on the page)}
function syncInlineMath(pg, r, fresh = []){
  const old = r.imath || [], all = [];
  for (const t of imTexts(r)) for (const m of t.matchAll(/\\\((.+?)\\\)/g)) all.push(m[1]);
  const used = new Set();
  r.imath = all.map(latex => { if (fresh.length && fresh[0].latex === latex) return {latex, raw: fresh.shift().raw};
    let o = old.find((b, k) => !used.has(k) && b.latex === latex && used.add(k));
    return {latex, raw: o ? o.raw : null, rects: o ? o.rects : null}; });
  if (old.length === all.length) r.imath.forEach((b, k) => { if (!b.raw && !b.rects && old[k]) { b.raw = old[k].raw; b.rects = old[k].rects; } });
  const need = r.imath.map(b => b.rects ? null : b.raw), at = locateMath(pg, r, need);
  r.imath.forEach((b, k) => { if (!b.rects && at[k]) b.rects = at[k]; });
  if (!r.imath.length) delete r.imath;
}
// change the k-th \( … \) of a block (across list items too); fn gets the latex and returns the new text for it
function editNthMath(r, k, fn){
  let n = 0; const sub = t => t.replace(/\\\((.+?)\\\)/g, (m, l) => n++ === k ? fn(l) : m);
  if (r.kind === 'ul' || r.kind === 'ol') ensureList(r).items.forEach(it => it.t = sub(it.t)); else r.text = sub(r.text || '');
}
function imathPanel(r){
  const list = []; for (const t of imTexts(r)) for (const m of t.matchAll(/\\\((.+?)\\\)/g)) list.push(m[1]);
  return `<div class="row"><button type="button" id="dFindMath" class="sm" title="Look for formulas, powers and Greek letters in this text and turn them into math">∑ Find math in this text</button></div>
    ${list.length ? `<div class="lkbox"><b>Math in this text (${list.length})</b><ul id="dIMath">${list.map((l, k) => `<li><span class="imprev" data-k="${k}"><code>${esc(l)}</code></span>
      <button type="button" class="sm" data-ed="${k}">Edit</button> <button type="button" class="sm" data-no="${k}">Not math</button></li>`).join('')}</ul>
      <p class="hint" style="margin:0">Word gets these as equations. In a tagged PDF each one gets a Formula tag with its spoken words as alt text.</p></div>` : ''}`;
}
function wireIMath(r){
  const b = $('#dFindMath'); if (!b) return;
  b.onclick = () => { const snap = JSON.stringify([r.text, r.items]); commit('Found math in the text');
    const n = autoInlineMath(cur(), r); if (!n && snap === JSON.stringify([r.text, r.items])) say('No math found in this text.'); else say(`${n} piece${n > 1 ? 's' : ''} of math found.`); render(); };
  const box = $('#dIMath'); if (!box) return;
  loadMath().then(() => box.querySelectorAll('.imprev').forEach(el => { try { el.innerHTML = MathLive.convertLatexToMarkup(el.textContent); } catch {} })).catch(() => {});
  box.querySelectorAll('[data-ed]').forEach(btn => btn.onclick = () => { const k = +btn.dataset.ed, latex = imTexts(r).join('\n').match(/\\\((.+?)\\\)/g)[k].slice(2, -2);
    const rect = r.imath && r.imath[k] && r.imath[k].rects && r.imath[k].rects[0];
    openMath(r, {inline: true, latex, box: rect ? {x: rect.x - 40, y: rect.y - 3, w: rect.w + 80, h: rect.h + 6} : null, onSave: nl => { commit('Edited math in the text'); editNthMath(r, k, () => `\\(${nl}\\)`); if (r.imath && r.imath[k]) r.imath[k].latex = nl; render(); say('Math updated.'); }}); });
  box.querySelectorAll('[data-no]').forEach(btn => btn.onclick = () => { const k = +btn.dataset.no, raw = r.imath && r.imath[k] && r.imath[k].latex ? r.imath[k].raw : null;
    commit('Turned math back into text'); editNthMath(r, k, l => raw || l.replace(/\\([a-zA-Z]+)\s*/g, (m, w) => { const g = GREEK.indexOf(w); return g >= 0 && g % 2 === 0 ? GREEK[g + 1] : w; }).replace(/[{}]/g, ''));
    if (r.imath) r.imath.splice(k, 1); render(); say('Turned back into ordinary text.'); });
}

/* ---------- shortcut list, Settings (change shortcuts) and the user manual ---------- */
function renderKeysList(){
  const groups = [...new Set(KEYACTS.map(a => a.g))];
  $('#keysList').innerHTML = groups.map(g => `<section><table><tbody><tr><th colspan="2" scope="colgroup">${esc(g)}</th></tr>` + KEYACTS.filter(a => a.g === g && keymap[a.id]).map(a =>
    `<tr><td><kbd>${esc(keyLabel(keymap[a.id]))}</kbd></td><td>${esc(a.label)}</td></tr>`).join('') + '</tbody></table></section>').join('');
}
function showKeys(){ renderKeysList(); if (!$('#keysDlg').open) $('#keysDlg').showModal(); }
$('#keysEdit').onclick = () => { $('#keysDlg').close(); openSettings('keys'); };

let keyCapture = null; // the action waiting for a key
let draft = null;       // the shortcut being built: {id, mods: Set, main}
const MODORDER = ['Ctrl', 'Alt', 'Shift'];
const draftCombo = d => { if (!d || !d.main) return '';
  const named = d.main.length > 1, letter = /^[A-Z]$/.test(d.main), hasCA = d.mods.has('Ctrl') || d.mods.has('Alt');
  return [...MODORDER.filter(m => d.mods.has(m) && (m !== 'Shift' || named || letter || hasCA)), d.main].join('+'); };
const chip = (k, i) => `<span class="kbchip"><kbd>${esc(keyLabel(k))}</kbd><button type="button" class="kbx" data-kbdrop="${esc(k)}" aria-label="Remove ${esc(keyLabel(k))}">×</button></span>`;
function openSettings(tab){ keyCapture = null; draft = null; try { $('#setSaveDir').value = localStorage.getItem('pdf2word:saveDir') || '~/Downloads'; } catch {} renderSettings(); if (!$('#setDlg').open) $('#setDlg').showModal(); setTab(tab === 'keys' || tab === 'layout' ? tab : 'gen', true); }
// Settings has three pages, General, Keyboard shortcuts and Layout, so each fits the window without scrolling
const SETTABS = [['gen', '#setTabGen', '#setPanGen'], ['keys', '#setTabKeys', '#setPanKeys'], ['layout', '#setTabLay', '#setPanLay']];
function setTab(t, focus){
  if (!SETTABS.some(x => x[0] === t)) t = 'gen';
  for (const [id, tb, pn] of SETTABS) { const on = id === t; $(tb).setAttribute('aria-selected', on); $(tb).tabIndex = on ? 0 : -1; $(pn).hidden = !on; }
  $('#setResetAll').hidden = t !== 'keys'; $('#layReset').hidden = t !== 'layout';
  if (t === 'layout') layRender();
  if (focus) (t === 'keys' ? $('#setFind') : $(SETTABS.find(x => x[0] === t)[1])).focus(); }
for (const [id, tb] of SETTABS) $(tb).onclick = () => setTab(id, id === 'keys');
$('.settabs').addEventListener('keydown', e => { if (!['ArrowRight', 'ArrowLeft', 'Home', 'End'].includes(e.key)) return; e.preventDefault();
  const i = SETTABS.findIndex(x => $(x[1]).getAttribute('aria-selected') === 'true'), n = SETTABS.length;
  const j = e.key === 'Home' ? 0 : e.key === 'End' ? n - 1 : (i + (e.key === 'ArrowRight' ? 1 : -1) + n) % n;
  setTab(SETTABS[j][0]); $(SETTABS[j][1]).focus(); });
function draftHtml(a){
  const keys = [...MODORDER.filter(m => draft.mods.has(m)), ...(draft.main ? [draft.main] : [])];
  return `<div class="kbdraft">${keys.map(chip).join('<span class="kbplus">+</span>')}
    ${keyCapture ? `<span class="kbwait">${keys.length ? '+ ' : ''}press a key…</span>` : `<button type="button" class="sm kbadd" data-kbadd="1" title="Add another key to this shortcut, like Shift" aria-label="Add another key">+</button>`}
    </div><div class="kbbtns"><button type="button" class="go sm" data-kbsave="1"${draft.main && !keyCapture ? '' : ' disabled'}>Save</button><button type="button" class="sm" data-kbcancel="1">Cancel</button></div>`;
}
function renderSettings(msg){
  const q = $('#setFind').value.trim().toLowerCase(), groups = [...new Set(KEYACTS.map(a => a.g))];
  const rows = groups.map(g => {
    const acts = KEYACTS.filter(a => a.g === g && (!q || a.label.toLowerCase().includes(q) || keyLabel(keymap[a.id]).toLowerCase().includes(q) || draft?.id === a.id));
    if (!acts.length) return '';
    return `<h3>${esc(g)}</h3><ul class="kblist">` + acts.map(a => {
      const c = keymap[a.id], changed = c !== a.key;
      if (draft && draft.id === a.id) return `<li class="wait"><span class="kbname">${esc(a.label)}</span>${draftHtml(a)}</li>`;
      return `<li><span class="kbname">${esc(a.label)}</span>
        <button type="button" class="kbkey${c ? '' : ' none'}" data-kb="${a.id}" aria-label="${esc(a.label)}: ${esc(keyLabel(c))}. Click to change.">${c ? c.split(/\+(?=.)/).map(k => `<kbd>${esc(keyLabel(k))}</kbd>`).join('<span class="kbplus">+</span>') : '<kbd>Not set</kbd>'}</button>
        <span class="kbmore">${c ? `<button type="button" class="sm ghost" data-kbclear="${a.id}" title="Remove this shortcut">Clear</button>` : ''}${changed ? `<button type="button" class="sm ghost" data-kbreset="${a.id}" title="Back to ${esc(keyLabel(a.key))}">Default</button>` : ''}</span></li>`;
    }).join('') + '</ul>';
  }).join('');
  $('#setKeys').innerHTML = rows || '<p class="hint">No action matches that.</p>';
  $('#setMsg').innerHTML = msg || ''; $('#setMsg').hidden = !msg;
  $('#setResetAll').disabled = KEYACTS.every(a => keymap[a.id] === a.key);
}
const focusRow = id => setTimeout(() => ($(`[data-kb="${id}"]`) || $('[data-kbsave]:not(:disabled)') || $('[data-kbadd]') || $('[data-kbcancel]'))?.focus(), 0);
function listen(msg){ keyCapture = draft.id; renderSettings(msg); $('[data-kbcancel]')?.focus(); }
function saveDraft(){
  const combo = draftCombo(draft), a = KEYACTS.find(x => x.id === draft.id);
  if (!combo) { renderSettings('Add a key that isn\'t Ctrl, Alt or Shift, like <kbd>P</kbd>.'); return; }
  if (KEYRESERVED[combo]) { renderSettings(`<kbd>${esc(keyLabel(combo))}</kbd> can't be used: it ${esc(KEYRESERVED[combo])}. Remove a key or add another one.`); return; }
  const other = KEYACTS.find(x => x.id !== a.id && keymap[x.id] === combo);
  if (other) {
    renderSettings(`<kbd>${esc(keyLabel(combo))}</kbd> is already used for <b>${esc(other.label)}</b>. <span class="row"><button type="button" class="go sm" id="kbSwap">Use it for ${esc(a.label)}</button><button type="button" class="sm" id="kbKeep">Keep it as it is</button></span>`);
    $('#kbSwap').onclick = () => { keymap[other.id] = ''; keymap[a.id] = combo; draft = null; saveKeys();
      renderSettings(`${esc(a.label)} is now <kbd>${esc(keyLabel(combo))}</kbd>. ${esc(other.label)} has no shortcut now.`); say(a.label + ' is now ' + keyLabel(combo)); focusRow(a.id); };
    $('#kbKeep').onclick = () => { draft = null; renderSettings('Not changed.'); focusRow(a.id); };
    $('#kbSwap').focus(); return;
  }
  keymap[a.id] = combo; draft = null; saveKeys();
  renderSettings(`${esc(a.label)} is now <kbd>${esc(keyLabel(combo))}</kbd>.`); say(a.label + ' is now ' + keyLabel(combo)); focusRow(a.id);
}
$('#setFind').addEventListener('input', () => renderSettings());
$('#setKeys').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return;
  if (b.dataset.kb) { draft = {id: b.dataset.kb, mods: new Set(), main: ''}; listen('Press the key you want, like <kbd>P</kbd>. Then use <b>+</b> to add another key, like <kbd>Shift</kbd>, and press <b>Save</b>. You can also hold <kbd>Shift</kbd> and press <kbd>P</kbd> together. <kbd>Esc</kbd> cancels.'); return; }
  if (b.dataset.kbadd) { listen('Press the next key, like <kbd>Shift</kbd>, <kbd>Ctrl</kbd> or <kbd>Alt</kbd>.'); return; }
  if (b.dataset.kbdrop) { const k = b.dataset.kbdrop; if (draft.main === k) draft.main = ''; else draft.mods.delete(k); keyCapture = null; renderSettings(draft.main ? '' : 'Press <b>+</b> to add a key.'); $('[data-kbadd]')?.focus(); return; }
  if (b.dataset.kbsave) { saveDraft(); return; }
  if (b.dataset.kbcancel) { const id = draft.id; draft = null; keyCapture = null; renderSettings('Not changed.'); focusRow(id); return; }
  const id = b.dataset.kbclear || b.dataset.kbreset, a = KEYACTS.find(x => x.id === id); if (!a) return;
  if (b.dataset.kbclear) { keymap[id] = ''; saveKeys(); renderSettings(`${esc(a.label)} has no shortcut now.`); say(a.label + ' has no shortcut now.'); }
  else {
    const other = a.key && KEYACTS.find(x => x.id !== id && keymap[x.id] === a.key);
    if (other) keymap[other.id] = '';
    keymap[id] = a.key; saveKeys();
    renderSettings(`${esc(a.label)} is back to <kbd>${esc(keyLabel(a.key))}</kbd>.` + (other ? ` ${esc(other.label)} no longer has a shortcut.` : ''));
  }
  focusRow(id);
});
const MODKEY = {Shift: 'Shift', Control: 'Ctrl', Meta: 'Ctrl', Alt: 'Alt'};
$('#setDlg').addEventListener('keydown', e => {
  if (!keyCapture) { if (e.key === 'Escape' && draft) { e.preventDefault(); const id = draft.id; draft = null; renderSettings('Not changed.'); focusRow(id); } return; }
  if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); keyCapture = null; if (!draft.main && !draft.mods.size) { const id = draft.id; draft = null; renderSettings('Not changed.'); focusRow(id); } else { renderSettings(); $('[data-kbadd]')?.focus(); } return; }
  if (e.key === 'Tab') return;
  e.preventDefault(); e.stopPropagation();
  if (MODKEY[e.key]) { if (e.repeat) return; draft.mods.add(MODKEY[e.key]); renderSettings(draft.main ? 'Press another key, or let go to finish.' : 'Keep holding it and press the main key, like <kbd>P</kbd>, or let go and use <b>+</b>.'); $('[data-kbcancel]')?.focus(); return; }
  const combo = comboOf(e); if (!combo) return;
  const parts = combo.split(/\+(?=.)/); draft.main = parts.pop(); parts.forEach(m => draft.mods.add(m));
  if (e.shiftKey && (draft.main.length > 1 || /^[A-Z]$/.test(draft.main))) draft.mods.add('Shift');
  keyCapture = null; renderSettings(`This shortcut will be <kbd>${esc(keyLabel(draftCombo(draft)))}</kbd>. Press <b>Save</b>, or <b>+</b> to add another key.`);
  $('[data-kbsave]')?.focus();
}, true);
// letting go of Shift, Ctrl or Alt on its own ends that step, so + adds the next key
$('#setDlg').addEventListener('keyup', e => {
  if (!keyCapture || !MODKEY[e.key] || !draft) return;
  e.preventDefault(); keyCapture = null;
  renderSettings(draft.main ? `This shortcut will be <kbd>${esc(keyLabel(draftCombo(draft)))}</kbd>. Press <b>Save</b>, or <b>+</b> to add another key.` : 'Now press <b>+</b> and then the main key, like <kbd>P</kbd>.');
  $(draft.main ? '[data-kbsave]' : '[data-kbadd]')?.focus();
}, true);
$('#setResetAll').onclick = () => { keyCapture = null; draft = null; KEYACTS.forEach(a => keymap[a.id] = a.key); saveKeys(); renderSettings('Every shortcut is back to how it came.'); say('Shortcuts reset.'); };
$('#setClose').onclick = () => $('#setDlg').close();
$('#setDlg').addEventListener('close', () => { keyCapture = null; draft = null; });
$('#setBtn').onclick = () => openSettings();

// User manual: a contents list on the left, the guide on the right, and a search box
function openManual(id){
  if (!$('#manDlg').open) $('#manDlg').showModal();
  applyKeyLabels();
  if (id) manGo(id); else $('#manFind').focus();
}
function manGo(id){ const sec = $('#man-' + id); if (!sec) return; sec.scrollIntoView({block: 'start'});
  document.querySelectorAll('#manToc a').forEach(a => a.toggleAttribute('aria-current', a.getAttribute('href') === '#man-' + id)); sec.querySelector('h2')?.focus({preventScroll: true}); }
$('#manToc').innerHTML = [...document.querySelectorAll('#manBody > section')].map(sec => `<li><a href="#${sec.id}">${esc(sec.querySelector('h2').textContent)}</a></li>`).join('');
document.querySelectorAll('#manBody h2').forEach(h => h.tabIndex = -1);
$('#manToc').addEventListener('click', e => { const a = e.target.closest('a'); if (!a) return; e.preventDefault(); manGo(a.getAttribute('href').slice(5)); });
$('#manBody').addEventListener('click', e => { const a = e.target.closest('a[href^="#man-"]'); if (!a) return; e.preventDefault(); manGo(a.getAttribute('href').slice(5)); });
$('#manFind').addEventListener('input', () => {
  const q = $('#manFind').value.trim().toLowerCase(); let n = 0;
  document.querySelectorAll('#manBody > section').forEach(sec => { const hit = !q || sec.textContent.toLowerCase().includes(q); sec.hidden = !hit; if (hit) n++;
    const li = $('#manToc').querySelector(`a[href="#${sec.id}"]`)?.parentElement; if (li) li.hidden = !hit; });
  $('#manNone').hidden = n > 0;
  $('#manCount').textContent = q ? `${n} ${n === 1 ? 'section' : 'sections'} mention "${$('#manFind').value.trim()}".` : '';
});
$('#manClose').onclick = () => $('#manDlg').close();
$('#manualBtn').onclick = () => openManual();
$('#manKeysBtn').onclick = () => showKeys();
$('#helpKeys').onclick = () => showKeys();
$('#manSetBtn').onclick = () => openSettings();
// the installed app's Help menu calls these
window.openManual = openManual; window.openSettings = openSettings; window.showKeys = showKeys;
applyKeyLabels();

/* ---------- Appearance: light, dark, or match the computer ---------- */
function setTheme(t, tell){
  if (t !== 'light' && t !== 'dark') t = 'auto';
  if (t === 'auto') delete document.documentElement.dataset.theme; else document.documentElement.dataset.theme = t;
  try { localStorage.setItem('pdf2word:theme', t); } catch {}
  document.querySelectorAll('input[name=theme]').forEach(i => i.checked = i.value === t);
  try { window.__setNativeTheme?.(t === 'auto' ? 'system' : t); } catch {}
  if (tell) say(t === 'auto' ? 'Colours now match your computer.' : t === 'dark' ? 'Dark mode on.' : 'Light mode on.');
}
{ let t = 'auto'; try { t = localStorage.getItem('pdf2word:theme') || 'auto'; } catch {} setTheme(t); }
document.querySelectorAll('input[name=theme]').forEach(i => i.addEventListener('change', () => i.checked && setTheme(i.value, true)));
if (!window.__setNativeTheme) { $('#themeHint').textContent = 'Match my computer follows your system setting and changes with it.'; }

/* ---------- polish (1.0.9): splash, logo, saved state, recent files, toasts, errors, ready checklist, tour, display settings ---------- */
const logoIcon = () => new Promise((res, rej) => { const im = new Image(); im.onload = () => { const c = document.createElement('canvas'); c.width = c.height = 256;
  c.getContext('2d').drawImage(im, 0, 0, 256, 256); res(c.toDataURL('image/png')); }; im.onerror = rej; im.src = 'logo-128.png'; });
// splash: shown while the page starts, gone as soon as the fonts are in (never more than 2.5 s)
(() => { const sp = $('#splash'); if (!sp) return; const t0 = performance.now();
  const go = () => { if (sp.classList.contains('out')) return; setTimeout(() => { sp.classList.add('out'); setTimeout(() => sp.remove(), 300); }, Math.max(0, 450 - (performance.now() - t0))); };
  (document.fonts ? document.fonts.ready : Promise.resolve()).then(go, go); setTimeout(go, 2500); })();

// "Saved" in the top bar: your blocks are kept in this browser or app as you work
let saveMarkT = 0;
function saveMark(busy){
  const el = $('#saveState'); if (!el) return;
  if (!state.doc) { el.hidden = true; return; }
  el.hidden = false; el.classList.toggle('busy', !!busy);
  el.lastElementChild.textContent = busy === null ? 'Not saved: storage is full' : busy ? 'Saving…' : 'Saved';
  el.title = busy === null ? 'Your work could not be stored on this computer.' : 'Your blocks are saved on this computer as you work. Open the same file again to pick up where you left off.';
}

// short messages at the bottom of the window; screen readers hear them through the live region instead
let toastN = 0;
function toast(msg, kind = '', action){
  const box = $('#toasts'); if (!box || !msg) return;
  const t = document.createElement('div'); t.className = 'toast ' + (kind || (/^(Saved|Added|Done|Deleted|Removed|Undone|Redone|Link added|Shortcuts reset|.* is now )/i.test(msg) ? 'ok' : ''));
  t.append(document.createTextNode(msg.length > 160 ? msg.slice(0, 157) + '…' : msg));
  if (action) { const b = document.createElement('button'); b.type = 'button'; b.textContent = action.label; b.onclick = () => { action.run(); t.remove(); }; t.append(b); }
  box.append(t); while (box.children.length > 3) box.firstElementChild.remove();
  try { if (!box.matches(':popover-open')) box.showPopover(); else { box.hidePopover(); box.showPopover(); } } catch {}
  const n = ++toastN;
  setTimeout(() => { t.remove(); if (!box.children.length) try { box.hidePopover(); } catch {} }, kind === 'err' ? 9000 : 3200);
  return n;
}
// something going wrong is said in plain words, with the details ready to copy
let lastErrAt = 0; const errLog = [];
function friendlyError(e){
  const m = String(e && (e.message || e.reason?.message || e.reason) || e || '');
  if (!m || /ResizeObserver|RenderingCancelled|cancelled|AbortError|Script error/i.test(m)) return;
  errLog.push(new Date().toLocaleTimeString() + ' ' + m.slice(0, 200)); if (errLog.length > 5) errLog.shift();
  if (Date.now() - lastErrAt < 5000) return; lastErrAt = Date.now();
  say('Something went wrong with that step. Your work is saved. You can try again.');
  toast('Something went wrong with that step. Your work is saved, so you can try again.', 'err', {label: 'Copy details', run: () => navigator.clipboard?.writeText(m + '\n' + (e?.error?.stack || e?.reason?.stack || '')).catch(() => {})});
}
addEventListener('error', friendlyError);
addEventListener('unhandledrejection', friendlyError);

/* Recent files: the last 8 documents, with a picture of page 1. The installed app reopens them from where they are on disk;
   a browser keeps a copy (up to 60 MB each) in this browser's storage. */
const RDB = () => new Promise((res, rej) => { const q = indexedDB.open('docua11y-recent', 1);
  q.onupgradeneeded = () => q.result.createObjectStore('files', {keyPath: 'id'}); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); });
const rtx = async (mode, fn) => { const db = await RDB(); return new Promise((res, rej) => { const tx = db.transaction('files', mode), st = tx.objectStore('files'); const r = fn(st); tx.oncomplete = () => res(r && r.result); tx.onerror = () => rej(tx.error); }); };
const recentOn = () => { try { return localStorage.getItem('pdf2word:recentOn') !== '0'; } catch { return true; } };
async function recentThumb(){
  try { const page = await state.doc.getPage(state.pages[0].n + 1), vp0 = page.getViewport({scale: 1}), sc = 220 / vp0.width, vp = page.getViewport({scale: sc});
    const c = document.createElement('canvas'); c.width = Math.round(vp.width); c.height = Math.round(vp.height); const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
    await page.render({canvasContext: x, viewport: vp}).promise; return c.toDataURL('image/jpeg', 0.72); } catch { return ''; }
}
async function recentAdd(name, size, bytes, path, workKey){
  if (!window.indexedDB || /^Sample (report|slides)/.test(name) || (!path && !bytes)) return;
  const id = name + ':' + size;
  const rec = {id, name, size, pages: state.pages.length, slides: !!state.slides, at: Date.now(), path, workKey, thumb: await recentThumb(), bytes: path ? null : bytes};
  await rtx('readwrite', st => st.put(rec));
  const all = (await rtx('readonly', st => st.getAll())) || []; all.sort((a, b) => b.at - a.at);
  for (const old of all.slice(8)) await rtx('readwrite', st => st.delete(old.id));
}
const ago = t => { const m = Math.round((Date.now() - t) / 60000); if (m < 1) return 'just now'; if (m < 60) return m + ' min ago'; const h = Math.round(m / 60); if (h < 24) return h + (h === 1 ? ' hour ago' : ' hours ago');
  return new Date(t).toLocaleDateString([], {month: 'short', day: 'numeric', year: new Date(t).getFullYear() === new Date().getFullYear() ? undefined : 'numeric'}); };
async function recentShow(){
  const box = $('#recent'); if (!box || !window.indexedDB) return;
  if (!recentOn()) { box.hidden = true; return; }
  let all = []; try { all = (await rtx('readonly', st => st.getAll())) || []; } catch {}
  all = all.filter(r => r.path ? !!desk : !!r.bytes).sort((a, b) => b.at - a.at);
  box.hidden = !all.length;
  $('#recentList').innerHTML = all.map(r => {
    let saved = false; try { const w = JSON.parse(localStorage.getItem(r.workKey || '') || 'null'); saved = !!(w && w.regions && w.regions.some(x => x.length)); } catch {}
    const what = `${r.pages} ${r.slides ? 'slide' : 'page'}${r.pages === 1 ? '' : 's'}`;
    return `<li><button type="button" class="rf" data-rid="${esc(r.id)}" title="${esc(r.path || r.name)}"><span class="rthumb" style="${r.thumb ? `background-image:url(${r.thumb})` : ''}"></span>
      <span class="rmeta"><span class="rname">${esc(r.name)}</span><span class="rsub">${what} · ${esc(ago(r.at))}${saved ? ' · work saved' : ''}</span></span></button>
      <button type="button" class="rx ghost" data-rdel="${esc(r.id)}" aria-label="Remove ${esc(r.name)} from recent files" title="Remove from the list">×</button></li>`;
  }).join('');
}
$('#recentList').addEventListener('click', async e => {
  const del = e.target.closest('[data-rdel]');
  if (del) { await rtx('readwrite', st => st.delete(del.dataset.rdel)); recentShow(); say('Removed from recent files.'); return; }
  const b = e.target.closest('[data-rid]'); if (!b) return;
  const r = await rtx('readonly', st => st.get(b.dataset.rid)); if (!r) return recentShow();
  try {
    let bytes = r.bytes;
    if (r.path) { if (!desk || !(await desk.fs.exists(r.path))) { setLoad(`${r.name} isn't where it was (${r.path}). It may have been moved, renamed or deleted. Open it with Choose a file instead.`); return; }
      bytes = (await desk.fs.readFile(r.path)).buffer; }
    state.srcPath = r.path || '';
    loadBuffer(bytes.slice ? bytes.slice(0) : bytes, r.name, false);
  } catch (err) { console.error(err); setLoad(`${r.name} could not be opened again. Open it with Choose a file instead.`); }
});
$('#recentClear').onclick = async () => { try { await rtx('readwrite', st => st.clear()); } catch {} recentShow(); say('Recent files cleared.'); };
setTimeout(recentShow, 300);
// files opened from Windows Explorer (double-click, Open with DocuA11y) in the installed app
window.openPaths = async paths => {
  for (let i = 0; i < 40 && !desk; i++) await new Promise(r => setTimeout(r, 100));
  if (!desk) return;
  const files = [];
  for (const p of paths) { try { const b = await desk.fs.readFile(p); files.push(new File([b], p.split(/[\\/]/).pop())); } catch {} }
  if (!files.length) return;
  openFiles(files); if (files.length === 1) state.srcPath = paths[0];
};
window.openFileDialog = () => $('#openBtn').click();

/* "Ready to export": what still needs fixing, page by page, with a button to go to each one */
let readyT = 0, readyAll = false;
const readySoon = () => { clearTimeout(readyT); readyT = setTimeout(readyCheck, 250); };
/* ---------- form fields (fillable PDF forms) ----------
   A field block (kind 'field') is one form field: r.f = {t, src, name, tu, label, req, ro, comb, max, multi, edit, msel, opts, on, border, remove}.
   Fields already in the PDF have src (their object number) and keep everything the tool does not change. */
const FTYPES = {text: 'Text box', check: 'Checkbox', radio: 'Radio button', combo: 'Dropdown list', list: 'List box', sig: 'Signature', button: 'Button'};
const FSHORT = {text: 'TEXT', check: 'CHECK', radio: 'RADIO', combo: 'DROPDOWN', list: 'LIST', sig: 'SIGN', button: 'BUTTON'};
async function readFields(page, vp){
  let an = []; try { an = await page.getAnnotations(); } catch {}
  return an.filter(a => a.annotationType === 20 && a.fieldType && !a.hidden && parseInt(a.id)).map(a => {
    const q = vp.convertToViewportRectangle(a.rect), ff = a.fieldFlags || 0;
    const t = a.fieldType === 'Tx' ? 'text' : a.fieldType === 'Sig' ? 'sig' : a.fieldType === 'Ch' ? (a.combo ? 'combo' : 'list') : a.radioButton ? 'radio' : a.pushButton ? 'button' : 'check';
    return {x: Math.min(q[0], q[2]), y: Math.min(q[1], q[3]), w: Math.abs(q[2] - q[0]), h: Math.abs(q[3] - q[1]),
      f: {t, src: parseInt(a.id), name: a.fieldName || '', tu: a.alternativeText || '', label: '', req: !!(ff & 2), ro: !!(ff & 1), comb: !!a.comb, max: t === 'text' ? (a.maxLen || 0) : 0,
        multi: !!a.multiLine, edit: !!(ff & (1 << 18)), msel: !!(ff & (1 << 21)), on: String(a.exportValue || a.buttonValue || ''), border: false, remove: false,
        opts: (a.options || []).map(o => ({d: String(o.displayValue ?? o.exportValue ?? ''), e: String(o.exportValue ?? o.displayValue ?? '')}))}};
  });
}
const isField = r => r && r.kind === 'field' && r.f;
function fieldRegion(pf, note){ return {id: uid++, x: pf.x, y: pf.y, w: pf.w, h: pf.h, kind: 'field', text: '', alt: '', deco: false, skip: false, note: note || 'A form field from the PDF.', f: {...pf.f, opts: pf.f.opts.map(o => ({...o}))}}; }
const pfUnplaced = pg => (pg.fields || []).filter(pf => !pg.regions.some(r => isField(r) && r.f.src === pf.f.src));
function fieldLabelOf(pg, r){ if (r.f.label) return r.f.label; const l = labelNear(pg, r, r.f.t); return l.text; }

/* the words printed next to a field: to the left on the same line (to the right for checkboxes and radio buttons), or just above */
function labelNear(pg, b, t){
  const others = [...(pg.fields || []), ...pg.regions.filter(isField)].filter(o => Math.abs(o.x - b.x) > 0.5 || Math.abs(o.y - b.y) > 0.5);
  const its = pg.items.filter(it => it.str.trim() && !/^[_\s.]+$/.test(it.str) && !inside(center(it), b));
  const mid = b.y + b.h / 2, onRow = it => Math.abs(it.y + it.h / 2 - mid) < Math.max(b.h, it.h) * 0.6;
  const blocked = (x0, x1) => others.some(o => o.x > x0 && o.x + o.w < x1 && Math.abs(o.y + o.h / 2 - mid) < Math.max(o.h, b.h));
  const run = (start, dir) => { const row = its.filter(onRow).sort((a, c) => a.x - c.x), out = [start]; let k = row.indexOf(start);
    for (;;) { k += dir; const n = row[k]; if (!n) break; const prev = out[dir > 0 ? out.length - 1 : 0], gap = dir > 0 ? n.x - (prev.x + prev.w) : prev.x - (n.x + n.w);
      if (gap > Math.max(6, prev.size * 1.1)) break; if (dir > 0) out.push(n); else out.unshift(n); } return out; };
  const pack = arr => { if (!arr || !arr.length) return null; let s = arr.map(i => i.str).join(' ').replace(/_{2,}.*$/, '').replace(/\s+/g, ' ').trim();
    const req = /\*|\(required\)/i.test(s); s = s.replace(/\(required\)/i, '').replace(/[\s:*]+$/, '').replace(/^[\s*]+/, '').trim();
    const x = Math.min(...arr.map(i => i.x)), y = Math.min(...arr.map(i => i.y)); return s ? {text: s, req, box: {x, y, w: Math.max(...arr.map(i => i.x + i.w)) - x, h: Math.max(...arr.map(i => i.y + i.h)) - y}} : null; };
  const left = () => { const c = its.filter(it => onRow(it) && it.x + it.w <= b.x + 4 && b.x - (it.x + it.w) < 260 && !blocked(it.x + it.w, b.x)).sort((a, c) => (c.x + c.w) - (a.x + a.w))[0]; return c ? pack(run(c, -1)) : null; };
  const right = () => { const c = its.filter(it => onRow(it) && it.x >= b.x + b.w - 4 && it.x - (b.x + b.w) < Math.max(40, b.w * 3) && !blocked(b.x + b.w, it.x)).sort((a, c) => a.x - c.x)[0]; return c ? pack(run(c, 1)) : null; };
  const above = () => { const c = its.filter(it => it.y + it.h <= b.y + 2 && b.y - (it.y + it.h) < Math.max(18, it.size * 1.8) && it.x < b.x + b.w && it.x + it.w > b.x - 4).sort((a, c) => (c.y + c.h) - (a.y + a.h) || a.x - c.x)[0];
    return c ? pack(its.filter(it => Math.abs(it.base - c.base) < 2 && it.x + it.w > b.x - 40 && it.x < b.x + b.w + 40).sort((a, c) => a.x - c.x)) : null; };
  const small = t === 'check' || t === 'radio';
  return (small ? right() || left() : left() || above()) || (small ? above() : right()) || {text: '', req: false, box: null};
}
// the question above a group of radio buttons (the line just above the first button that is not a button's own label)
function questionNear(pg, b){
  const its = pg.items.filter(it => it.str.trim() && it.y + it.h <= b.y + 1 && b.y - (it.y + it.h) < 40 && it.x < b.x + 260 && it.x + it.w > b.x - 60);
  if (!its.length) return {text: '', req: false};
  const base = Math.max(...its.map(i => i.base)), row = pg.items.filter(i => Math.abs(i.base - base) < 2).sort((a, c) => a.x - c.x);
  let s = row.map(i => i.str).join(' ').replace(/\s+/g, ' ').trim(); const req = /\*|\(required\)/i.test(s); s = s.replace(/\(required\)/i, '').replace(/[\s:*]+$/, '').trim(); return {text: s, req};
}
function nameFrom(label, t){
  const w = (label || '').toLowerCase().normalize('NFKD').replace(/[̀-ͯ]/g, '').replace(/\(.*?\)/g, ' ').split(/[^a-z0-9]+/).filter(Boolean).filter((x, i) => i < 1 || !/^(the|a|an|of|your|please|enter)$/.test(x)).slice(0, 5);
  let s = w.join('_').slice(0, 40).replace(/_+$/, ''); if (!s) s = {text: 'text', check: 'check', radio: 'choice', combo: 'dropdown', list: 'list', sig: 'signature', button: 'button'}[t] + '_field'; if (/^\d/.test(s)) s = 'f_' + s; return s;
}
// every field name in the document: name -> [{pi, r (block) or pf (field not in the reading order)}]; radio buttons of one group count once
function fieldNames(){
  const m = new Map(), add = (n, v) => { if (!m.has(n)) m.set(n, []); m.get(n).push(v); };
  state.pages.forEach((pg, pi) => { pg.regions.forEach(r => { if (isField(r) && !r.f.remove) add(r.f.name, {pi, r}); }); pfUnplaced(pg).forEach(pf => add(pf.f.name, {pi, pf})); });
  return m;
}
const fieldKey = v => (v.r || v.pf).f.t === 'radio' ? 'radio:' + (v.r || v.pf).f.name : v.r ? 'r' + v.r.id : 'p' + v.pf.f.src;
function nameClash(name, r){ const list = fieldNames().get(name) || []; return list.find(v => v.r !== r && !(r && r.f.t === 'radio' && (v.r || v.pf).f.t === 'radio')) || null; }
function uniqueName(base, r){ let n = base, k = 2; while (nameClash(n, r) || (taken && taken.has(n))) n = base + '_' + k++; return n; }
let taken = null; // names given out during one bulk run, before they are on the page
function badName(n){ return !n.trim() ? 'Every field needs a name.' : /\./.test(n) ? 'Field names cannot contain a full stop: PDF readers use it to group fields.' : /^\s|\s$/.test(n) ? 'Take out the space at the start or end.' : null; }

/* printed boxes, comb boxes and lines on the page */
function printedBoxes(pg){
  if (pg._boxes) return pg._boxes;
  const H = pg.rules.h, V = pg.rules.v, out = [], tol = 2.5;
  const vAt = (x, y0, y1) => V.some(v => Math.abs(v.x - x) < tol && v.y0 <= y0 + tol && v.y1 >= y1 - tol);
  for (const a of H) for (const c of H) { const d = c.y - a.y; if (d < 6 || d > 240 || Math.abs(a.x0 - c.x0) > tol || Math.abs(a.x1 - c.x1) > tol) continue;
    if (!vAt(a.x0, a.y, c.y) || !vAt(a.x1, a.y, c.y)) continue;
    const b = {x: (a.x0 + c.x0) / 2, y: a.y, w: (a.x1 + c.x1) / 2 - (a.x0 + c.x0) / 2, h: d};
    if (!out.some(o => Math.abs(o.x - b.x) < 1.5 && Math.abs(o.y - b.y) < 1.5 && Math.abs(o.w - b.w) < 1.5 && Math.abs(o.h - b.h) < 1.5)) out.push(b); }
  // a box with a smaller box straight under its top edge and bottom edge is a frame around a row (for example a comb): keep only the smallest
  return pg._boxes = out.filter(b => !out.some(o => o !== b && area(o) < area(b) * 0.97 && o.x >= b.x - 1 && o.x + o.w <= b.x + b.w + 1 && o.y >= b.y - 1 && o.y + o.h <= b.y + b.h + 1 && o.h > b.h * 0.8));
}
function combCount(pg, b){
  const xs = pg.rules.v.filter(v => v.x > b.x + 3 && v.x < b.x + b.w - 3 && v.y0 <= b.y + b.h * 0.3 && v.y1 >= b.y + b.h * 0.7).map(v => v.x).sort((a, c) => a - c);
  const cl = []; xs.forEach(x => { if (!cl.length || x - cl[cl.length - 1] > 1.5) cl.push(x); });
  // boxes drawn one by one, side by side, count too
  const row = printedBoxes(pg).filter(o => o.w > 4 && o.x >= b.x - 2 && o.x + o.w <= b.x + b.w + 2 && Math.abs(o.y - b.y) < 3 && Math.abs(o.h - b.h) < 3);
  if (row.length >= 2) return row.length;
  if (!cl.length) return 0;
  const edges = [b.x, ...cl, b.x + b.w], gaps = edges.slice(1).map((x, i) => x - edges[i]);
  return Math.max(...gaps) / Math.max(0.1, Math.min(...gaps)) < 1.6 ? cl.length + 1 : 0;
}
function textInBox(pg, b){ return pg.items.filter(it => !/^[_\s.]+$/.test(it.str) && inside(center(it), b)); }
// a drawn box: fit it to the printed box or line it was drawn on
function snapBox(pg, box){
  const c = center(box);
  const hit = printedBoxes(pg).filter(o => inside(c, {x: o.x - 3, y: o.y - 3, w: o.w + 6, h: o.h + 6}) && area(o) < area(box) * 4 && area(o) > area(box) * 0.25).sort((a, b) => area(a) - area(b))[0];
  if (hit) { // a comb drawn as separate boxes: take the whole row
    const row = printedBoxes(pg).filter(o => Math.abs(o.y - hit.y) < 2 && Math.abs(o.h - hit.h) < 2 && Math.abs(o.w - hit.w) < 3 && o.x + o.w >= box.x - 2 && o.x <= box.x + box.w + 2);
    if (row.length > 1) { const x0 = Math.min(...row.map(o => o.x)), x1 = Math.max(...row.map(o => o.x + o.w)); return {x: x0, y: hit.y, w: x1 - x0, h: hit.h}; }
    return {x: hit.x, y: hit.y, w: hit.w, h: hit.h}; }
  const ln = pg.rules.h.filter(l => l.y >= box.y + box.h * 0.4 && l.y <= box.y + box.h + 8 && Math.min(l.x1, box.x + box.w) - Math.max(l.x0, box.x) > Math.min(box.w, l.x1 - l.x0) * 0.6).sort((a, b) => Math.abs(a.y - box.y - box.h) - Math.abs(b.y - box.y - box.h))[0];
  if (ln) { const h = Math.max(12, Math.min(22, ln.y - box.y)); return {x: ln.x0, y: ln.y - h, w: ln.x1 - ln.x0, h: h - 0.5}; }
  return null;
}
function guessType(pg, b){
  if (b.w <= 20 && b.h <= 20 && Math.abs(b.w - b.h) < 4) return (pg.rules.c || []).some(o => Math.abs(o.x + o.w / 2 - (b.x + b.w / 2)) < 3 && Math.abs(o.y + o.h / 2 - (b.y + b.h / 2)) < 3) ? 'radio' : 'check';
  const lab = labelNear(pg, b, 'text').text; if (/signature|sign here/i.test(lab) && !/date|print/i.test(lab)) return 'sig';
  return 'text';
}
// make a new field block for a box on the page
function makeField(pg, box, t, opt = {}){
  const b = opt.noSnap ? box : snapBox(pg, box) || box; t = t || guessType(pg, b);
  const f = {t, src: null, name: '', tu: '', label: '', req: false, ro: false, comb: false, max: 0, multi: t === 'text' && b.h > 30, edit: false, msel: false, opts: [], on: t === 'check' ? 'Yes' : '', border: false, remove: false};
  let lab = labelNear(pg, b, t); if (opt.label && !lab.text) lab = {text: opt.label.replace(/[\s:*]+$/, '').trim(), req: /\*/.test(opt.label)}; f.label = lab.text; f.req = lab.req;
  if (t === 'text') { const n = combCount(pg, b); if (n > 1) { f.comb = true; f.max = n; f.multi = false; } }
  if (t === 'radio') { // join a group of radio buttons just above, beside or below; otherwise start one named after the question
    const near = [...pg.regions, ...(opt.more || [])].filter(r => isField(r) && r.f.t === 'radio' && (Math.abs(r.x - b.x) < 6 && Math.abs(r.y - b.y) < 48 || Math.abs(r.y - b.y) < 6 && Math.abs(r.x - b.x) < 220)).sort((a, c) => Math.hypot(a.x - b.x, a.y - b.y) - Math.hypot(c.x - b.x, c.y - b.y))[0];
    f.on = (lab.text || 'Choice').slice(0, 40);
    if (near) { f.name = near.f.name; f.tu = near.f.tu; f.req = near.f.req; f.qlabel = near.f.qlabel; }
    else { const q = questionNear(pg, b); f.qlabel = q.text; f.req = q.req || f.req; f.tu = q.text; f.name = uniqueName(nameFrom(q.text || lab.text, t), null); }
    let k = 2; const ons = [...pg.regions, ...(opt.more || [])].filter(r => isField(r) && r.f.t === 'radio' && r.f.name === f.name).map(r => r.f.on); const base = f.on; while (ons.includes(f.on)) f.on = base + ' ' + k++;
  } else { f.tu = lab.text; f.name = uniqueName(nameFrom(lab.text, t), null); }
  if (t === 'sig' && f.tu && !/sign/i.test(f.tu)) f.tu = 'Signature: ' + f.tu;
  return {id: uid++, x: b.x, y: b.y, w: b.w, h: b.h, kind: 'field', text: '', alt: '', deco: false, skip: false, note: opt.note || 'A new form field.', f};
}
// put field blocks in the reading order right after the words that label them
function placeFields(pg, fields){
  const ids = new Set(fields.map(r => r.id)); pg.regions = pg.regions.filter(r => !ids.has(r.id));
  const sorted = fields.slice().sort((a, b) => a.y - b.y || a.x - b.x);
  for (const r of sorted) {
    const lab = r.f.t === 'radio' && r.f.qlabel ? questionNear(pg, r) : null, L = labelNear(pg, r, r.f.t), lb = L.box;
    let host = -1;
    if (lb) host = pg.regions.findIndex(x => !x.skip && !isField(x) && inShape(center(lb), x));
    if (host < 0) host = pg.regions.findIndex(x => !x.skip && !isField(x) && x.y > r.y + r.h / 2) - 1; // the block just above it
    let j = host + 1;
    if (host < 0 && !pg.regions.some(x => !x.skip && !isField(x) && x.y > r.y + r.h / 2)) j = pg.regions.filter(x => !x.skip).length; // below everything
    else if (host < 0) j = 0;
    while (j < pg.regions.length && isField(pg.regions[j]) && (pg.regions[j].y < r.y - 2 || Math.abs(pg.regions[j].y - r.y) <= 2 && pg.regions[j].x < r.x)) j++;
    pg.regions.splice(j, 0, r);
    void lab;
  }
}
// find fields on a printed (flat) form: blanks, boxes, comb boxes, checkboxes, circles and lines of underscores
function findFields(pg){
  const have = [...(pg.fields || []), ...pg.regions.filter(isField)];
  const free = b => !have.some(o => overlapArea(o, b) > Math.min(area(o), area(b)) * 0.3) && !pg.regions.some(r => r.kind === 'table' && !r.skip && inShape(center(b), r));
  const out = [], pushL = (b, label) => { if (!free(b) || out.some(o => overlapArea(o, b) > Math.min(area(o), area(b)) * 0.3)) return; out.push(makeField(pg, b, null, {noSnap: true, more: out, label, note: 'Found by Find form fields. Check its type, name and tooltip.'})); }, push = (b, t) => { if (!free(b) || out.some(o => overlapArea(o, b) > Math.min(area(o), area(b)) * 0.3)) return; const r = makeField(pg, b, t, {noSnap: true, more: out, note: 'Found by Find form fields. Check its type, name and tooltip.'}); out.push(r); };
  const boxes = printedBoxes(pg).filter(b => !textInBox(pg, b).length);
  // side-by-side boxes of one size are one comb field
  const used = new Set();
  boxes.slice().sort((a, b) => a.y - b.y || a.x - b.x).forEach(b => { if (used.has(b) || b.w > 40) return;
    const row = [b]; for (;;) { const l = row[row.length - 1], n = boxes.find(o => !used.has(o) && o !== l && !row.includes(o) && Math.abs(o.y - l.y) < 1.5 && Math.abs(o.h - l.h) < 1.5 && Math.abs(o.w - l.w) < 2 && o.x - (l.x + l.w) > -2 && o.x - (l.x + l.w) < 4); if (!n) break; row.push(n); }
    if (row.length >= 2) { row.forEach(o => used.add(o)); const x0 = row[0].x, x1 = row[row.length - 1].x + row[row.length - 1].w; const r = {x: x0, y: b.y, w: x1 - x0, h: b.h};
      if (free(r)) { const fr = makeField(pg, r, 'text', {noSnap: true, more: out, note: 'Found by Find form fields. Check its type, name and tooltip.'}); fr.f.comb = true; fr.f.max = row.length; fr.f.multi = false; out.push(fr); } } });
  for (const b of boxes) { if (used.has(b)) continue;
    if (b.w <= 20 && b.h <= 20 && Math.abs(b.w - b.h) < 4) push(b, 'check');
    else if (b.w >= 30 && b.h >= 10) push(b, b.h > 30 ? 'text' : guessType(pg, b)); }
  for (const c of pg.rules.c || []) if (!textInBox(pg, c).length) push(c, 'radio');
  // blank lines to write on
  const inBox = l => printedBoxes(pg).some(b => l.y >= b.y - 2 && l.y <= b.y + b.h + 2 && l.x0 >= b.x - 2 && l.x1 <= b.x + b.w + 2);
  for (const l of pg.rules.h) { const w = l.x1 - l.x0; if (w < 36 || w > pg.w * 0.8 || inBox(l)) continue;
    const h = Math.max(13, Math.min(20, state.body * 1.6)), b = {x: l.x0, y: l.y - h, w, h: h - 0.5};
    if (pg.items.some(it => it.str.trim() && !/^[_\s]+$/.test(it.str) && it.y + it.h > l.y - h * 0.8 && it.y + it.h <= l.y + 2 && Math.min(it.x + it.w, l.x1) - Math.max(it.x, l.x0) > Math.min(it.w, w) * 0.3)) continue; // text written on the line: it is an underline
    if (!labelNear(pg, b, 'text').text) continue;
    push(b, guessType(pg, b)); }
  for (const it of pg.items) { const m = [...it.str.matchAll(/_{4,}/g)]; for (const g of m) { const per = it.w / Math.max(1, it.str.length), x = it.x + per * g.index, w = per * g[0].length;
    const rest = (it.str.slice(0, g.index).trim() || it.str.slice(g.index + g[0].length).trim()).replace(/_{2,}/g, ' ').trim();
    pushL({x, y: it.y, w, h: it.h * 0.95}, rest); } }
  return out;
}
function addFields(pg, list){ if (!list.length) return; pg.regions.push(...list); placeFields(pg, list); }
function addPdfField(src){
  const pg = cur(), pf = (pg.fields || []).find(x => x.f.src === src); if (!pf) return;
  commit('Added a form field to the reading order'); const r = fieldRegion(pf); r.f.label = labelNear(pg, r, r.f.t).text; addFields(pg, [r]); state.sel = r.id; render();
  say('Form field added to the reading order.');
}
function addPdfFields(pi){
  const pg = state.pages[pi], list = pfUnplaced(pg).map(pf => fieldRegion(pf)); if (!list.length) return 0;
  list.forEach(r => r.f.label = labelNear(pg, r, r.f.t).text); addFields(pg, list); return list.length;
}
function addDrawnField(box){
  const pg = cur(); commit('Added a form field');
  const r = makeField(pg, box); addFields(pg, [r]); state.sel = r.id; render();
  say(`${FTYPES[r.f.t]} added${r.f.tu ? ': ' + r.f.tu : ''}.`);
}
function addFieldAt(pt){ // a click with the Form field tool: make a field from the printed box or line under the pointer
  const pg = cur(), b = snapBox(pg, {x: pt[0] - 4, y: pt[1] - 4, w: 8, h: 8}) || snapBox(pg, {x: pt[0] - 30, y: pt[1] - 10, w: 60, h: 12});
  if (!b) { say('No printed box or line there. Drag a box where the field should go.'); return; }
  addDrawnField(b);
}
function syncRadio(r, fn){ // a change to a radio button's group settings applies to every button in the group
  state.pages.forEach(pg => pg.regions.forEach(x => { if (x !== r && isField(x) && x.f.t === 'radio' && x.f.name === r.f.name) fn(x.f); })); fn(r.f);
}
function fieldIssues(r, pg, names){
  const f = r.f, out = []; if (f.remove) return out;
  if (!(f.tu || '').trim()) out.push({sev: 'err', text: 'has no tooltip, so screen readers cannot say what it is for', fix: 'tu'});
  const bad = badName(f.name || ''); if (bad && !(f.src && !/^\s*$/.test(f.name) && !/^\s|\s$/.test(f.name))) out.push({sev: 'err', text: bad.replace(/\.$/, ''), fix: 'name'});
  const same = (names.get(f.name) || []).filter(v => fieldKey(v) !== fieldKey({r}));
  if (f.name && same.length) out.push({sev: 'err', text: `has the same name as another field (${same.map(v => 'page ' + (v.pi + 1)).join(', ')}): names must be unique`, fix: 'name'});
  if (f.t === 'text' && f.comb && !(f.max > 1)) out.push({sev: 'err', text: 'is a comb field with no character limit', fix: 'max'});
  if (f.t === 'text' && f.comb) { const n = combCount(pg, r); if (n > 1 && n !== f.max) out.push({sev: 'warn', text: `has ${f.max} comb boxes, but ${n} boxes are printed`, fix: 'max'}); }
  if ((f.t === 'combo' || f.t === 'list') && !(f.opts || []).length) out.push({sev: 'err', text: 'has no choices', fix: 'opts'});
  if (f.t === 'radio') { const grp = []; state.pages.forEach(p => p.regions.forEach(x => { if (isField(x) && !x.f.remove && x.f.t === 'radio' && x.f.name === f.name) grp.push(x); }));
    if (grp.length === 1) out.push({sev: 'warn', text: 'is a radio button on its own: a group needs two or more choices', fix: 'name'});
    if (!(f.on || '').trim()) out.push({sev: 'err', text: 'has no choice value', fix: 'on'});
    else if (grp.filter(x => x.f.on === f.on).length > 1) out.push({sev: 'err', text: `has the same choice value ("${f.on}") as another button in its group`, fix: 'on'}); }
  if ((f.tu || '').trim() && /^[A-Za-z]+[_\d]\w*$/.test(f.tu.trim()) && f.tu.trim() === f.name) out.push({sev: 'warn', text: 'has a tooltip that looks like a field name, not words', fix: 'tu'});
  const lab = f.t === 'radio' ? questionNear(pg, r) : labelNear(pg, r, f.t);
  if (lab.req && !f.req) out.push({sev: 'tip', text: 'is labelled as required (*) but set to optional', fix: 'req'});
  return out;
}
/* side panel for a field block */
function fieldPanel(r){
  const f = r.f, pg = cur(), lab = f.t === 'radio' ? (f.qlabel || questionNear(pg, r).text) : fieldLabelOf(pg, r), clash = nameClash(f.name, r), bad = badName(f.name);
  const pt = v => Math.round(v * 10) / 10;
  return `<h2>Form field: ${esc(FTYPES[f.t])}</h2>
    ${r.note ? `<p class="hint">${esc(r.note)}</p>` : ''}
    <div><label for="fType">Field type</label><select id="fType">${Object.entries(FTYPES).filter(([k]) => k !== 'button' || f.t === 'button').map(([k, v]) => `<option value="${k}"${k === f.t ? ' selected' : ''}>${v}</option>`).join('')}</select></div>
    <div><label for="fName">${f.t === 'radio' ? 'Group name (unique ID, shared by the buttons in this group)' : 'Field name (unique ID)'}</label><input type="text" id="fName" spellcheck="false" autocomplete="off" value="${esc(f.name)}" aria-describedby="fNameMsg">
      <p class="hint ${clash || bad ? 'bad' : ''}" id="fNameMsg" role="status">${esc(bad || (clash ? `Page ${clash.pi + 1} already has a field called this. Names must be unique.` : 'Unique. Data from the form is saved under this name.'))}</p>
      <div class="row"><button type="button" class="sm" id="fNameLab"${lab ? '' : ' disabled'}>Name it from the label</button></div></div>
    <div><label for="fTu">${f.t === 'radio' ? 'Tooltip for the group (the question screen readers say)' : 'Tooltip (what screen readers say)'}</label><textarea id="fTu" rows="2">${esc(f.tu)}</textarea>
      ${lab ? `<div class="row"><button type="button" class="sm" id="fUseLab">Use the label: "${esc(lab.slice(0, 60))}"</button></div>` : '<p class="hint">No label found next to this field. Type what it is for, like "Date of birth, month, day and year".</p>'}
</div>
    ${f.t === 'radio' ? `<div><label for="fOn">This button's choice</label><input type="text" id="fOn" value="${esc(f.on)}">
      <p class="hint">Screen readers say it with the group's question, like "Do you have a card? Yes". Each button in a group needs its own choice.</p></div>` : ''}
    <fieldset class="rangeBox"><legend>Answer</legend>
      <label class="chk"><input type="radio" name="fReq" value="req"${f.req ? ' checked' : ''}> Required</label>
      <label class="chk"><input type="radio" name="fReq" value="opt"${f.req ? '' : ' checked'}> Optional</label></fieldset>
    <label class="chk"><input type="checkbox" id="fRo"${f.ro ? ' checked' : ''}> Read only (people can see it but not change it)</label>
    ${f.t === 'text' ? `<label class="chk"><input type="checkbox" id="fMulti"${f.multi ? ' checked' : ''}${f.comb ? ' disabled' : ''}> Several lines of text</label>
      <div><label for="fMax">Character limit</label><input type="number" id="fMax" min="0" max="9999" value="${f.max || 0}" style="width:7em"><p class="hint">0 means no limit.</p></div>
      <label class="chk"><input type="checkbox" id="fComb"${f.comb ? ' checked' : ''}> Comb: spread the characters evenly, one per box</label>
      <div class="row"><button type="button" class="sm" id="fCount">Count the printed boxes</button><span class="hint" id="fCountMsg" role="status"></span></div>
      <p class="hint">A comb field has exactly as many characters as the character limit, like 9 boxes for a 9-digit number.</p>` : ''}
    ${f.t === 'check' ? `<div><label for="fOn">Value when checked</label><input type="text" id="fOn" value="${esc(f.on || 'Yes')}"></div>` : ''}
    ${f.t === 'combo' || f.t === 'list' ? `<div><label for="fOpts">Choices, one per line</label><textarea id="fOpts" rows="5">${esc((f.opts || []).map(o => o.e && o.e !== o.d ? o.d + ' | ' + o.e : o.d).join('\n'))}</textarea>
      <p class="hint">To save a different value than the one shown, write "Shown text | saved value".</p></div>
      ${f.t === 'combo' ? `<label class="chk"><input type="checkbox" id="fEdit"${f.edit ? ' checked' : ''}> People can type their own answer too</label>` : `<label class="chk"><input type="checkbox" id="fMsel"${f.msel ? ' checked' : ''}> People can pick more than one</label>`}` : ''}
    <details class="fpos"><summary>Size and position</summary>
      <div class="row" style="flex-wrap:wrap;gap:8px">${[['fX', 'Left', r.x], ['fY', 'Top', r.y], ['fW', 'Width', r.w], ['fH', 'Height', r.h]].map(([id, l, v]) => `<div><label for="${id}">${l} (pt)</label><input type="number" id="${id}" step="0.5" value="${pt(v)}" style="width:6.5em"></div>`).join('')}</div>
      <div class="row"><button type="button" class="sm" id="fSnap">Fit to the printed box or line</button></div></details>
    ${!f.src ? `<label class="chk"><input type="checkbox" id="fBorder"${f.border ? ' checked' : ''}> Draw a border around it (for a field with no printed box)</label>` : ''}
    ${f.src ? `<label class="chk"><input type="checkbox" id="fRemove"${f.remove ? ' checked' : ''}> Remove this field from the PDF</label>` : ''}
    <div class="row"><button type="button" id="dDel">${f.src ? 'Take out of the reading order' : 'Delete field'}</button><button type="button" id="fAll">All form fields…</button></div>`;
}
let fieldFirst = null; // one undo step for each round of typing in one box
function fieldEdit(r, label, fn, quiet){
  if (fieldFirst !== label) { commit(label); fieldFirst = label; }
  fn(r.f); state.keepDetail = true; render(); state.keepDetail = false;
  if (!quiet) renderDetailField(r);
}
function renderDetailField(r){ const a = document.activeElement, id = a && a.id, s = a && a.selectionStart, e = a && a.selectionEnd; renderDetail(); const b = id && document.getElementById(id); if (b) { b.focus(); try { if (s !== null && s !== undefined) b.setSelectionRange(s, e); } catch {} } }
function wireFieldPanel(r){
  const f = r.f, pg = cur(), on = (id, ev, fn) => { const el = $('#' + id); if (el) el.addEventListener(ev, fn); };
  fieldFirst = null;
  on('fType', 'change', e => { const t = e.target.value; fieldEdit(r, 'Changed field type to ' + FTYPES[t], f => { const was = f.t; f.t = t;
    if (t === 'check' && !f.on) f.on = 'Yes'; if (t === 'radio') { f.on = (fieldLabelOf(pg, r) || 'Choice').slice(0, 40); }
    if (t !== 'text') { f.comb = false; } if ((t === 'combo' || t === 'list') && !(f.opts || []).length) f.opts = [{d: 'Choice 1', e: 'Choice 1'}, {d: 'Choice 2', e: 'Choice 2'}];
    if (was === 'radio' || t === 'radio') f.name = uniqueName(f.name, r); }); });
  on('fName', 'input', e => { const v = e.target.value, old = f.name; fieldEdit(r, 'Renamed a form field', () => { if (f.t === 'radio') syncRadio(r, x => { if (x.name === old) x.name = v; }); else f.name = v; }, true);
    const c = nameClash(v, r), bad = badName(v), m = $('#fNameMsg'); m.textContent = bad || (c ? `Page ${c.pi + 1} already has a field called this. Names must be unique.` : 'Unique. Data from the form is saved under this name.'); m.classList.toggle('bad', !!(c || bad)); });
  on('fName', 'blur', () => { fieldFirst = null; });
  on('fNameLab', 'click', () => { const lab = f.t === 'radio' ? (f.qlabel || questionNear(pg, r).text) : fieldLabelOf(pg, r); const n = uniqueName(nameFrom(lab, f.t), r), old = f.name; fieldFirst = null; fieldEdit(r, 'Named a field from its label', () => { if (f.t === 'radio') syncRadio(r, x => { if (x.name === old) x.name = n; }); else f.name = n; }); });
  on('fTu', 'input', e => { const v = e.target.value; fieldEdit(r, 'Edited a field tooltip', () => { if (f.t === 'radio') syncRadio(r, x => x.tu = v); else f.tu = v; }, true); });
  on('fTu', 'blur', () => { fieldFirst = null; });
  on('fUseLab', 'click', () => { const lab = f.t === 'radio' ? (f.qlabel || questionNear(pg, r).text) : fieldLabelOf(pg, r); fieldFirst = null; fieldEdit(r, 'Tooltip from the label', () => { if (f.t === 'radio') syncRadio(r, x => x.tu = lab); else f.tu = lab; }); });
  on('fOn', 'input', e => { const v = e.target.value; fieldEdit(r, 'Changed a choice value', () => f.on = v, true); });
  on('fOn', 'blur', () => { fieldFirst = null; });
  document.querySelectorAll('input[name=fReq]').forEach(x => x.addEventListener('change', e => { const req = e.target.value === 'req'; fieldFirst = null; fieldEdit(r, req ? 'Made a field required' : 'Made a field optional', () => { if (f.t === 'radio') syncRadio(r, x => x.req = req); else f.req = req; }); }));
  on('fRo', 'change', e => { const v = e.target.checked; fieldFirst = null; fieldEdit(r, v ? 'Made a field read only' : 'Made a field editable', () => { if (f.t === 'radio') syncRadio(r, x => x.ro = v); else f.ro = v; }); });
  on('fMulti', 'change', e => { fieldFirst = null; fieldEdit(r, 'Changed lines of text', () => f.multi = e.target.checked); });
  on('fMax', 'input', e => { const v = Math.max(0, Math.min(9999, parseInt(e.target.value) || 0)); fieldEdit(r, 'Changed the character limit', () => f.max = v, true); });
  on('fMax', 'blur', () => { fieldFirst = null; });
  on('fComb', 'change', e => { const v = e.target.checked; fieldFirst = null; fieldEdit(r, v ? 'Made a comb field' : 'Turned off comb', () => { f.comb = v; if (v) { f.multi = false; if (!(f.max > 1)) f.max = combCount(pg, r) || f.max; } }); });
  on('fCount', 'click', () => { const n = combCount(pg, r); if (n > 1) { fieldFirst = null; fieldEdit(r, 'Set comb boxes from the page', () => { f.comb = true; f.max = n; f.multi = false; }); $('#fCountMsg').textContent = `${n} boxes found. Comb is on with a limit of ${n}.`; }
    else $('#fCountMsg').textContent = 'No row of printed boxes found inside this field. Fit it to the boxes first, or type the number in Character limit.'; });
  on('fOpts', 'input', e => { const v = e.target.value; fieldEdit(r, 'Edited the choices', () => f.opts = v.split('\n').map(l => l.trim()).filter(Boolean).map(l => { const [d, x] = l.split('|').map(s => s.trim()); return {d, e: x || d}; }), true); });
  on('fOpts', 'blur', () => { fieldFirst = null; });
  on('fEdit', 'change', e => { fieldFirst = null; fieldEdit(r, 'Changed typing in a dropdown', () => f.edit = e.target.checked); });
  on('fMsel', 'change', e => { fieldFirst = null; fieldEdit(r, 'Changed multiple choice', () => f.msel = e.target.checked); });
  for (const [id, k] of [['fX', 'x'], ['fY', 'y'], ['fW', 'w'], ['fH', 'h']]) { on(id, 'input', e => { const v = parseFloat(e.target.value); if (!isFinite(v) || (k === 'w' || k === 'h') && v < 2) return; fieldEdit(r, 'Moved a form field', () => r[k] = v, true); }); on(id, 'blur', () => { fieldFirst = null; }); }
  on('fSnap', 'click', () => { const b = snapBox(pg, r); if (!b) { say('No printed box or line found under this field.'); return; } fieldFirst = null; fieldEdit(r, 'Fitted a field to the page', () => { Object.assign(r, {x: b.x, y: b.y, w: b.w, h: b.h}); if (f.t === 'text') { const n = combCount(pg, r); if (n > 1) { f.comb = true; f.max = n; f.multi = false; } } }); });
  on('fBorder', 'change', e => { fieldFirst = null; fieldEdit(r, 'Changed a field border', () => f.border = e.target.checked); });
  on('fRemove', 'change', e => { fieldFirst = null; fieldEdit(r, e.target.checked ? 'Removed a field from the PDF' : 'Kept a field in the PDF', () => f.remove = e.target.checked); });
  on('fAll', 'click', () => openForms());
}

/* Form fields window: find fields on flat forms, and see and fix every field in one list */
function openForms(){
  const dlg = $('#formDlg'); formRows(); if (!dlg.open) dlg.showModal();
}
function formRows(){
  const names = fieldNames(), rows = [];
  state.pages.forEach((pg, pi) => { pg.regions.forEach(r => { if (isField(r)) rows.push({pi, r, is: fieldIssues(r, pg, names)}); }); pfUnplaced(pg).forEach(pf => rows.push({pi, pf})); });
  const nf = rows.length, bad = rows.filter(x => x.pf || (x.is || []).some(i => i.sev === 'err')).length;
  $('#formSum').textContent = !nf ? 'No form fields yet. Find them on the page, or draw them with the Form field tool (F).' : `${nf} field${nf > 1 ? 's' : ''}. ` + (bad ? `${bad} need${bad > 1 ? '' : 's'} fixing.` : 'Every field has a unique name and a tooltip.');
  $('#formList').innerHTML = rows.map((x, k) => { if (x.pf) return `<tr class="bad"><td>${x.pi + 1}</td><td>${esc(FTYPES[x.pf.f.t])}</td><td>${esc(x.pf.f.name)}</td><td colspan="2"><em>From the PDF, not in the reading order yet.</em></td><td><button type="button" class="sm" data-fadd="${x.pi}">Add page ${x.pi + 1}'s fields</button></td></tr>`;
    const f = x.r.f, iss = x.is.filter(i => i.sev !== 'tip');
    return `<tr class="${f.remove ? 'off' : iss.some(i => i.sev === 'err') ? 'bad' : ''}"><td>${x.pi + 1}</td><td>${esc(FTYPES[f.t])}${f.t === 'radio' ? ': ' + esc(f.on) : ''}${f.comb ? ` (comb ${f.max})` : ''}${f.remove ? ' <em>(removed)</em>' : ''}</td>
      <td><input type="text" data-fk="${k}" data-fp="name" aria-label="Field name, page ${x.pi + 1}" value="${esc(f.name)}" spellcheck="false"></td>
      <td><input type="text" data-fk="${k}" data-fp="tu" aria-label="Tooltip, page ${x.pi + 1}" value="${esc(f.tu)}"></td>
      <td><select data-fk="${k}" data-fp="req" aria-label="Required or optional, page ${x.pi + 1}"><option value="1"${f.req ? ' selected' : ''}>Required</option><option value="0"${f.req ? '' : ' selected'}>Optional</option></select></td>
      <td><button type="button" class="sm" data-fgo="${k}">Go</button>${iss.length ? `<div class="hint ${iss.some(i => i.sev === 'err') ? 'bad' : ''}">${iss.map(i => esc(i.text)).join('; ')}</div>` : ''}</td></tr>`; }).join('');
  formRows.rows = rows;
}
$('#formList').addEventListener('change', e => { const el = e.target.closest('[data-fk]'); if (!el) return; const x = formRows.rows[+el.dataset.fk]; if (!x || !x.r) return; const r = x.r, p = el.dataset.fp, v = el.value;
  commit(p === 'name' ? 'Renamed a form field' : p === 'tu' ? 'Edited a field tooltip' : 'Changed required or optional');
  const set = f => { if (p === 'name') f.name = v; else if (p === 'tu') f.tu = v; else f.req = v === '1'; };
  if (r.f.t === 'radio') { const old = r.f.name; syncRadio(r, f => { if (p !== 'name' || f.name === old) set(f); }); } else set(r.f);
  render(); formRows(); const again = $(`#formList [data-fk="${el.dataset.fk}"][data-fp="${p}"]`); if (again) again.focus(); });
$('#formList').addEventListener('click', e => { const g = e.target.closest('[data-fgo]'), a = e.target.closest('[data-fadd]');
  if (g) { const x = formRows.rows[+g.dataset.fgo]; $('#formDlg').close(); jumpTo(x.pi, x.r.id); }
  if (a) { const pi = +a.dataset.fadd; commit('Added form fields to the reading order'); const n = addPdfFields(pi); render(); formRows(); say(`${n} field${n === 1 ? '' : 's'} added to the reading order on page ${pi + 1}.`); } });
$('#formFind').onclick = () => {
  const all = $('#formScope').value === 'all', pages = all ? state.pages : [cur()];
  commit(all ? 'Found form fields on all pages' : 'Found form fields'); let n = 0, m = 0;
  taken = new Set();
  pages.forEach(pg => { if (pg.slide || pg.docx) return; m += addPdfFields(state.pages.indexOf(pg)); const list = findFields(pg); list.forEach(r => taken.add(r.f.name)); addFields(pg, list); n += list.length; });
  taken = null;
  render(); formRows();
  $('#formMsg').textContent = n || m ? `${n ? `Found ${n} new field${n > 1 ? 's' : ''}.` : ''}${m ? ` ${m} field${m > 1 ? 's' : ''} already in the PDF added to the reading order.` : ''} Check each one: its type, name, tooltip and whether it is required. Undo takes them all away.`.trim()
    : 'No new fields found. Draw any that are missing with the Form field tool (F): drag a box, or click a printed box or line.';
};
$('#formFix').onclick = () => { // fill every empty tooltip from its label, and give unnamed or clashing fields a name from their label
  commit('Filled in field names and tooltips'); let t = 0, nn = 0; taken = new Set();
  state.pages.forEach(pg => pg.regions.forEach(r => { if (!isField(r) || r.f.remove) return; const f = r.f, lab = f.t === 'radio' ? (f.qlabel || questionNear(pg, r).text) : fieldLabelOf(pg, r);
    if (!(f.tu || '').trim() && lab) { if (f.t === 'radio') syncRadio(r, x => x.tu = lab); else f.tu = lab; t++; }
    if (f.t !== 'radio' && (!f.name || badName(f.name) || nameClash(f.name, r) || taken.has(f.name))) { f.name = uniqueName(nameFrom(lab, f.t), r); nn++; }
    taken.add(f.name); }));
  taken = null; render(); formRows();
  $('#formMsg').textContent = t || nn ? `${t ? `${t} tooltip${t > 1 ? 's' : ''} filled in from the labels. ` : ''}${nn ? `${nn} field${nn > 1 ? 's' : ''} renamed so every name is unique.` : ''}` : 'Nothing to fill in: every field already has a tooltip and a unique name.';
};
$('#formClose').onclick = () => $('#formDlg').close();
$('#formsBtn').onclick = openForms;

function fieldTag(r){ const f = r.f; return FSHORT[f.t] + (f.comb && f.max ? ' ×' + f.max : '') + (f.req ? ' *' : '') + (f.remove ? ' · removed' : !(f.tu || '').trim() ? ' · needs tooltip' : ''); }
function fieldMarks(r){ const f = r.f; if (f.t !== 'text' || !f.comb || !(f.max > 1) || f.max > 60) return '';
  let d = ''; for (let i = 1; i < f.max; i++) { const x = r.x + r.w * i / f.max; d += `M${x.toFixed(2)} ${r.y}v${r.h}`; } return `<path class="comb" d="${d}"></path>`; }
function pfMarks(pg){ if (state.ordering) return ''; return pfUnplaced(pg).map(pf => `<g class="pf" data-pf="${pf.f.src}"><title>${esc(FTYPES[pf.f.t] + ' "' + pf.f.name + '" from the PDF. Not in the reading order yet: click to add it.')}</title><rect x="${pf.x}" y="${pf.y}" width="${pf.w}" height="${pf.h}"></rect></g>`).join(''); }
function readyIssues(){
  const out = [], P = n => (state.slides ? 'Slide ' : 'Page ') + (n + 1), fnames = fieldNames();
  const hs = [];
  state.pages.forEach((pg, i) => {
    const live = pg.regions.filter(r => !r.skip);
    if (pg.scanned && !pg.ocrd) out.push({sev: 'err', text: `${P(i)} is a scanned picture with no text yet. Run Read text (OCR).`, go: () => showPage(i).then(() => $('#ocrBtn').click()), btn: 'Read text'});
    else if (!live.length) out.push({sev: 'warn', text: `${P(i)} has no blocks yet.`, go: () => showPage(i)});
    pg.regions.forEach(r => {
      if (r.skip) return;
      if (r.kind === 'img' && !r.deco && !(r.alt || '').trim()) out.push({sev: 'err', text: `${P(i)}: an image has no alt text.`, go: () => jumpTo(i, r.id).then(() => $('#dAlt')?.focus())});
      if (r.kind === 'table' && !(r.grid || []).some(row => row.some(c => c.h))) out.push({sev: 'err', text: `${P(i)}: a table has no header cells.`, go: () => jumpTo(i, r.id), btn: 'Show'});
      else if (r.kind === 'table' && !(r.desc || '').trim()) out.push({sev: 'tip', text: `${P(i)}: a table has no description (Word's table alt text).`, go: () => jumpTo(i, r.id)});
      if (r.kind === 'math' && !r.latex) out.push({sev: 'warn', text: `${P(i)}: a formula isn't checked yet.`, go: () => jumpTo(i, r.id)});
      if (/^h\d$/.test(r.kind)) hs.push({lv: +r.kind[1], i, id: r.id});
      if (isField(r)) fieldIssues(r, pg, fnames).forEach(x => out.push({sev: x.sev, text: `${P(i)}: ${r.f.t === 'radio' ? 'radio button "' + (r.f.on || '') + '" in ' : 'field '}"${r.f.name || FTYPES[r.f.t]}" ${x.text}.`, go: () => jumpTo(i, r.id).then(() => $({tu: '#fTu', name: '#fName', max: '#fMax', opts: '#fOpts', on: '#fOn', req: 'input[name=fReq]'}[x.fix])?.focus())}));
    });
    const un = pfUnplaced(pg).length;
    if (un) out.push({sev: 'err', text: `${P(i)}: ${un} form field${un > 1 ? 's' : ''} from the PDF ${un > 1 ? 'are' : 'is'} not in the reading order.`, go: () => { commit('Added form fields to the reading order'); addPdfFields(i); showPage(i); }, btn: 'Add'});
  });
  if (state.pages.some(pg => pg.regions.some(r => !r.skip)) && !hs.length) out.push({sev: 'err', text: 'No headings yet. Screen reader users move around by headings.'});
  if (hs.length && hs[0].lv !== 1) out.push({sev: 'warn', text: `The first heading (${P(hs[0].i).toLowerCase()}) is Heading ${hs[0].lv}, not Heading 1.`, go: () => jumpTo(hs[0].i, hs[0].id)});
  for (let k = 1; k < hs.length; k++) if (hs[k].lv > hs[k - 1].lv + 1) { const h = hs[k]; out.push({sev: 'warn', text: `${P(h.i)}: Heading ${hs[k - 1].lv} is followed by Heading ${h.lv}, skipping a level.`, go: () => jumpTo(h.i, h.id)}); }
  try { const n = ocrPages().reduce((a, pi) => a + ocrFlagged(state.pages[pi]).length, 0);
    if (n) out.push({sev: 'warn', text: `${n} word${n > 1 ? 's' : ''} OCR may have misread ${n > 1 ? 'are' : 'is'} not checked.`, go: () => $('#verifyBtn').click(), btn: 'Verify'}); } catch {}
  const rank = {err: 0, warn: 1, tip: 2}; return out.sort((a, b) => rank[a.sev] - rank[b.sev]);
}
function readyCheck(){
  const card = $('#readyCard'); if (!card || !state.doc) return;
  const all = readyIssues(), errs = all.filter(x => x.sev === 'err').length, warns = all.filter(x => x.sev === 'warn').length, tips = all.length - errs - warns;
  const b = $('#readyBadge');
  b.className = 'rbadge' + (errs ? '' : warns ? ' warn' : ' ok');
  b.textContent = errs ? `${errs} to fix` : warns ? `${warns} to check` : 'Ready';
  $('#readySum').textContent = !all.length ? 'Everything checks out. Export when you\'re ready.' :
    [errs && `${errs} thing${errs > 1 ? 's' : ''} to fix`, warns && `${warns} to check`, tips && `${tips} suggestion${tips > 1 ? 's' : ''}`].filter(Boolean).join(', ') + '.';
  const shown = readyAll ? all : all.slice(0, 6);
  readyGo = shown;
  $('#readyList').innerHTML = shown.map((x, k) => `<li><span class="dot ${x.sev === 'err' ? '' : 'd-' + x.sev}" aria-hidden="true"></span><span class="rt"><span class="sr">${x.sev === 'err' ? 'Fix: ' : x.sev === 'warn' ? 'Check: ' : 'Suggestion: '}</span>${esc(x.text)}</span>${x.go ? `<button type="button" class="ghost" data-rgo="${k}">${esc(x.btn || 'Go')}</button>` : ''}</li>`).join('');
  $('#readyMore').hidden = all.length <= 6; $('#readyMore').textContent = readyAll ? 'Show fewer' : `Show all ${all.length}`;
}
let readyGo = [];
$('#readyList').addEventListener('click', e => { const b = e.target.closest('[data-rgo]'); if (b) readyGo[+b.dataset.rgo]?.go?.(); });
$('#readyMore').onclick = () => { readyAll = !readyAll; readyCheck(); };

/* Welcome tour: a few pointers the first time a file is open; replay it from Help */
const TOUR = [
  {q: '#tagPage', t: 'Start with Auto tag', b: 'Auto tag finds the headings, paragraphs, lists, tables and pictures on the page. The arrow next to it can tag every page at once.'},
  {q: '#toolbar .grp.seg:nth-of-type(2), [data-mode=select]', t: 'Fix things by hand', b: 'Select, Draw box, Cut shape and Click to order let you change blocks and the reading order yourself. Right-click a block to change its type.'},
  {q: '#side', t: 'The side panel', b: 'Select a block to edit its type, text, alt text and language here. With nothing selected, it shows the reading order.'},
  {q: '#readyCard', t: 'Ready to export', b: 'This list shows what still needs fixing, like missing alt text or skipped headings. Press Go to jump straight to each one.'},
  {q: '[data-view=word]', t: 'See it as Word will', b: 'Word view shows the finished document, with style names and missing alt text marked. Press W to swap views.'},
  {q: '#exportBtn', t: 'Export', b: 'Create the accessible Word document or tagged PDF. Your work is saved as you go, so you can stop and come back.'},
  {q: '#helpBtn', t: 'Help is here', b: 'The user manual explains every feature. Settings let you change shortcuts, light or dark mode and text size. You can replay this tour from Help too.'},
];
let tourI = -1, tourBack = null;
const tourDone = () => { try { return localStorage.getItem('pdf2word:tour') === 'done'; } catch { return true; } };
function startTour(){
  if (!state.doc) { say('Open a file first, then start the tour from Help.'); return; }
  if (document.querySelector('dialog[open]')) return;
  tourBack = document.activeElement; tourI = 0; tourShow();
}
function tourEnd(){
  tourI = -1; try { localStorage.setItem('pdf2word:tour', 'done'); } catch {}
  $('#tourDim').hidden = true; try { $('#tour').hidePopover(); } catch {}
  removeEventListener('resize', tourShow); tourBack?.focus?.();
}
function tourShow(){
  if (tourI < 0) return;
  const st = TOUR[tourI], el = [...document.querySelectorAll(st.q)].find(x => x.offsetParent) || $('#toolbar');
  if (el.closest('details') && !el.closest('details').open && el.id !== 'readyCard') el.closest('details').open = true;
  el.scrollIntoView({block: 'nearest'});
  const r = el.getBoundingClientRect(), dim = $('#tourDim'), tp = $('#tour');
  Object.assign(dim.style, {left: r.left - 6 + 'px', top: r.top - 6 + 'px', width: r.width + 12 + 'px', height: Math.min(r.height, innerHeight - 40) + 12 + 'px'}); dim.hidden = false;
  $('#tourStep').textContent = `Tip ${tourI + 1} of ${TOUR.length}`; $('#tourT').textContent = st.t; $('#tourB').textContent = st.b;
  $('#tourBack').hidden = tourI === 0; $('#tourNext').textContent = tourI === TOUR.length - 1 ? 'Done' : 'Next';
  try { if (!tp.matches(':popover-open')) tp.showPopover(); } catch {}
  const z = parseFloat(getComputedStyle(tp).zoom) || 1, w = tp.offsetWidth * z, h = tp.offsetHeight * z;
  let x = r.left, y = r.bottom + 14;
  if (y + h > innerHeight - 10) y = r.top - h - 14;
  if (y < 10) { y = Math.max(10, r.top); x = r.left - w - 18; if (x < 10) x = r.right + 18; }
  x = Math.max(10, Math.min(x, innerWidth - w - 10)); y = Math.max(10, Math.min(y, innerHeight - h - 10));
  tp.style.left = x / z + 'px'; tp.style.top = y / z + 'px';
  $('#tourNext').focus();
  addEventListener('resize', tourShow);
}
$('#tourNext').onclick = () => { if (tourI >= TOUR.length - 1) { tourEnd(); say('Tour finished. You can replay it from Help.'); } else { tourI++; tourShow(); } };
$('#tourBack').onclick = () => { if (tourI > 0) { tourI--; tourShow(); } };
$('#tourSkip').onclick = () => { tourEnd(); say('Tour closed. You can replay it from Help.'); };
$('#tour').addEventListener('keydown', e => { if (e.key === 'Escape') { e.preventDefault(); tourEnd(); } else if (e.key === 'ArrowRight') $('#tourNext').click(); else if (e.key === 'ArrowLeft') $('#tourBack').click(); });
$('#tourBtn').onclick = () => startTour();
window.startTour = startTour;

/* Settings: text size, animations, export defaults, recent files */
function applyUi(){
  let ui = {}; try { ui = JSON.parse(localStorage.getItem('pdf2word:ui') || '{}') || {}; } catch {}
  const z = [0.9, 1, 1.15, 1.3].includes(+ui.size) ? +ui.size : 1;
  document.documentElement.style.setProperty('--uiz', z);
  document.documentElement.classList.toggle('rm', ui.motion === 'reduce');
  document.documentElement.classList.toggle('motion', ui.motion === 'full');
  $('#setTextSize').value = String(z); $('#setMotion').value = ui.motion || 'auto';
  return ui;
}
function setUi(k, v){ let ui = {}; try { ui = JSON.parse(localStorage.getItem('pdf2word:ui') || '{}') || {}; } catch {} ui[k] = v; try { localStorage.setItem('pdf2word:ui', JSON.stringify(ui)); } catch {} applyUi(); if (state.doc) setTimeout(() => drawCanvas(), 50); }
applyUi();
$('#setTextSize').onchange = e => { setUi('size', +e.target.value); say('Text size: ' + e.target.selectedOptions[0].textContent + '.'); };
$('#setMotion').onchange = e => { setUi('motion', e.target.value); say('Animations: ' + e.target.selectedOptions[0].textContent + '.'); };
try { $('#setExDefault').value = localStorage.getItem('pdf2word:exDefault') || 'last'; $('#setRecent').checked = recentOn(); } catch {}
$('#setExDefault').onchange = e => { try { localStorage.setItem('pdf2word:exDefault', e.target.value); } catch {} say('Export will open with ' + e.target.selectedOptions[0].textContent.toLowerCase() + '.'); };
$('#setRecent').onchange = e => { try { localStorage.setItem('pdf2word:recentOn', e.target.checked ? '1' : '0'); } catch {} recentShow(); };
$('#setDlg').addEventListener('toggle', e => { if (e.newState !== 'open') return; try { $('#setSaveDir').value = localStorage.getItem('pdf2word:saveDir') || '~/Downloads'; } catch {} });
$('#setSaveDir').onchange = e => { const v = e.target.value.trim() || '~/Downloads'; try { localStorage.setItem('pdf2word:saveDir', v); } catch {} $('#saveDir').value = v; say('Files will be saved in ' + v + '.'); };


/* Custom layouts: move or hide toolbar buttons, side panel left or right and its width, panel sections, ready-made and saved layouts, layout files to share */
const TBNAMES = {view: 'Page / Word view', tool: 'Tools: Select, Draw, Cut, Order, Field', tag: 'Auto tag', tools: 'Tools menu', edit: 'Undo, redo, history', pages: 'Page arrows and number', zoom: 'Zoom', keys: 'Shortcut list button', sep: 'Divider line', grow: 'Space (pushes the rest to the far side)'};
const PSNAMES = {ready: 'Ready to export', detail: 'Selected block', order: 'Reading order', key: 'Colour key'};
const PSFIXED = ['detail', 'order'];
const TBIDS = ['view', 'tool', 'tag', 'tools', 'edit', 'pages', 'zoom', 'keys'];
const LAYDEF = {side: 'right', sideW: 372, bar: 'top', labels: 'auto', hdr: 'full', dense: 'normal',
  tb: ['view', 'tool', 'sep', 'tag', 'tools', 'grow', 'edit', 'sep', 'pages', 'zoom', 'sep', 'keys'].map(id => ({id})),
  ps: ['ready', 'detail', 'order', 'key'].map(id => ({id}))};
const tbList = ids => ids.map(x => typeof x === 'string' ? {id: x.replace(/^-/, ''), off: x[0] === '-' || undefined} : x);
const LAYPRESETS = [
  {id: 'standard', name: 'Standard', l: {}},
  {id: 'compact', name: 'Compact', l: {labels: 'icons', hdr: 'compact', dense: 'dense', sideW: 320}},
  {id: 'left', name: 'Panel on the left', l: {side: 'left'}},
  {id: 'bottom', name: 'Toolbar at the bottom', l: {bar: 'bottom', hdr: 'compact'}},
  {id: 'focus', name: 'Focus on the page', l: {hdr: 'compact', dense: 'dense', sideW: 300, labels: 'icons',
    tb: tbList(['tool', 'sep', 'tag', 'tools', 'grow', 'edit', 'sep', 'pages', 'zoom', '-view', '-keys']), ps: [{id: 'detail'}, {id: 'order'}, {id: 'ready', off: true}, {id: 'key', off: true}]}},
  {id: 'review', name: 'Checking work', l: {side: 'left', sideW: 440,
    tb: tbList(['view', 'sep', 'pages', 'zoom', 'grow', 'tool', 'tag', 'tools', 'sep', 'edit', 'keys']), ps: [{id: 'ready'}, {id: 'order'}, {id: 'detail'}, {id: 'key'}]}},
];
// Anything read from storage or a shared file goes through here: only known names and values are kept
function laySan(l){
  l = l && typeof l === 'object' ? l : {};
  const pick = (v, ok, d) => ok.includes(v) ? v : d;
  const out = {side: pick(l.side, ['right', 'left'], 'right'), bar: pick(l.bar, ['top', 'bottom'], 'top'), labels: pick(l.labels, ['auto', 'words', 'icons'], 'auto'),
    hdr: pick(l.hdr, ['full', 'compact'], 'full'), dense: pick(l.dense, ['normal', 'dense'], 'normal'),
    sideW: Math.round(Math.max(280, Math.min(640, Number.isFinite(+l.sideW) ? +l.sideW : 372)))};
  const tb = [], seen = new Set();
  for (const it of Array.isArray(l.tb) ? l.tb.slice(0, 40) : []) { const id = it && it.id;
    if (id === 'sep') { if (tb.filter(x => x.id === 'sep').length < 12) tb.push({id}); continue; }
    if (!TBIDS.includes(id) && id !== 'grow' || seen.has(id)) continue; seen.add(id); tb.push(it.off && id !== 'grow' ? {id, off: true} : {id}); }
  if (!seen.has('grow')) tb.push({id: 'grow'});
  for (const id of TBIDS) if (!seen.has(id)) tb.push({id});
  const ps = [], pseen = new Set();
  for (const it of Array.isArray(l.ps) ? l.ps : []) { const id = it && it.id; if (!PSNAMES[id] || pseen.has(id)) continue; pseen.add(id); ps.push(it.off && !PSFIXED.includes(id) ? {id, off: true} : {id}); }
  for (const id of Object.keys(PSNAMES)) if (!pseen.has(id)) ps.push({id});
  out.tb = tb; out.ps = ps; return out;
}
const layPreset = p => laySan({...structuredClone(LAYDEF), ...structuredClone(p.l)});
let LAY = (() => { try { return laySan(JSON.parse(localStorage.getItem('pdf2word:layout') || 'null') || LAYDEF); } catch { return laySan(LAYDEF); } })();
const tbEls = {}; for (const el of document.querySelectorAll('#toolbar [data-tb]')) tbEls[el.dataset.tb] = el;
// Bare words inside toolbar buttons get a span, so "Icons only" can hide them from sight but keep them for screen readers
for (const b of document.querySelectorAll('#toolbar button')) for (const n of [...b.childNodes]) if (n.nodeType === 3 && n.textContent.trim()) { const sp = document.createElement('span'); sp.className = 'lbl'; sp.textContent = n.textContent; n.replaceWith(sp); }
function layApply(l, quiet){
  LAY = laySan(l); const h = document.documentElement, bar = $('#toolbar'), main = document.querySelector('main'), side = $('#side');
  h.classList.toggle('side-left', LAY.side === 'left'); h.classList.toggle('bar-bottom', LAY.bar === 'bottom');
  h.classList.toggle('lbl-icons', LAY.labels === 'icons'); h.classList.toggle('lbl-words', LAY.labels === 'words');
  h.classList.toggle('hdr-compact', LAY.hdr === 'compact'); h.classList.toggle('dense', LAY.dense === 'dense');
  h.style.setProperty('--side', LAY.sideW + 'px'); $('#sideGrip').setAttribute('aria-valuenow', LAY.sideW); $('#sideGrip').setAttribute('aria-valuetext', LAY.sideW + ' pixels');
  // move the real elements, so the Tab key goes through them in the order you see
  bar.querySelectorAll(':scope > .sep').forEach(e => e.remove());
  for (const it of LAY.tb) { const el = it.id === 'sep' ? Object.assign(document.createElement('span'), {className: 'sep'}) : tbEls[it.id];
    if (it.id === 'sep') el.setAttribute('aria-hidden', 'true'); el.hidden = !!it.off; bar.append(el); }
  for (const it of LAY.ps) { const el = side.querySelector(`[data-ps="${it.id}"]`); if (el) { el.classList.toggle('lyoff', !!it.off); side.append(el); } }
  if (LAY.side === 'left') main.prepend(side); else main.querySelector('.stage').after(side);
  if (LAY.bar === 'bottom') main.after(bar); else main.before(bar);
  if (!quiet) { try { localStorage.setItem('pdf2word:layout', JSON.stringify(LAY)); } catch {} }
  if (state.doc) { clearTimeout(layApply.t); layApply.t = setTimeout(() => { try { drawCanvas(); } catch {} }, 80); }
}
layApply(LAY, true);
const layEq = (a, b) => JSON.stringify(laySan(a)) === JSON.stringify(laySan(b));
function laySet(fn, msg){ const l = structuredClone(LAY); fn(l); layApply(l); layRender(); if (msg) say(msg); }
function layMsg(t){ const m = $('#layMsg'); m.textContent = t; m.hidden = !t; }
const layMine = () => { try { const a = JSON.parse(localStorage.getItem('pdf2word:layouts') || '[]'); return Array.isArray(a) ? a.filter(x => x && typeof x.name === 'string').slice(0, 30).map(x => ({name: x.name.slice(0, 40), l: laySan(x.l)})) : []; } catch { return []; } };
const layMineSave = a => { try { localStorage.setItem('pdf2word:layouts', JSON.stringify(a)); } catch {} };
// little pictures of each ready-made layout: header, toolbar, page and side panel
function layThumb(l){ const L = layPreset({l}), top = L.bar === 'top', sx = L.side === 'left' ? 2 : 62 - L.sideW / 640 * 20, sw = L.sideW / 640 * 20, hh = L.hdr === 'compact' ? 3 : 5;
  const by = top ? hh + 1 : 30, py = top ? hh + 6 : hh + 1, ph = 34 - py - (top ? 2 : 6);
  return `<svg viewBox="0 0 64 34" aria-hidden="true"><rect x=".5" y=".5" width="63" height="33" rx="3" fill="var(--panel)" stroke="var(--line)"/><rect x="1" y="1" width="62" height="${hh}" rx="2" fill="var(--brand)"/>
  <rect x="2" y="${by}" width="60" height="3" rx="1" fill="var(--muted)" opacity=".55"/><rect x="${sx}" y="${py}" width="${sw}" height="${ph}" rx="1" fill="var(--muted)" opacity=".3"/>
  <rect x="${L.side === 'left' ? sw + 6 : 8}" y="${py + 1}" width="${62 - sw - 14}" height="${ph - 2}" rx="1" fill="#fff" stroke="var(--line)"/></svg>`; }
function layRender(){
  $('#layPresets').innerHTML = LAYPRESETS.map(p => `<button type="button" data-lpre="${p.id}" aria-pressed="${layEq(LAY, layPreset(p))}">${layThumb(p.l)}${esc(p.name)}</button>`).join('');
  const mine = layMine();
  $('#layMine').innerHTML = mine.length ? mine.map((m, i) => `<li><span title="${esc(m.name)}">${esc(m.name)}${layEq(LAY, m.l) ? ' <small class="hint">(in use)</small>' : ''}</span><button type="button" class="sm" data-luse="${i}" aria-label="Use ${esc(m.name)}">Use</button><button type="button" class="sm ghost" data-lshare="${i}" aria-label="Share ${esc(m.name)} as a file">Share</button><button type="button" class="sm ghost" data-ldel="${i}" aria-label="Delete ${esc(m.name)}">Delete</button></li>`).join('')
    : '<li class="none">None saved yet. Arrange things the way you like, then name and save it below.</li>';
  const row = (it, i, n, kind) => { const fixed = kind === 'tb' ? it.id === 'grow' : PSFIXED.includes(it.id), nm = (kind === 'tb' ? TBNAMES : PSNAMES)[it.id];
    const tick = it.id === 'sep' || fixed ? `<span class="lfix" aria-hidden="true"></span><span class="lname">${esc(nm)}</span>` : `<label><input type="checkbox" data-lon="${i}" ${it.off ? '' : 'checked'}><span class="lname">${esc(nm)}</span></label>`;
    return `<li draggable="true" data-li="${i}" class="${it.off ? 'off' : ''} ${it.id === 'grow' ? 'fixed' : ''}"><svg class="grip" viewBox="0 0 10 16" aria-hidden="true"><circle cx="3" cy="3" r="1.3"/><circle cx="7" cy="3" r="1.3"/><circle cx="3" cy="8" r="1.3"/><circle cx="7" cy="8" r="1.3"/><circle cx="3" cy="13" r="1.3"/><circle cx="7" cy="13" r="1.3"/></svg>${tick}
      <button type="button" class="ghost" data-lup="${i}" ${i ? '' : 'disabled'} aria-label="Move ${esc(nm)} up">↑</button><button type="button" class="ghost" data-ldn="${i}" ${i < n - 1 ? '' : 'disabled'} aria-label="Move ${esc(nm)} down">↓</button>${it.id === 'sep' ? `<button type="button" class="ghost" data-lrm="${i}" aria-label="Remove this divider line">×</button>` : ''}</li>`; };
  $('#layTb').innerHTML = LAY.tb.map((it, i) => row(it, i, LAY.tb.length, 'tb')).join('');
  $('#layPs').innerHTML = LAY.ps.map((it, i) => row(it, i, LAY.ps.length, 'ps')).join('');
  $('#laySide').value = LAY.side; $('#laySideW').value = LAY.sideW; $('#laySideWOut').textContent = LAY.sideW + ' px'; $('#layBar').value = LAY.bar;
  $('#layLabels').value = LAY.labels; $('#layHdr').value = LAY.hdr; $('#layDense').value = LAY.dense;
}
$('#layPresets').addEventListener('click', e => { const b = e.target.closest('[data-lpre]'); if (!b) return; const p = LAYPRESETS.find(x => x.id === b.dataset.lpre);
  layApply(layPreset(p)); layRender(); layMsg(''); say('Layout: ' + p.name + '.'); $(`[data-lpre="${p.id}"]`).focus(); });
for (const [sel, k, num] of [['#laySide', 'side'], ['#layBar', 'bar'], ['#layLabels', 'labels'], ['#layHdr', 'hdr'], ['#layDense', 'dense']])
  $(sel).onchange = e => { laySet(l => { l[k] = e.target.value; }, ($(`label[for="${sel.slice(1)}"]`).textContent + ': ' + e.target.selectedOptions[0].textContent + '.')); $(sel).focus(); };
$('#laySideW').oninput = e => { LAY.sideW = +e.target.value; layApply(LAY); $('#laySideWOut').textContent = LAY.sideW + ' px'; };
// one handler for both lists: tick, arrows, remove divider, drag and drop
for (const [sel, k] of [['#layTb', 'tb'], ['#layPs', 'ps']]) {
  const ul = $(sel); let from = null;
  const move = (i, j, focusSel) => { if (j < 0 || j >= LAY[k].length) return; laySet(l => { const [it] = l[k].splice(i, 1); l[k].splice(j, 0, it); });
    const nm = (k === 'tb' ? TBNAMES : PSNAMES)[LAY[k][j].id]; say(`${nm} moved to place ${j + 1} of ${LAY[k].length}.`);
    const f = ul.querySelector(`[${focusSel}="${j}"]`) || ul.querySelector(`[data-lup="${j}"]`) || ul.querySelector(`[data-ldn="${j}"]`); if (f) f.focus(); };
  ul.addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
    if (d.lup) move(+d.lup, +d.lup - 1, 'data-lup'); else if (d.ldn) move(+d.ldn, +d.ldn + 1, 'data-ldn');
    else if (d.lrm) { laySet(l => { l[k].splice(+d.lrm, 1); }, 'Divider line removed.'); const f = ul.querySelector(`[data-lup="${Math.max(0, +d.lrm - 1)}"]`); if (f) f.focus(); } });
  ul.addEventListener('change', e => { const c = e.target.closest('[data-lon]'); if (!c) return; const i = +c.dataset.lon, nm = (k === 'tb' ? TBNAMES : PSNAMES)[LAY[k][i].id];
    laySet(l => { l[k][i].off = !c.checked; }, nm + (c.checked ? ' shown.' : ' hidden.')); const f = ul.querySelector(`[data-lon="${i}"]`); if (f) f.focus(); });
  ul.addEventListener('dragstart', e => { const li = e.target.closest('li[data-li]'); if (!li) return; from = +li.dataset.li; li.classList.add('drag'); e.dataTransfer.effectAllowed = 'move'; try { e.dataTransfer.setData('text/plain', ''); } catch {} });
  ul.addEventListener('dragover', e => { if (from === null) return; e.preventDefault(); ul.querySelectorAll('.over').forEach(x => x.classList.remove('over')); const li = e.target.closest('li[data-li]'); if (li) li.classList.add('over'); });
  ul.addEventListener('dragend', () => { from = null; ul.querySelectorAll('.over,.drag').forEach(x => x.classList.remove('over', 'drag')); });
  ul.addEventListener('drop', e => { e.preventDefault(); const li = e.target.closest('li[data-li]'); if (from === null || !li) return; let to = +li.dataset.li; const f = from; from = null;
    if (to !== f) { laySet(l => { const [it] = l[k].splice(f, 1); l[k].splice(to, 0, it); }); say(`${(k === 'tb' ? TBNAMES : PSNAMES)[LAY[k][to].id]} moved to place ${to + 1}.`); } });
}
$('#layAddSep').onclick = () => { if (LAY.tb.filter(x => x.id === 'sep').length >= 12) return; laySet(l => { l.tb.splice(0, 0, {id: 'sep'}); }, 'Divider line added at the top of the list. Move it with the arrows.'); const f = $('#layTb [data-ldn="0"]'); if (f) f.focus(); };
$('#layReset').onclick = () => { layApply(laySan(LAYDEF)); layRender(); layMsg('Back to the standard layout.'); say('Standard layout.'); };
$('#laySaveForm').onsubmit = e => { e.preventDefault(); const name = $('#layName').value.trim().slice(0, 40); if (!name) { layMsg('Type a name for this layout first.'); $('#layName').focus(); return; }
  const a = layMine(), i = a.findIndex(x => x.name.toLowerCase() === name.toLowerCase()); if (i >= 0) a[i] = {name, l: LAY}; else a.push({name, l: LAY}); layMineSave(a.slice(-30));
  $('#layName').value = ''; layRender(); layMsg(i >= 0 ? `"${name}" updated.` : `"${name}" saved. It's under My layouts.`); };
async function layShare(name, l){
  const file = (name || 'My layout').replace(/[\\/:*?"<>|]+/g, ' ').trim() + '.docua11y-layout.json';
  const blob = new Blob([JSON.stringify({app: 'DocuA11y', kind: 'layout', v: 1, name: name || 'My layout', layout: laySan(l)}, null, 2)], {type: 'application/json'});
  try { if (dl) await dl.save({filename: file, data: blob}); else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = file; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); }
    layMsg(`Saved "${file}" to your downloads. Send it to anyone with DocuA11y, and they open it here with "Open a layout file".`); }
  catch (err) { layMsg('The layout file could not be saved: ' + (err && err.message || err)); } }
$('#layMine').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; const a = layMine(), d = b.dataset;
  if (d.luse) { const m = a[+d.luse]; layApply(m.l); layRender(); layMsg(`Using "${m.name}".`); say('Layout: ' + m.name + '.'); const f = $(`#layMine [data-luse="${d.luse}"]`); if (f) f.focus(); }
  else if (d.lshare) layShare(a[+d.lshare].name, a[+d.lshare].l);
  else if (d.ldel) { const m = a.splice(+d.ldel, 1)[0]; layMineSave(a); layRender(); layMsg(`"${m.name}" deleted. The layout you're using now hasn't changed.`); (document.querySelector('#layMine button') || $('#layName')).focus(); } });
$('#layExport').onclick = () => { const m = layMine().find(x => layEq(x.l, LAY)), p = LAYPRESETS.find(x => layEq(layPreset(x), LAY)); layShare(m ? m.name : p ? p.name : 'My layout', LAY); };
$('#layImport').onclick = () => $('#layFile').click();
$('#layFile').onchange = async e => { const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try { if (f.size > 100000) throw new Error('that file is too big to be a layout');
    const j = JSON.parse(await f.text()); if (!j || j.kind !== 'layout' || !j.layout) throw new Error("it isn't a DocuA11y layout file");
    const name = String(j.name || f.name.replace(/\.docua11y-layout\.json$|\.json$/i, '')).replace(/[\u0000-\u001f]/g, '').trim().slice(0, 40) || 'Shared layout';
    const l = laySan(j.layout), a = layMine(); let nm = name, k = 2; while (a.some(x => x.name.toLowerCase() === nm.toLowerCase())) nm = `${name} (${k++})`;
    a.push({name: nm, l}); layMineSave(a.slice(-30)); layApply(l); layRender(); layMsg(`Opened "${nm}". It's now in use and saved under My layouts.`); say('Layout: ' + nm + '.'); }
  catch (err) { layMsg('That file could not be opened: ' + (err && err.message || err) + '.'); } };
$('#layoutBtn').onclick = () => openSettings('layout');
window.openLayout = () => openSettings('layout'); window.__lay = () => LAY;
// drag the edge of the side panel, or focus it and use the arrow keys
(() => { const g = $('#sideGrip'); let x0, w0;
  const set = w => { LAY.sideW = Math.round(Math.max(280, Math.min(640, w, innerWidth - 420))); layApply(LAY, true); };
  g.addEventListener('pointerdown', e => { e.preventDefault(); g.setPointerCapture(e.pointerId); x0 = e.clientX; w0 = LAY.sideW; g.classList.add('on'); document.body.classList.add('resizing'); });
  g.addEventListener('pointermove', e => { if (x0 === undefined) return; const z = parseFloat(getComputedStyle(document.documentElement).getPropertyValue('--uiz')) || 1; set(w0 + (e.clientX - x0) / z * (LAY.side === 'left' ? 1 : -1)); });
  const end = () => { if (x0 === undefined) return; x0 = undefined; g.classList.remove('on'); document.body.classList.remove('resizing'); layApply(LAY); say('Side panel width ' + LAY.sideW + ' pixels.'); };
  g.addEventListener('pointerup', end); g.addEventListener('pointercancel', end);
  g.addEventListener('dblclick', () => { LAY.sideW = 372; layApply(LAY); say('Side panel back to its normal width.'); });
  g.addEventListener('keydown', e => { const grow = LAY.side === 'left' ? 'ArrowRight' : 'ArrowLeft', shrink = LAY.side === 'left' ? 'ArrowLeft' : 'ArrowRight', st = e.shiftKey ? 60 : 20;
    let w = e.key === grow ? LAY.sideW + st : e.key === shrink ? LAY.sideW - st : e.key === 'Home' ? 280 : e.key === 'End' ? 640 : null; if (w === null) return; e.preventDefault(); set(w); layApply(LAY); });
})();


/* Report a problem: email, summary, what happened, screenshots, app version and technical details become a ticket in the private support list.
   The address below is the relay (a small Cloudflare Worker) that holds the GitHub key; the app never has the key. */
const REPORT_URL = (/[?&]debug\b/.test(location.search) && window.__REPORT_URL) || 'https://docua11y-reports.hungrydominic.workers.dev/';
const REP_MAX = 5, REP_MAXB = 3.5 * 1024 * 1024;
let repPics = [];
const appVersion = () => (desk && desk.app && desk.app.version) || (window.__desktopApp ? 'desktop' : 'web');
function repTech(){
  const ua = navigator.userAgent, win = (ua.match(/Windows NT [\d.]+/) || [''])[0], L = window.__lay ? window.__lay() : null;
  const doc = state.doc ? `${state.pages[0] && state.pages[0].slide ? 'PowerPoint' : 'PDF or pictures'}, ${state.pages.length} pages, on page ${state.cur + 1}, ${state.pages.reduce((n, p) => n + (p.regions ? p.regions.length : 0), 0)} blocks` : 'No file open';
  return [`App version: ${appVersion()}`, `System: ${(desk && desk.os && desk.os.release) || win || navigator.platform}`, `Screen: ${screen.width}x${screen.height}, window ${innerWidth}x${innerHeight}, zoom ${devicePixelRatio}`,
    `Theme: ${document.documentElement.dataset.theme || 'auto'}, layout: ${L ? `${L.side} panel, toolbar ${L.bar}, ${L.labels}` : 'standard'}`, `Document: ${doc}`, `View: ${state.view || 'page'}, tool: ${state.mode || 'select'}`,
    `Recent errors: ${errLog.length ? '\n  ' + errLog.join('\n  ') : 'none'}`].join('\n');
}
function repRenderPics(){
  $('#repPics').innerHTML = repPics.length ? repPics.map((p, i) => `<li><img src="${p.url}" alt="Screenshot ${i + 1}: ${esc(p.name)}"><button type="button" class="ghost" data-repdel="${i}" aria-label="Remove screenshot ${i + 1}">×</button></li>`).join('')
    : '<li class="none">No pictures yet.</li>';
  $('#repAdd').disabled = repPics.length >= REP_MAX; $('#repShot').disabled = repPics.length >= REP_MAX;
}
// big pictures are made smaller (longest side 2200 px) so reports stay quick to send
async function repAddBlob(blob, name){
  if (repPics.length >= REP_MAX) { repMsg(`You can add up to ${REP_MAX} pictures.`); return; }
  if (!/^image\/(png|jpeg|webp|gif)$/.test(blob.type)) { repMsg('That file is not a PNG, JPEG, WebP or GIF picture.'); return; }
  let out = blob;
  try {
    const bmp = await createImageBitmap(blob), k = Math.min(1, 2200 / Math.max(bmp.width, bmp.height));
    if (k < 1 || blob.size > REP_MAXB) {
      const c = document.createElement('canvas'); c.width = Math.round(bmp.width * k); c.height = Math.round(bmp.height * k); c.getContext('2d').drawImage(bmp, 0, 0, c.width, c.height);
      out = await new Promise(r => c.toBlob(r, 'image/png'));
      if (out.size > REP_MAXB) out = await new Promise(r => c.toBlob(r, 'image/jpeg', 0.85));
    }
  } catch { repMsg('That picture could not be read.'); return; }
  if (out.size > REP_MAXB) { repMsg('That picture is too big, even after making it smaller.'); return; }
  repPics.push({blob: out, name: (name || 'screenshot').slice(0, 80), url: URL.createObjectURL(out)}); repRenderPics(); repMsg('');
  say(`Picture added. ${repPics.length} of ${REP_MAX}.`);
}
function repMsg(t){ const m = $('#repMsg'); m.textContent = t || ''; m.hidden = !t; }
function openReport(){
  const d = $('#repDlg'); $('#repMain').hidden = false; $('#repDone').hidden = true; $('#repBtns').hidden = false; $('#repSend').hidden = false; $('#repSave').hidden = false; $('#repCancel').textContent = 'Cancel';
  try { if (!$('#repEmail').value) $('#repEmail').value = localStorage.getItem('pdf2word:repEmail') || ''; } catch {}
  $('#repShot').hidden = !(desk && desk.captureWindow);
  $('#repTechText').textContent = repTech(); repRenderPics(); repMsg(''); ['Email', 'Title', 'Text'].forEach(k => { $('#rep' + k + 'Err').hidden = true; $('#rep' + k).removeAttribute('aria-invalid'); });
  if (!d.open) d.showModal(); ($('#repEmail').value ? $('#repTitle') : $('#repEmail')).focus();
}
window.openReport = openReport;
$('#reportBtn').onclick = openReport;
$('#repCancel').onclick = () => $('#repDlg').close();
for (const k of ['Email', 'Title', 'Text']) $('#rep' + k).addEventListener('input', () => { if ($('#rep' + k).getAttribute('aria-invalid')) { $('#rep' + k).removeAttribute('aria-invalid'); $('#rep' + k + 'Err').hidden = true; } });
$('#repAdd').onclick = () => $('#repFile').click();
$('#repFile').onchange = async e => { for (const f of [...e.target.files]) await repAddBlob(f, f.name); e.target.value = ''; };
$('#repPics').addEventListener('click', e => { const b = e.target.closest('[data-repdel]'); if (!b) return; const i = +b.dataset.repdel; URL.revokeObjectURL(repPics[i].url); repPics.splice(i, 1); repRenderPics(); say('Picture removed.'); (document.querySelector('#repPics button') || $('#repAdd')).focus(); });
$('#repDlg').addEventListener('paste', async e => { const items = [...(e.clipboardData && e.clipboardData.items || [])].filter(i => i.kind === 'file' && /^image\//.test(i.type)); if (!items.length) return; e.preventDefault(); for (const it of items) await repAddBlob(it.getAsFile(), 'pasted picture'); });
$('#repShot').onclick = async () => { const d = $('#repDlg'); d.close(); await new Promise(r => setTimeout(r, 350));
  try { const png = await desk.captureWindow(); d.showModal(); await repAddBlob(new Blob([png], {type: 'image/png'}), 'app window'); } catch (err) { d.showModal(); repMsg('The app window could not be captured: ' + (err && err.message || err)); }
  $('#repShot').focus(); };
function repCheck(){
  const bad = [], set = (k, msg) => { const el = $('#rep' + k), er = $('#rep' + k + 'Err'); er.textContent = msg || ''; er.hidden = !msg; if (msg) { el.setAttribute('aria-invalid', 'true'); bad.push(el); } else el.removeAttribute('aria-invalid'); };
  const em = $('#repEmail').value.trim();
  set('Email', !em ? 'Type your email so we can reply.' : /^[^\s@<>()]+@[^\s@<>()]+\.[^\s@<>()]+$/.test(em) ? '' : 'That email address looks incomplete, like name@example.com.');
  set('Title', $('#repTitle').value.trim().length < 3 ? 'Add a short summary.' : '');
  set('Text', $('#repText').value.trim().length < 5 ? 'Say what happened.' : '');
  if (bad.length) { bad[0].focus(); say('Please fix the marked boxes.'); }
  return !bad.length;
}
const b64 = async blob => { const u = new Uint8Array(await blob.arrayBuffer()); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
async function repPayload(){ return {kind: (document.querySelector('[name=repKind]:checked') || {}).value || 'bug', email: $('#repEmail').value.trim(), title: $('#repTitle').value.trim(), text: $('#repText').value.trim(),
  version: appVersion(), details: $('#repTech').checked ? repTech() : '', website: $('#repHp').value,
  screenshots: await Promise.all(repPics.map(async p => ({name: p.name, type: p.blob.type, data: await b64(p.blob)})))}; }
function repDone(html){ $('#repMain').hidden = true; $('#repDone').innerHTML = html; $('#repDone').hidden = false; $('#repSend').hidden = true; $('#repSave').hidden = true; $('#repCancel').textContent = 'Close'; repMsg(''); $('#repCancel').focus(); }
function repReset(){ $('#repTitle').value = ''; $('#repText').value = ''; repPics.forEach(p => URL.revokeObjectURL(p.url)); repPics = []; }
$('#repForm').onsubmit = async e => { e.preventDefault(); if (!repCheck()) return;
  try { localStorage.setItem('pdf2word:repEmail', $('#repEmail').value.trim()); } catch {}
  if (!REPORT_URL) { repMsg('Sending reports straight from the app isn\'t switched on yet. Use "Save as a file instead" and email the file.'); return; }
  const btn = $('#repSend'); btn.disabled = true; const old = btn.innerHTML; btn.textContent = 'Sending…'; say('Sending your report.');
  try {
    const r = await fetch(REPORT_URL, {method: 'POST', headers: {'Content-Type': 'application/json'}, body: JSON.stringify(await repPayload())});
    const j = await r.json().catch(() => ({}));
    if (!r.ok || !j.ok) throw new Error(j.error || 'The report service answered ' + r.status + '.');
    repReset(); repDone(`<b>Thank you! Your report was sent.</b>It's ticket number ${+j.number || '(new)'}. We'll reply to ${esc($('#repEmail').value.trim())}.`); say('Report sent. Ticket ' + (j.number || '') + '.');
  } catch (err) {
    const m = String(err && err.message || err);
    repMsg((/Failed to fetch|NetworkError|Load failed/i.test(m) ? 'The report could not be sent. Check the internet connection.' : m) + ' Nothing was lost: try again, or use "Save as a file instead".');
  } finally { btn.disabled = false; btn.innerHTML = old; }
};
// offline or not set up: everything in one file (pictures included) that can be emailed and loaded later
$('#repSave').onclick = async () => { if (!repCheck()) return;
  const p = await repPayload(), name = 'DocuA11y report ' + new Date().toISOString().slice(0, 10) + '.docua11y-report.json';
  const blob = new Blob([JSON.stringify({app: 'DocuA11y', kind: 'report', v: 1, ...p}, null, 1)], {type: 'application/json'});
  try { if (dl) await dl.save({filename: name, data: blob}); else { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); }
    repDone(`<b>Report saved as a file.</b>"${esc(name)}" is in your downloads. Email it to the person who gave you DocuA11y, and it can be added to the ticket list.`); }
  catch (err) { repMsg('The file could not be saved: ' + (err && err.message || err)); } };



/* Side panel sections fold up (Ready to export, Selected block, Reading order, Colour key); the choice is remembered */
(() => {
  let st = {}; try { st = JSON.parse(localStorage.getItem('pdf2word:panelOpen') || '{}') || {}; } catch {}
  const save = () => { try { localStorage.setItem('pdf2word:panelOpen', JSON.stringify(st)); } catch {} };
  for (const d of document.querySelectorAll('aside details.fold')) { const k = d.dataset.ps; if (k in st) d.open = st[k];
    d.addEventListener('toggle', () => { st[k] = d.open; save(); }); }
  const det = $('#detail'); det.classList.toggle('folded', st.detail === false);
  const addBtn = () => { const h = det.querySelector(':scope > h2:first-child'); if (!h || h.querySelector('.foldbtn')) return;
    const b = document.createElement('button'); b.type = 'button'; b.className = 'foldbtn'; const f = det.classList.contains('folded');
    b.setAttribute('aria-expanded', !f); b.setAttribute('aria-label', 'Show block details'); b.title = f ? 'Show block details' : 'Fold up block details'; h.append(b); };
  new MutationObserver(addBtn).observe(det, {childList: true}); addBtn();
  det.addEventListener('click', e => { const b = e.target.closest('.foldbtn'); if (!b) return; const f = !det.classList.contains('folded');
    det.classList.toggle('folded', f); st.detail = !f; save(); b.setAttribute('aria-expanded', !f); b.title = f ? 'Show block details' : 'Fold up block details'; });
})();


// the window itself never scrolls while a document is open: header and toolbar always stay in view
addEventListener('scroll', () => { if (!$('#pageArea').hidden && (scrollX || scrollY)) scrollTo(0, 0); }, {passive: true});
}
