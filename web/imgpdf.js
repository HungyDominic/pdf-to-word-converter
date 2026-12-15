/* Picture files (PNG, JPEG, GIF, WebP, BMP, TIFF, also multi-page TIFF) become a PDF with one scanned page per picture.
   The rest of the tool then treats it like any scanned PDF: OCR, Verify text, blocks, reading order and both exports.
   Portable: bytes in, PDF bytes out; nothing leaves the browser. */
(() => {
const IMGRE = /\.(png|jpe?g|jfif|gif|webp|bmp|tiff?)$/i;
const isImage = (name, type) => IMGRE.test(name || '') || /^image\/(png|jpeg|gif|webp|bmp|tiff)$/.test(type || '');
const sniff = u => u[0] === 0xFF && u[1] === 0xD8 ? 'jpeg' : u[0] === 0x89 && u[1] === 0x50 ? 'png' : (u[0] === 0x49 && u[1] === 0x49 || u[0] === 0x4D && u[1] === 0x4D) && (u[2] === 42 || u[3] === 42) ? 'tiff' : 'other';
const loadScript = src => new Promise((ok, no) => { if (document.querySelector(`script[src="${src}"]`)) return ok(); const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('could not load ' + src)); document.head.appendChild(s); });

// a JPEG's size, colour channels and resolution, read from its own header
function jpegInfo(u){
  let i = 2, dpi = 0;
  while (i < u.length - 9) {
    if (u[i] !== 0xFF) { i++; continue; } const m = u[i + 1], len = u[i + 2] << 8 | u[i + 3];
    if (m === 0xE0 && u[i + 4] === 0x4A && u[i + 5] === 0x46) { const unit = u[i + 11], x = u[i + 12] << 8 | u[i + 13]; if (unit === 1) dpi = x; else if (unit === 2) dpi = x * 2.54; }
    if (m >= 0xC0 && m <= 0xCF && m !== 0xC4 && m !== 0xC8 && m !== 0xCC) return {h: u[i + 5] << 8 | u[i + 6], w: u[i + 7] << 8 | u[i + 8], comps: u[i + 9], dpi, progressive: m === 0xC2};
    i += 2 + len;
  }
  return null;
}
function pngDpi(u){ // the pHYs chunk, when there is one
  for (let i = 8; i < u.length - 12;) { const len = u[i] << 24 | u[i + 1] << 16 | u[i + 2] << 8 | u[i + 3], t = String.fromCharCode(u[i + 4], u[i + 5], u[i + 6], u[i + 7]);
    if (t === 'pHYs') { const x = (u[i + 8] << 24 | u[i + 9] << 16 | u[i + 10] << 8 | u[i + 11]) >>> 0; return u[i + 16] === 1 ? x * 0.0254 : 0; }
    if (t === 'IDAT' || t === 'IEND') return 0; i += 12 + len; }
  return 0;
}
const toJpeg = cv => new Promise(ok => cv.toBlob(b => b.arrayBuffer().then(a => ok(new Uint8Array(a))), 'image/jpeg', 0.92));
function canvasOf(w, h){ const c = document.createElement('canvas'); c.width = w; c.height = h; const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, w, h); return [c, g]; }

// every picture in one file, as {jpeg bytes, w, h, comps, dpi}
async function pictures(buf, name, say){
  const u = new Uint8Array(buf), kind = sniff(u), out = [];
  if (kind === 'jpeg') { const j = jpegInfo(u); if (j && (j.comps === 1 || j.comps === 3)) return [{jpeg: u, w: j.w, h: j.h, comps: j.comps, dpi: j.dpi}]; }
  if (kind === 'tiff') {
    await loadScript('lib/img/pako_inflate.min.js'); await loadScript('lib/img/utif.js');
    const ifds = UTIF.decode(buf).filter(f => f.t256 && f.t257 && !(f.t254 && f.t254[0] & 1)); // leave out thumbnails
    for (let k = 0; k < ifds.length; k++) {
      say && say(`Reading picture ${k + 1} of ${ifds.length}…`);
      const f = ifds[k]; UTIF.decodeImage(buf, f); const rgba = UTIF.toRGBA8(f), w = f.width, h = f.height;
      const [c, g] = canvasOf(w, h), tmp = document.createElement('canvas'); tmp.width = w; tmp.height = h; tmp.getContext('2d').putImageData(new ImageData(new Uint8ClampedArray(rgba.buffer, rgba.byteOffset, w * h * 4), w, h), 0, 0); g.drawImage(tmp, 0, 0);
      const res = f.t282 ? f.t282[0] : 0, unit = f.t296 ? f.t296[0] : 2, dpi = res ? (unit === 3 ? res * 2.54 : res) : 0;
      out.push({jpeg: await toJpeg(c), w, h, comps: 3, dpi});
    }
    if (!out.length) throw new Error('no pictures');
    return out;
  }
  const bmp = await createImageBitmap(new Blob([buf])); // PNG, GIF (first frame), WebP, BMP, and JPEGs in other colour spaces
  const [c, g] = canvasOf(bmp.width, bmp.height); g.drawImage(bmp, 0, 0);
  return [{jpeg: await toJpeg(c), w: bmp.width, h: bmp.height, comps: 3, dpi: kind === 'png' ? pngDpi(u) : 0}];
}

// a small PDF: one page per picture, the picture filling the page
function writePdf(pics, title){
  const enc = new TextEncoder(), parts = [], offs = []; let pos = 0;
  const add = x => { const b = typeof x === 'string' ? enc.encode(x) : x; parts.push(b); pos += b.length; };
  const esc = s => s.replace(/[\\()]/g, m => '\\' + m).replace(/[^\x20-\x7e]/g, '?');
  add('%PDF-1.7\n%\xE2\xE3\xCF\xD3\n'.replace(/[^\x00-\x7f]/g, '~'));
  const n = pics.length, pagesId = 2, first = 3; // per picture: page, content, image
  const obj = (id, body) => { offs[id] = pos; add(`${id} 0 obj\n`); if (Array.isArray(body)) body.forEach(add); else add(body); add('\nendobj\n'); };
  obj(1, `<< /Type /Catalog /Pages ${pagesId} 0 R >>`);
  obj(pagesId, `<< /Type /Pages /Count ${n} /Kids [${pics.map((_, k) => `${first + k * 3} 0 R`).join(' ')}] >>`);
  pics.forEach((p, k) => {
    // page size from the picture's own resolution; without one, the long side becomes 11 inches
    let dpi = p.dpi >= 50 && p.dpi <= 2400 ? p.dpi : Math.max(p.w, p.h) / 11; dpi = Math.max(dpi, 10);
    const W = +(p.w * 72 / dpi).toFixed(2), H = +(p.h * 72 / dpi).toFixed(2), pid = first + k * 3;
    const cs = `q ${W} 0 0 ${H} 0 0 cm /Im0 Do Q`;
    obj(pid, `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${W} ${H}] /Resources << /XObject << /Im0 ${pid + 2} 0 R >> >> /Contents ${pid + 1} 0 R >>`);
    obj(pid + 1, `<< /Length ${cs.length} >>\nstream\n${cs}\nendstream`);
    obj(pid + 2, [`<< /Type /XObject /Subtype /Image /Width ${p.w} /Height ${p.h} /ColorSpace /${p.comps === 1 ? 'DeviceGray' : 'DeviceRGB'} /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.jpeg.length} >>\nstream\n`, p.jpeg, '\nendstream']);
  });
  const infoId = first + n * 3; obj(infoId, `<< /Title (${esc(title)}) /Producer (PDF to Word accessibility converter) >>`);
  const xref = pos, size = infoId + 1;
  add(`xref\n0 ${size}\n0000000000 65535 f \n` + Array.from({length: size - 1}, (_, i) => String(offs[i + 1]).padStart(10, '0') + ' 00000 n \n').join(''));
  add(`trailer\n<< /Size ${size} /Root 1 0 R /Info ${infoId} 0 R >>\nstartxref\n${xref}\n%%EOF\n`);
  const all = new Uint8Array(pos); let o = 0; for (const b of parts) { all.set(b, o); o += b.length; } return all;
}

// one or more picture files → {bytes, name}: several pictures dropped together become one document, in name order
async function make(files, say){
  files = files.slice().sort((a, b) => a.name.localeCompare(b.name, undefined, {numeric: true}));
  const pics = [];
  for (const f of files) { say && say(`Reading ${f.name}…`); pics.push(...await pictures(await f.arrayBuffer(), f.name, say)); }
  const base = files[0].name.replace(IMGRE, '');
  const name = files.length > 1 ? `${files[0].name} and ${files.length - 1} more` : files[0].name;
  return {bytes: writePdf(pics, base), name, pages: pics.length};
}
window.ImgPDF = {isImage, make, writePdf};
})();
