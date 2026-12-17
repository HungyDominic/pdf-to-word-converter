/* Tagged PDF writer. Takes the original PDF and adds real tags to it, keeping every page exactly as it looks:
   each piece of page content is wrapped in marked content (a tag with an MCID, or an Artifact), a structure tree
   is built from the blocks you set up, and the catalog gets language, title, MarkInfo, metadata and bookmarks.
   The result is written as an incremental update after the original bytes. */
(() => {
/* ---------- objects ---------- */
class Ref { constructor(n, g){ this.n = n; this.g = g || 0; } }
class Name { constructor(s){ this.s = s; } }
class Str { constructor(b){ this.b = b; } }          // raw bytes
class Stream { constructor(dict, raw){ this.dict = dict; this.raw = raw; } }
class Op { constructor(s){ this.s = s; } }           // a bare word in a content stream
const N = s => new Name(s);
const enc = new TextEncoder(), dec = new TextDecoder('latin1');

const WS = new Uint8Array(256); [0, 9, 10, 12, 13, 32].forEach(c => WS[c] = 1);
const DL = new Uint8Array(256); '()<>[]{}/%'.split('').forEach(c => DL[c.charCodeAt(0)] = 1);

/* ---------- lexer, shared by the file parser and the content parser ---------- */
class Lexer {
  constructor(b, pos = 0){ this.b = b; this.p = pos; }
  skip(){ const b = this.b; for (;;) { while (this.p < b.length && WS[b[this.p]]) this.p++; if (b[this.p] === 37) { while (this.p < b.length && b[this.p] !== 10 && b[this.p] !== 13) this.p++; } else break; } }
  word(){ const b = this.b, s = this.p; while (this.p < b.length && !WS[b[this.p]] && !DL[b[this.p]]) this.p++; return dec.decode(b.subarray(s, this.p)); }
  // one object; numbers followed by "g R" become references when refs is true
  obj(refs = true){
    this.skip(); const b = this.b, c = b[this.p];
    if (this.p >= b.length) return undefined;
    if (c === 47) { this.p++; const s = this.p; while (this.p < b.length && !WS[b[this.p]] && !DL[b[this.p]]) this.p++;
      return N(dec.decode(b.subarray(s, this.p)).replace(/#([0-9a-fA-F]{2})/g, (m, h) => String.fromCharCode(parseInt(h, 16)))); }
    if (c === 40) return this.lit();
    if (c === 60) {
      if (b[this.p + 1] === 60) { this.p += 2; const d = new Map();
        for (;;) { this.skip(); if (b[this.p] === 62 && b[this.p + 1] === 62) { this.p += 2; break; } if (this.p >= b.length) break;
          const k = this.obj(refs); if (!(k instanceof Name)) { if (k === undefined) break; continue; } d.set(k.s, this.obj(refs)); }
        return d; }
      this.p++; const s = this.p; while (this.p < b.length && b[this.p] !== 62) this.p++;
      let h = dec.decode(b.subarray(s, this.p)).replace(/[^0-9a-fA-F]/g, ''); this.p++; if (h.length % 2) h += '0';
      const o = new Uint8Array(h.length / 2); for (let i = 0; i < o.length; i++) o[i] = parseInt(h.substr(i * 2, 2), 16); return new Str(o);
    }
    if (c === 91) { this.p++; const a = []; for (;;) { this.skip(); if (b[this.p] === 93) { this.p++; break; } if (this.p >= b.length) break; const v = this.obj(refs); if (v === undefined) break; a.push(v); } return a; }
    if (c === 93 || c === 62 || c === 41 || c === 123 || c === 125) { this.p++; return new Op(String.fromCharCode(c)); }
    const w = this.word();
    if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(w)) {
      const n = parseFloat(w);
      if (refs && /^\d+$/.test(w)) { const save = this.p; this.skip(); const g = this.word(); if (/^\d+$/.test(g)) { this.skip(); if (this.b[this.p] === 82 && (WS[this.b[this.p + 1]] || DL[this.b[this.p + 1]] || this.p + 1 >= this.b.length)) { this.p++; return new Ref(n, +g); } } this.p = save; }
      return n;
    }
    if (w === 'true') return true; if (w === 'false') return false; if (w === 'null') return null;
    if (!w) { this.p++; return new Op('?'); }
    return new Op(w);
  }
  lit(){
    const b = this.b, out = []; let depth = 1; this.p++;
    while (this.p < b.length) {
      const c = b[this.p++];
      if (c === 92) { const d = b[this.p++];
        if (d === 110) out.push(10); else if (d === 114) out.push(13); else if (d === 116) out.push(9); else if (d === 98) out.push(8); else if (d === 102) out.push(12);
        else if (d >= 48 && d <= 55) { let v = d - 48; for (let k = 0; k < 2 && b[this.p] >= 48 && b[this.p] <= 55; k++) v = v * 8 + b[this.p++] - 48; out.push(v & 255); }
        else if (d === 13) { if (b[this.p] === 10) this.p++; } else if (d === 10) {} else out.push(d);
      } else if (c === 40) { depth++; out.push(c); } else if (c === 41) { if (--depth === 0) break; out.push(c); } else out.push(c);
    }
    return new Str(Uint8Array.from(out));
  }
}

/* ---------- filters ---------- */
async function inflate(data){
  const tryIt = async fmt => {
    const ds = new DecompressionStream(fmt), w = ds.writable.getWriter(), r = ds.readable.getReader(), chunks = [];
    w.write(data).catch(() => {}); w.close().catch(() => {});
    let size = 0;
    try { for (;;) { const {done, value} = await r.read(); if (done) break; chunks.push(value); size += value.length; } } catch (e) { if (!size) throw e; }
    const o = new Uint8Array(size); let k = 0; for (const c of chunks) { o.set(c, k); k += c.length; } return o;
  };
  try { return await tryIt('deflate'); } catch { return await tryIt('deflate-raw').catch(() => tryIt('deflate-raw').catch(() => new Uint8Array(0))).then(x => x.length ? x : tryRaw()); }
  async function tryRaw(){ try { const ds = new DecompressionStream('deflate-raw'); const w = ds.writable.getWriter(); w.write(data.subarray(2)).catch(() => {}); w.close().catch(() => {});
    const r = ds.readable.getReader(), cs = []; let n = 0; try { for (;;) { const {done, value} = await r.read(); if (done) break; cs.push(value); n += value.length; } } catch {}
    const o = new Uint8Array(n); let k = 0; for (const c of cs) { o.set(c, k); k += c.length; } return o; } catch { return new Uint8Array(0); } }
}
async function deflate(data){
  const cs = new CompressionStream('deflate'), w = cs.writable.getWriter(); w.write(data); w.close();
  return new Uint8Array(await new Response(cs.readable).arrayBuffer());
}
function unpredict(data, parms){
  const pred = parms && parms.get('Predictor') || 1; if (pred < 10) return data;
  const cols = parms.get('Columns') || 1, colors = parms.get('Colors') || 1, bpc = parms.get('BitsPerComponent') || 8;
  const bpp = Math.max(1, Math.ceil(colors * bpc / 8)), row = Math.ceil(cols * colors * bpc / 8), out = [], prev = new Uint8Array(row);
  for (let i = 0; i + row < data.length + 1 && i < data.length; i += row + 1) {
    const t = data[i], cur = data.slice(i + 1, i + 1 + row);
    for (let x = 0; x < cur.length; x++) {
      const a = x >= bpp ? cur[x - bpp] : 0, b = prev[x], c = x >= bpp ? prev[x - bpp] : 0;
      if (t === 1) cur[x] = (cur[x] + a) & 255; else if (t === 2) cur[x] = (cur[x] + b) & 255; else if (t === 3) cur[x] = (cur[x] + ((a + b) >> 1)) & 255;
      else if (t === 4) { const p = a + b - c, pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c); cur[x] = (cur[x] + (pa <= pb && pa <= pc ? a : pb <= pc ? b : c)) & 255; }
    }
    out.push(cur); prev.set(cur);
  }
  const o = new Uint8Array(out.reduce((s, r) => s + r.length, 0)); let k = 0; for (const r of out) { o.set(r, k); k += r.length; } return o;
}
function a85(d){
  const s = dec.decode(d).replace(/\s/g, '').replace(/^<~/, '').replace(/~>.*$/, ''), out = []; let g = [];
  for (const ch of s) { if (ch === 'z' && !g.length) { out.push(0, 0, 0, 0); continue; } g.push(ch.charCodeAt(0) - 33);
    if (g.length === 5) { let v = 0; for (const x of g) v = v * 85 + x; out.push(v >>> 24 & 255, v >>> 16 & 255, v >>> 8 & 255, v & 255); g = []; } }
  if (g.length) { const n = g.length; while (g.length < 5) g.push(84); let v = 0; for (const x of g) v = v * 85 + x; [v >>> 24 & 255, v >>> 16 & 255, v >>> 8 & 255, v & 255].slice(0, n - 1).forEach(x => out.push(x)); }
  return Uint8Array.from(out);
}
function ahx(d){ let h = dec.decode(d).replace(/>.*$/s, '').replace(/[^0-9a-fA-F]/g, ''); if (h.length % 2) h += '0'; const o = new Uint8Array(h.length / 2); for (let i = 0; i < o.length; i++) o[i] = parseInt(h.substr(i * 2, 2), 16); return o; }
function lzw(d, early = 1){
  const out = []; let dict = [], bits = 9, buf = 0, nb = 0, prev = null;
  const reset = () => { dict = []; for (let i = 0; i < 256; i++) dict.push([i]); dict.push(null, null); bits = 9; };
  reset();
  for (let i = 0; i < d.length; i++) { buf = (buf << 8) | d[i]; nb += 8;
    while (nb >= bits) { const code = (buf >> (nb - bits)) & ((1 << bits) - 1); nb -= bits;
      if (code === 256) { reset(); prev = null; continue; } if (code === 257) return Uint8Array.from(out);
      let e = dict[code]; if (!e) e = prev ? [...prev, prev[0]] : [];
      out.push(...e); if (prev) dict.push([...prev, e[0]]); prev = e;
      if (dict.length + early >= (1 << bits) && bits < 12) bits++; } }
  return Uint8Array.from(out);
}
function rle(d){ const o = []; for (let i = 0; i < d.length;) { const n = d[i++]; if (n === 128) break; if (n < 128) { for (let k = 0; k <= n; k++) o.push(d[i++]); } else { const v = d[i++]; for (let k = 0; k < 257 - n; k++) o.push(v); } } return Uint8Array.from(o); }

/* ---------- the file ---------- */
class PDF {
  constructor(bytes){ this.b = bytes; this.xref = new Map(); this.cache = new Map(); this.trailer = null; this.xrefIsStream = false; }
  async load(){
    const tail = dec.decode(this.b.subarray(Math.max(0, this.b.length - 2048)));
    const m = tail.match(/startxref\s+(\d+)/g); let start = m ? +m[m.length - 1].match(/\d+/)[0] : -1;
    try { let first = true;
      for (let guard = 0; start >= 0 && guard < 200; guard++) { const t = await this.readXref(start, first); first = false; if (!this.trailer) this.trailer = t;
        if (t.get('XRefStm') && typeof t.get('XRefStm') === 'number') await this.readXref(t.get('XRefStm'), false);
        start = typeof t.get('Prev') === 'number' ? t.get('Prev') : -1; }
      if (!this.trailer || !this.trailer.get('Root')) throw 0;
      await this.get(this.trailer.get('Root'));
    } catch { this.rebuild(); }
    if (this.trailer.get('Encrypt')) throw new Error('encrypted');
  }
  async readXref(pos, first){
    const L = new Lexer(this.b, pos); L.skip();
    if (dec.decode(this.b.subarray(L.p, L.p + 4)) === 'xref') {
      L.p += 4;
      for (;;) { L.skip(); const save = L.p; const w = L.word(); if (w === 'trailer') break; if (!/^\d+$/.test(w)) { L.p = save; break; }
        const s = +w; L.skip(); const cnt = +L.word();
        for (let i = 0; i < cnt; i++) { L.skip(); const off = +L.word(); L.skip(); const gen = +L.word(); L.skip(); const t = L.word();
          const n = s + i; if (!this.xref.has(n)) this.xref.set(n, t === 'n' ? {off, gen} : {free: true}); } }
      const t = L.obj(); if (first) this.xrefIsStream = false; return t;
    }
    const {dict, raw} = this.readObjAt(pos); if (!(dict instanceof Map) || !raw) throw new Error('bad xref');
    const data = await this.decode(new Stream(dict, raw)), W = dict.get('W'), size = dict.get('Size');
    const idx = dict.get('Index') || [0, size]; let p = 0;
    const rd = n => { let v = 0; for (let i = 0; i < n; i++) v = v * 256 + data[p++]; return v; };
    for (let k = 0; k < idx.length; k += 2) for (let i = 0; i < idx[k + 1]; i++) {
      const t = W[0] ? rd(W[0]) : 1, a = rd(W[1]), b = rd(W[2]), n = idx[k] + i;
      if (this.xref.has(n)) continue;
      if (t === 0) this.xref.set(n, {free: true}); else if (t === 1) this.xref.set(n, {off: a, gen: b}); else if (t === 2) this.xref.set(n, {stm: a, idx: b});
    }
    if (first) this.xrefIsStream = true;
    return dict;
  }
  rebuild(){ // the cross-reference table is broken: find every object by scanning the file
    this.xref.clear(); this.cache.clear(); const s = dec.decode(this.b), re = /(\d+)\s+(\d+)\s+obj\b/g; let m, trailer = null;
    while ((m = re.exec(s))) this.xref.set(+m[1], {off: m.index, gen: +m[2]});
    const tr = /trailer\s*<</g; let t; while ((t = tr.exec(s))) { const L = new Lexer(this.b, t.index + 7); const d = L.obj(); if (d instanceof Map && d.get('Root')) trailer = d; }
    if (!trailer) { for (const [n] of this.xref) { try { const {dict} = this.readObjAt(this.xref.get(n).off); if (dict instanceof Map && dict.get('Type') && dict.get('Type').s === 'Catalog') { trailer = new Map([['Root', new Ref(n, 0)], ['Size', Math.max(...this.xref.keys()) + 1]]); break; } } catch {} } }
    if (!trailer) throw new Error('This PDF is too damaged to read.');
    trailer.set('Size', Math.max(trailer.get('Size') || 0, Math.max(...this.xref.keys()) + 1)); trailer.delete('Prev');
    this.trailer = trailer; this.rebuilt = true; this.xrefIsStream = false;
  }
  readObjAt(off){
    const L = new Lexer(this.b, off); L.obj(false); L.obj(false); const kw = L.obj(false);
    if (!(kw instanceof Op) || kw.s !== 'obj') throw new Error('no object at ' + off);
    const dict = L.obj(); L.skip(); const save = L.p, w = L.word();
    if (w === 'stream') {
      if (this.b[L.p] === 13) L.p++; if (this.b[L.p] === 10) L.p++;
      let len = dict.get('Length'); if (len instanceof Ref) { try { len = this.getSync(len); } catch { len = null; } }
      let s = L.p, e;
      if (typeof len === 'number' && dec.decode(this.b.subarray(s + len, s + len + 20)).match(/^\s*endstream/)) e = s + len;
      else { const t = dec.decode(this.b.subarray(s, Math.min(this.b.length, s + 50000000))); const k = t.indexOf('endstream'); e = s + (k < 0 ? t.length : k); while (e > s && (this.b[e - 1] === 10 || this.b[e - 1] === 13)) e--; }
      return {dict, raw: this.b.subarray(s, e)};
    }
    L.p = save; return {dict};
  }
  getSync(v){ // for stream lengths: plain objects only
    if (!(v instanceof Ref)) return v; const e = this.xref.get(v.n); if (!e || e.free || e.stm !== undefined) throw 0; return this.readObjAt(e.off).dict;
  }
  async get(v){
    if (!(v instanceof Ref)) return v;
    if (this.cache.has(v.n)) return this.cache.get(v.n);
    const e = this.xref.get(v.n); let val = null;
    if (e && !e.free) {
      if (e.stm !== undefined) {
        const stm = await this.getStmObjs(e.stm); val = stm ? stm[e.idx] ?? null : null;
      } else { const {dict, raw} = this.readObjAt(e.off); val = raw ? new Stream(dict, raw) : dict; }
    }
    this.cache.set(v.n, val); return val;
  }
  async getStmObjs(n){
    this.stms = this.stms || new Map(); if (this.stms.has(n)) return this.stms.get(n);
    const s = await this.get(new Ref(n, 0)); if (!(s instanceof Stream)) return null;
    const data = await this.decode(s), cnt = s.dict.get('N'), first = s.dict.get('First'), L = new Lexer(data), offs = [];
    for (let i = 0; i < cnt; i++) { const num = L.obj(false), off = L.obj(false); offs.push(off); }
    const objs = offs.map(o => { const L2 = new Lexer(data, first + o); return L2.obj(); });
    this.stms.set(n, objs); return objs;
  }
  async decode(s){
    let data = s.raw; let f = await this.get(s.dict.get('Filter')), parms = await this.get(s.dict.get('DecodeParms'));
    if (!f) return data; if (!Array.isArray(f)) { f = [f]; parms = [parms]; }
    for (let i = 0; i < f.length; i++) {
      const name = (await this.get(f[i]))?.s, p = parms && parms[i] ? await this.get(parms[i]) : null;
      if (name === 'FlateDecode' || name === 'Fl') data = unpredict(await inflate(data), p);
      else if (name === 'LZWDecode' || name === 'LZW') data = unpredict(lzw(data, p && p.get('EarlyChange') === 0 ? 0 : 1), p);
      else if (name === 'ASCII85Decode' || name === 'A85') data = a85(data);
      else if (name === 'ASCIIHexDecode' || name === 'AHx') data = ahx(data);
      else if (name === 'RunLengthDecode' || name === 'RL') data = rle(data);
      else throw new Error('unsupported filter ' + name);
    }
    return data;
  }
  async pages(){ // page object references in order
    const out = [], seen = new Set();
    const walk = async ref => { if (!(ref instanceof Ref) || seen.has(ref.n)) return; seen.add(ref.n); const d = await this.get(ref); if (!(d instanceof Map)) return;
      const t = d.get('Type')?.s; if (t === 'Pages' || (!t && d.get('Kids'))) { for (const k of (await this.get(d.get('Kids'))) || []) await walk(k); } else out.push(ref); };
    const root = await this.get(this.trailer.get('Root')); await walk(root.get('Pages')); return out;
  }
  async inherited(ref, key){ let d = await this.get(ref); for (let i = 0; d && i < 50; i++) { if (d.has(key)) return this.get(d.get(key)); d = await this.get(d.get('Parent')); } return null; }
}

/* ---------- writing ---------- */
let DROP = null; // object numbers of pages left out of a page-range export: links to them become null
const NUMF = v => Number.isInteger(v) ? String(v) : (Math.round(v * 10000) / 10000).toString();
const nameEsc = s => '/' + [...s].map(c => { const k = c.charCodeAt(0); return k < 33 || k > 126 || '()<>[]{}/%#'.includes(c) ? '#' + k.toString(16).padStart(2, '0') : c; }).join('');
const hex = b => '<' + Array.from(b, x => x.toString(16).padStart(2, '0')).join('') + '>';
function ser(v){
  if (v === null || v === undefined) return 'null';
  if (typeof v === 'number') return NUMF(v);
  if (typeof v === 'boolean') return v ? 'true' : 'false';
  if (v instanceof Ref) return DROP && DROP.has(v.n) ? 'null' : `${v.n} ${v.g} R`;
  if (v instanceof Name) return nameEsc(v.s);
  if (v instanceof Str) return hex(v.b);
  if (Array.isArray(v)) return '[' + v.map(ser).join(' ') + ']';
  if (v instanceof Map) { let s = '<<'; for (const [k, x] of v) s += nameEsc(k) + ' ' + ser(x) + ' '; return s + '>>'; }
  if (v instanceof Op) return v.s;
  return 'null';
}
const txt = s => { s = String(s); if (/^[\x20-\x7e]*$/.test(s)) return new Str(enc.encode(s)); // text strings: UTF-16BE when not plain ASCII
  const o = [0xfe, 0xff]; for (const ch of s) { let c = ch.codePointAt(0); if (c > 0xffff) { c -= 0x10000; const hi = 0xd800 + (c >> 10), lo = 0xdc00 + (c & 1023); o.push(hi >> 8, hi & 255, lo >> 8, lo & 255); } else o.push(c >> 8, c & 255); } return new Str(Uint8Array.from(o)); };
const strText = v => { const b = v.b; if (b[0] === 0xfe && b[1] === 0xff) { let o = ''; for (let i = 2; i + 1 < b.length; i += 2) o += String.fromCharCode(b[i] << 8 | b[i + 1]); return o; } if (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf) return new TextDecoder().decode(b.subarray(3)); return String.fromCharCode(...b); };
// widths and sizes from a TrueType font, for a simple WinAnsi font made from it (codes 32 to 255)
function ttfMetrics(u8){
  try { const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength), nt = dv.getUint16(4), T = {};
    for (let i = 0; i < nt; i++) { const o = 12 + i * 16; T[String.fromCharCode(u8[o], u8[o + 1], u8[o + 2], u8[o + 3])] = dv.getUint32(o + 8); }
    if (T.head === undefined || T.hhea === undefined || T.hmtx === undefined || T.cmap === undefined) return null;
    const upm = dv.getUint16(T.head + 18), sc = v => Math.round(v * 1000 / upm), nh = dv.getUint16(T.hhea + 34);
    const bbox = [dv.getInt16(T.head + 36), dv.getInt16(T.head + 38), dv.getInt16(T.head + 40), dv.getInt16(T.head + 42)].map(sc);
    let sub = -1; const nsub = dv.getUint16(T.cmap + 2); for (let i = 0; i < nsub; i++) { const r = T.cmap + 4 + i * 8; if (dv.getUint16(r) === 3 && dv.getUint16(r + 2) === 1) sub = T.cmap + dv.getUint32(r + 4); }
    if (sub < 0 || dv.getUint16(sub) !== 4) return null;
    const segX2 = dv.getUint16(sub + 6), ends = sub + 14, starts = ends + segX2 + 2, deltas = starts + segX2, ros = deltas + segX2;
    const gid = u => { for (let i = 0; i < segX2 / 2; i++) { const e = dv.getUint16(ends + i * 2); if (u > e) continue; const st = dv.getUint16(starts + i * 2); if (u < st) return 0;
      const d = dv.getInt16(deltas + i * 2), ro = dv.getUint16(ros + i * 2); if (!ro) return (u + d) & 0xffff; const g = dv.getUint16(ros + i * 2 + ro + (u - st) * 2); return g ? (g + d) & 0xffff : 0; } return 0; };
    const adv = g => dv.getUint16(T.hmtx + Math.min(g, nh - 1) * 4);
    const uni = {}; for (const [u, c] of Object.entries(WA)) uni[c] = +u;
    const widths = []; for (let c = 32; c <= 255; c++) { const u = uni[c] || (c >= 160 || c <= 126 ? c : 0); widths.push(u ? sc(adv(gid(u))) : 0); }
    let ps = ''; const os2 = T['OS/2'];
    const asc = sc(dv.getInt16(T.hhea + 4)), desc = sc(dv.getInt16(T.hhea + 6)), cap = os2 !== undefined && dv.getUint16(os2) >= 2 ? sc(dv.getInt16(os2 + 88)) : Math.round(asc * 0.7);
    const macStyle = dv.getUint16(T.head + 44);
    if (T.name !== undefined) { const nm = T.name, cnt = dv.getUint16(nm + 2), so = nm + dv.getUint16(nm + 4);
      for (let i = 0; i < cnt; i++) { const r = nm + 6 + i * 12; if (dv.getUint16(r + 6) !== 6) continue; const pid = dv.getUint16(r), len = dv.getUint16(r + 8), off = dv.getUint16(r + 10);
        let t = ''; if (pid === 3 || pid === 0) for (let k = 0; k < len; k += 2) t += String.fromCharCode(dv.getUint16(so + off + k)); else for (let k = 0; k < len; k++) t += String.fromCharCode(u8[so + off + k]); if (t) { ps = t; break; } } }
    return {widths, bbox, asc, desc, cap, ps, bold: !!(macStyle & 1), italic: !!(macStyle & 2)};
  } catch { return null; }
}
// text to Windows (WinAnsi) codes; letters it cannot hold become '?'
const WA = {0x20AC:128,0x201A:130,0x192:131,0x201E:132,0x2026:133,0x2020:134,0x2021:135,0x2C6:136,0x2030:137,0x160:138,0x2039:139,0x152:140,0x17D:142,0x2018:145,0x2019:146,0x201C:147,0x201D:148,0x2022:149,0x2013:150,0x2014:151,0x2DC:152,0x2122:153,0x161:154,0x203A:155,0x153:156,0x17E:158,0x178:159};
const winAnsi = t => [...String(t).normalize('NFC')].map(ch => { const u = ch.codePointAt(0); return u >= 32 && u <= 126 ? u : u >= 160 && u <= 255 ? u : WA[u] || 63; });
const D = (...kv) => { const m = new Map(); for (let i = 0; i < kv.length; i += 2) if (kv[i + 1] !== undefined) m.set(kv[i], kv[i + 1]); return m; };

/* ---------- matrices ---------- */
const mul = (a, b) => [a[0] * b[0] + a[1] * b[2], a[0] * b[1] + a[1] * b[3], a[2] * b[0] + a[3] * b[2], a[2] * b[1] + a[3] * b[3], a[4] * b[0] + a[5] * b[2] + b[4], a[4] * b[1] + a[5] * b[3] + b[5]];
const ap = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
const inv = m => { const d = m[0] * m[3] - m[1] * m[2] || 1; return [m[3] / d, -m[1] / d, -m[2] / d, m[0] / d, (m[2] * m[5] - m[3] * m[4]) / d, (m[1] * m[4] - m[0] * m[5]) / d]; };

/* ---------- content streams: find each painting operation and where it is ---------- */
function parseContent(bytes){
  const L = new Lexer(bytes), ops = []; let args = [], prevEnd = 0;
  for (;;) {
    L.skip(); if (L.p >= bytes.length) break;
    const v = L.obj(false);
    if (v === undefined) break;
    if (v instanceof Op) {
      if (v.s === 'BI') { // inline image: its data is binary, find EI
        const d = new Map(); for (;;) { const k = L.obj(false); if (k === undefined || (k instanceof Op && k.s === 'ID')) break; if (k instanceof Name) d.set(k.s, L.obj(false)); }
        let p = L.p + 1; // one white-space byte after ID
        for (; p < bytes.length - 1; p++) if (bytes[p] === 69 && bytes[p + 1] === 73 && WS[bytes[p - 1]] && (p + 2 >= bytes.length || WS[bytes[p + 2]] || DL[bytes[p + 2]])) break;
        L.p = Math.min(bytes.length, p + 2);
        ops.push({op: 'BI', args: [d], s: prevEnd, e: L.p}); prevEnd = L.p; args = []; continue;
      }
      ops.push({op: v.s, args, s: prevEnd, e: L.p}); prevEnd = L.p; args = [];
    } else args.push(v);
  }
  return {ops, tail: prevEnd};
}
// widths of the standard fonts (codes 32-126), for PDFs that use them without listing widths
const STDW = {"H":[278,278,355,556,556,889,667,191,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,278,278,584,584,584,556,1015,667,667,722,722,667,611,778,722,278,500,667,556,833,722,778,667,778,722,667,611,722,667,944,667,667,611,278,278,278,469,556,333,556,556,500,556,556,278,556,556,222,222,500,222,833,556,556,556,556,333,500,278,556,500,722,500,500,500,334,260,334,584],"HB":[278,333,474,556,556,889,722,238,333,333,389,584,278,333,278,278,556,556,556,556,556,556,556,556,556,556,333,333,584,584,584,611,975,722,722,722,722,667,611,778,722,278,556,722,611,833,722,778,667,778,722,667,611,722,667,944,667,667,611,333,278,333,584,556,333,556,611,556,611,556,333,611,611,278,278,556,278,889,611,611,611,611,389,556,333,611,556,778,556,556,500,389,280,389,584],"TR":[250,333,408,500,500,833,778,180,333,333,500,564,250,333,250,278,500,500,500,500,500,500,500,500,500,500,278,278,564,564,564,444,921,722,667,667,722,611,556,722,722,333,389,722,611,889,722,722,556,722,667,556,611,722,722,944,722,722,611,333,278,333,469,500,333,444,500,444,500,444,333,500,500,278,278,500,278,778,500,500,500,500,333,389,278,500,500,722,500,500,444,480,200,480,541],"TB":[250,333,555,500,500,1000,833,278,333,333,500,570,250,333,250,278,500,500,500,500,500,500,500,500,500,500,333,333,570,570,570,500,930,722,667,722,722,667,611,778,778,389,500,778,667,944,722,778,611,778,722,556,667,722,722,1000,722,722,667,333,278,333,581,500,333,500,556,444,556,444,333,500,556,278,333,556,278,833,556,500,556,556,444,389,333,556,500,722,500,500,444,394,220,394,520],"TI":[250,333,420,500,500,833,778,214,333,333,500,675,250,333,250,278,500,500,500,500,500,500,500,500,500,500,333,333,675,675,675,500,920,611,611,667,722,611,611,722,722,333,444,667,556,833,667,722,611,722,611,500,556,722,611,833,611,556,556,389,278,389,422,500,333,500,500,444,500,444,278,500,500,278,278,444,278,722,500,500,500,500,389,389,278,500,444,667,444,444,389,400,275,400,541]};
const stdWidths = name => { name = name || ''; if (/courier/i.test(name)) return null; const b = /bold|black|heavy/i.test(name);
  return /times|serif|roman|georgia|garamond/i.test(name) ? (b ? STDW.TB : /italic|oblique/i.test(name) ? STDW.TI : STDW.TR) : b ? STDW.HB : STDW.H; };
const PATHC = new Set(['m', 'l', 'c', 'v', 'y', 'h', 're']), PAINT = new Set(['S', 's', 'f', 'F', 'f*', 'B', 'B*', 'b', 'b*']), SHOW = new Set(['Tj', 'TJ', "'", '"']);

/* ---------- the whole job ---------- */
async function build(bytes, opts){
  DROP = null;
  const pdf = new PDF(bytes); await pdf.load();
  const warn = [], stats = {mcids: 0, artifacts: 0, untaggedText: 0, pages: 0};
  const pageRefs = await pdf.pages();
  let next = pdf.trailer.get('Size') || (Math.max(...pdf.xref.keys()) + 1);
  const out = new Map(); // object number -> bytes of the new object
  const put = (num, val, stream) => { out.set(num, {val, stream}); return new Ref(num, 0); };
  const alloc = () => new Ref(next++, 0);
  const mc = new Map(); // key -> [{pi, mcid}]
  const pageInfo = [];
  let ocrFont = null; // Helvetica, for the invisible OCR text (text that is never drawn needs no font program)
  const fontsMissing = new Set(), missingInfo = new Map(); // name -> where the font lives, so its program can be added

  // grouped objects (form XObjects) from an earlier tagging carry their own old tags: take those out, so only the new tags count
  const cleaned = new Set();
  const cleanForm = async ref => {
    if (!(ref instanceof Ref) || cleaned.has(ref.n)) return; cleaned.add(ref.n);
    const x = await pdf.get(ref); if (!(x instanceof Stream)) return;
    let data; try { data = await pdf.decode(x); } catch { return; }
    const had = x.dict.has('StructParent') || x.dict.has('StructParents');
    if (!had && !/\b(BDC|BMC)\b/.test(dec.decode(data))) return;
    const {ops, tail} = parseContent(data), stack = [], chunks = []; let changed = had;
    for (const o of ops) {
      if (o.op === 'BDC' || o.op === 'BMC') { const oc = o.args[0]?.s === 'OC'; stack.push(oc); if (!oc) { chunks.push(enc.encode(' ')); changed = true; continue; } }
      else if (o.op === 'EMC') { if (!stack.pop()) { chunks.push(enc.encode(' ')); changed = true; continue; } }
      chunks.push(data.subarray(o.s, o.e));
    }
    if (!changed) return;
    chunks.push(data.subarray(tail));
    const n = chunks.reduce((a, c) => a + c.length, 0), nd = new Uint8Array(n); let q = 0; for (const c of chunks) { nd.set(c, q); q += c.length; }
    const comp = await deflate(nd), d = new Map(x.dict); d.delete('StructParent'); d.delete('StructParents'); d.delete('DecodeParms'); d.set('Filter', N('FlateDecode'));
    put(ref.n, d, comp);
  };
  const fk = new Map(), tuDone = new Set();
  const formKind = async (ref, x) => { const n = ref instanceof Ref ? ref.n : -1; if (fk.has(n)) return fk.get(n);
    let k = 'form'; try { const t = dec.decode(await pdf.decode(x)); k = /(^|[\s\]>)])(Tj|TJ|'|")(?=[\s(<\[]|$)/.test(t) ? 'form' : /(^|\s)(Do|BI)(\s|$)/.test(t) ? 'image' : 'path'; } catch {}
    fk.set(n, k); return k; };
  for (let pi = 0; pi < pageRefs.length; pi++) {
    if (opts.only && !opts.only.has(pi)) continue;
    const ref = pageRefs[pi], plan = opts.pages[pi];
    const page = new Map(await pdf.get(ref));
    const res = (await pdf.inherited(ref, 'Resources')) || new Map();
    const xo = (await pdf.get(res.get('XObject'))) || new Map(), fonts = (await pdf.get(res.get('Font'))) || new Map();
    const fontInfo = new Map();
    for (const [k, fr] of fonts) { const f = await pdf.get(fr); if (!(f instanceof Map)) continue; const st = f.get('Subtype')?.s;
      let fdRef = f.get('FontDescriptor'); if (st === 'Type0') { const df = await pdf.get(((await pdf.get(f.get('DescendantFonts'))) || [])[0]); fdRef = df ? df.get('FontDescriptor') : null; }
      const fd = await pdf.get(fdRef);
      // CIDSet and CharSet are optional lists of the glyphs in a font, and often wrong; PDF/UA fails a wrong one, so they are taken out
      if (fd instanceof Map && fdRef instanceof Ref && (fd.has('CIDSet') || fd.has('CharSet')) && !out.has(fdRef.n)) { const nd = new Map(fd); nd.delete('CIDSet'); nd.delete('CharSet'); put(fdRef.n, nd); }
      // a simple font with no ToUnicode (common in LaTeX papers): add one from the characters the reader saw, so the text can be read out
      const base0 = f.get('BaseFont')?.s || '';
      if (opts.toUnicode && fr instanceof Ref && st !== 'Type0' && opts.toUnicode[base0] && !tuDone.has(fr.n)) {
        tuDone.add(fr.n); const m = {...opts.toUnicode[base0]};
        // a ToUnicode that is already there wins, unless it is missing a code or gives a private-use character
        const old = f.has('ToUnicode') ? await pdf.get(f.get('ToUnicode')) : null; let gaps = !old;
        if (old instanceof Stream) { try { const t = dec.decode(await pdf.decode(old)), have = {};
          const hexU = h => { let o = ''; for (let i = 0; i + 4 <= h.length; i += 4) o += String.fromCharCode(parseInt(h.substr(i, 4), 16)); return o; };
          for (const sec of t.matchAll(/beginbfchar([^]*?)endbfchar/g)) for (const x of sec[1].matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g)) have[parseInt(x[1], 16)] = hexU(x[2]);
          for (const sec of t.matchAll(/beginbfrange([^]*?)endbfrange/g)) for (const x of sec[1].matchAll(/<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>/g)) { const a0 = parseInt(x[1], 16), a1 = parseInt(x[2], 16), d0 = parseInt(x[3], 16); for (let c = a0; c <= a1 && c - a0 < 256; c++) have[c] = String.fromCharCode(d0 + c - a0); }
          for (const c of Object.keys(m)) if (have[c] == null || /^[\uE000-\uF8FF]+$/.test(have[c])) gaps = true;
          for (const [c, u] of Object.entries(have)) if (m[c] == null || !/^[\uE000-\uF8FF]+$/.test(u)) m[c] = u;
        } catch { gaps = false; } }
        const codes = Object.keys(m).map(Number).filter(c => c >= 0 && c < 256).sort((a, b) => a - b);
        if (codes.length && gaps) {
          const hx = c => c.toString(16).toUpperCase().padStart(2, '0'), u16 = t => [...t].map(ch => { const cp = ch.codePointAt(0); if (cp < 0x10000) return cp.toString(16).toUpperCase().padStart(4, '0'); const v = cp - 0x10000; return ((0xD800 + (v >> 10)).toString(16) + (0xDC00 + (v & 1023)).toString(16)).toUpperCase(); }).join('');
          let cm = '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<00> <FF>\nendcodespacerange\n';
          for (let i = 0; i < codes.length; i += 100) { const part = codes.slice(i, i + 100); cm += `${part.length} beginbfchar\n` + part.map(c => `<${hx(c)}> <${u16(m[c])}>`).join('\n') + '\nendbfchar\n'; }
          cm += 'endcmap\nCMapName currentdict /CIDInit defineresource pop\nend\nend\n';
          const tr = alloc(); put(tr.n, D('Filter', N('FlateDecode')), await deflate(enc.encode(cm)));
          const nf = out.has(fr.n) ? new Map(out.get(fr.n).val) : new Map(f); nf.set('ToUnicode', tr); put(fr.n, nf); stats.toUnicode = (stats.toUnicode || 0) + 1;
        }
      }
      const missing = st !== 'Type3' && !(fd && (fd.get('FontFile') || fd.get('FontFile2') || fd.get('FontFile3')));
      const info = {two: st === 'Type0', missing: missing ? (f.get('BaseFont')?.s || k).replace(/^[A-Z]{6}\+/, '') : null, scale: 0.001};
      if (missing && !missingInfo.has(info.missing)) missingInfo.set(info.missing, {fr, f, fd, fdRef, st});
      // glyph widths, so each letter's place on the page is known (needed to split text that runs across table cells)
      try {
        if (st === 'Type0') {
          const df = await pdf.get(((await pdf.get(f.get('DescendantFonts'))) || [])[0]); info.dw = (df && await pdf.get(df.get('DW'))) ?? 1000; info.cw = new Map();
          const W = df ? await pdf.get(df.get('W')) : null;
          if (Array.isArray(W)) for (let j = 0; j < W.length;) { const a = await pdf.get(W[j]), b = await pdf.get(W[j + 1]);
            if (Array.isArray(b)) { for (let q2 = 0; q2 < b.length; q2++) info.cw.set(a + q2, await pdf.get(b[q2])); j += 2; }
            else { const w = await pdf.get(W[j + 2]); for (let c = a; c <= b && c - a < 65536; c++) info.cw.set(c, w); j += 3; } }
        } else {
          const ws = await pdf.get(f.get('Widths'));
          if (Array.isArray(ws)) { info.first = (await pdf.get(f.get('FirstChar'))) || 0; info.w = []; for (const x of ws) info.w.push(+(await pdf.get(x)) || 0); info.mw = (fd instanceof Map && await pdf.get(fd.get('MissingWidth'))) || 0; }
          else { const base = f.get('BaseFont')?.s; info.std = stdWidths(base); info.mono = /courier/i.test(base || ''); }
          if (st === 'Type3') { const fm = await pdf.get(f.get('FontMatrix')); if (Array.isArray(fm)) info.scale = fm[0]; }
        }
      } catch {}
      fontInfo.set(k, info); }
    // the page's content, all streams joined
    let cont = await pdf.get(page.get('Contents')); const parts = [];
    for (const c of Array.isArray(cont) ? cont : cont ? [cont] : []) { const s = await pdf.get(c); if (s instanceof Stream) { try { parts.push(await pdf.decode(s)); } catch (e) { throw new Error(`page ${pi + 1}: ${e.message}`); } } }
    const total = parts.reduce((n, p) => n + p.length + 1, 0); let data = new Uint8Array(total); let k = 0; for (const p of parts) { data.set(p, k); k += p.length; data[k++] = 10; }
    // a scanned page read by OCR: invisible text (render mode 3) is laid over the picture, so the tags hold real words;
    // each figure block gets the part of the scan inside it drawn again (clipped, on top, so the page looks the same) to be its content
    const forced = new Map();
    if (plan.ocr && (plan.ocr.words.length || plan.ocr.figs.length)) {
      const pre = parseContent(data).ops; let c = [1, 0, 0, 1, 0, 0], big = null; const st = [];
      for (let i = 0; i < pre.length; i++) { const {op, args} = pre[i];
        if (op === 'q') st.push(c); else if (op === 'Q') c = st.pop() || [1, 0, 0, 1, 0, 0]; else if (op === 'cm' && args.length >= 6) c = mul(args.slice(-6), c);
        else if (op === 'Do') { const x = await pdf.get(xo.get(args[0]?.s)); if (x instanceof Stream && x.dict.get('Subtype')?.s === 'Image') { const a = Math.abs(c[0] * c[3] - c[1] * c[2]); if (!big || a > big.a) big = {a, name: args[0], ctm: c, i}; } } }
      const [a, b, cc, d, e, f] = plan.vpT, det = a * d - b * cc, inv = (x, y) => [(d * (x - e) - cc * (y - f)) / det, (-b * (x - e) + a * (y - f)) / det];
      const F = n => (Math.abs(n) < 1e-6 ? 0 : +n.toFixed(4)), figKeys = [];
      let s = '\n';
      if (big) for (const fg of plan.ocr.figs) { const p = [inv(fg.x, fg.y), inv(fg.x + fg.w, fg.y + fg.h)], x0 = Math.min(p[0][0], p[1][0]), y0 = Math.min(p[0][1], p[1][1]), x1 = Math.max(p[0][0], p[1][0]), y1 = Math.max(p[0][1], p[1][1]);
        s += `q ${F(x0)} ${F(y0)} ${F(x1 - x0)} ${F(y1 - y0)} re W n ${big.ctm.map(F).join(' ')} cm ${ser(big.name)} Do Q\n`; figKeys.push(fg.key); }
      if (plan.ocr.words.length) {
        let fname = 'OCRf'; while (fonts.has(fname)) fname += 'x';
        if (!ocrFont) ocrFont = put(alloc().n, D('Type', N('Font'), 'Subtype', N('Type1'), 'BaseFont', N('Helvetica'), 'Encoding', N('WinAnsiEncoding')));
        const nf = new Map(fonts); nf.set(fname, ocrFont); const nres = new Map(res); nres.set('Font', nf); page.set('Resources', nres);
        fontInfo.set(fname, {two: false, missing: null, scale: 0.001, std: STDW.H});
        s += `BT 3 Tr /${fname} 1 Tf\n`;
        for (const w of plan.ocr.words) {
          const L = Math.hypot(w.x1 - w.x0, w.y1 - w.y0) || 1, ux = (w.x1 - w.x0) / L, uy = (w.y1 - w.y0) / L;
          const p0 = inv(w.x0, w.y0), p1 = inv(w.x1, w.y1), pu = inv(w.x0 + uy * w.size, w.y0 - ux * w.size);
          const bx = p1[0] - p0[0], by = p1[1] - p0[1], bl = Math.hypot(bx, by) || 1, vx = pu[0] - p0[0], vy = pu[1] - p0[1], S = Math.hypot(vx, vy) || 1;
          const bytes = winAnsi(w.t); let sum = 0; for (const ch of bytes) sum += ch >= 32 && ch <= 126 ? STDW.H[ch - 32] : 556;
          const tz = Math.max(1, Math.min(1000, bl / (sum / 1000 * S) * 100));
          const all = w.sp ? [...bytes, 32] : bytes;
          s += `${F(bx / bl * S)} ${F(by / bl * S)} ${F(vx)} ${F(vy)} ${F(p0[0])} ${F(p0[1])} Tm ${F(tz)} Tz (${all.map(ch => ch === 40 || ch === 41 || ch === 92 ? '\\' + String.fromCharCode(ch) : ch < 32 || ch > 126 ? '\\' + ch.toString(8).padStart(3, '0') : String.fromCharCode(ch)).join('')}) Tj\n`;
        }
        s += 'ET\n';
      }
      const add = enc.encode(s), nd2 = new Uint8Array(2 + data.length + 3 + add.length);
      nd2.set(enc.encode('q\n'), 0); nd2.set(data, 2); nd2.set(enc.encode('\nQ\n'), 2 + data.length); nd2.set(add, 5 + data.length); data = nd2;
      if (big) forced.set(big.i + 1, null); // the scan itself is background: the words and figures above carry the content
      const ops2 = parseContent(data).ops; let fk2 = 0;
      for (let i = pre.length + 2; i < ops2.length && fk2 < figKeys.length; i++) if (ops2[i].op === 'Do') forced.set(i, figKeys[fk2++]);
      stats.ocrWords = (stats.ocrWords || 0) + plan.ocr.words.length;
    }
    const {ops, tail} = parseContent(data);
    const vpT = plan.vpT, ctmStack = []; let ctm = [1, 0, 0, 1, 0, 0];
    let tm = [1, 0, 0, 1, 0, 0], tlm = tm, fs = 0, th = 1, tl = 0, font = null, pathStart = -1, pathPts = [];
    const vp = (x, y) => ap(vpT, ...ap(ctm, x, y));
    const keyOf = new Array(ops.length).fill(undefined), startOf = new Array(ops.length).fill(-1);
    const markStack = []; const strip = new Set(), keep = new Set(), clip = new Set(); // clip: clipping paths, kept out of every tag so they never show as "Path" in a tag
    const tobj = new Int32Array(ops.length).fill(-1), blank = new Set(); let curBT = -1; // which text object each op is in; show ops that draw only spaces
    let tc = 0, tw = 0;
    const gw = code => { const F = font; if (!F) return 500; if (F.two) return F.cw?.get(code) ?? F.dw ?? 1000;
      if (F.w) { const k2 = code - F.first; return k2 >= 0 && k2 < F.w.length ? F.w[k2] : F.mw; } if (F.mono) return 600; if (F.std) return code >= 32 && code <= 126 ? F.std[code - 32] : 500; return 500; };
    // every glyph of a show op, with where it starts and ends along the line (text space), and the op's total advance
    const layout = elems => { const out = []; let x = 0, k3 = 0; const sc = font ? font.scale : 0.001;
      elems.forEach((el, ei) => {
        if (typeof el === 'number') { x -= el / 1000 * fs * th; return; }
        if (!(el instanceof Str)) return; const b = el.b, two = font && font.two;
        for (let j = 0; j < b.length; j += two ? 2 : 1) { const code = two ? (b[j] << 8) | (b[j + 1] || 0) : b[j];
          const w = (gw(code) * sc * fs + tc + (!two && code === 32 ? tw : 0)) * th; out.push({ei, j, n: two ? 2 : 1, x0: x, x1: x + Math.max(w - tc * th, 0)}); x += w; }
      }); return {glyphs: out, adv: x}; };
    const glyphPt = x => { const m = mul(tm, ctm); return ap(vpT, ...ap(m, x, 0.3 * fs)); };
    const splitOf = new Map();
    const showAdvance = (s, adj = 0) => { const n = s instanceof Str ? (font && font.two ? s.b.length / 2 : s.b.length) : 0; return (n * 0.5 * fs - adj / 1000 * fs) * th; };
    const textPt = () => { const m = mul(tm, ctm); return ap(vpT, ...ap(m, 0.25 * fs, 0.3 * fs)); };
    const move = (tx, ty) => { tlm = mul([1, 0, 0, 1, tx, ty], tlm); tm = tlm; };
    for (let i = 0; i < ops.length; i++) {
      const {op, args} = ops[i]; if (op !== 'ET') tobj[i] = curBT;
      if (PATHC.has(op)) { if (pathStart < 0) { pathStart = i; pathPts = []; }
        const nums = args.filter(a => typeof a === 'number');
        if (op === 're' && nums.length === 4) { const [x, y, w, h] = nums; pathPts.push(vp(x, y), vp(x + w, y + h)); } else for (let j = 0; j + 1 < nums.length; j += 2) pathPts.push(vp(nums[j], nums[j + 1]));
        continue; }
      if (op === 'W' || op === 'W*') continue;
      if (PAINT.has(op)) { const xs = pathPts.map(p => p[0]), ys = pathPts.map(p => p[1]);
        const box = xs.length ? {x: Math.min(...xs), y: Math.min(...ys), w: Math.max(...xs) - Math.min(...xs), h: Math.max(...ys) - Math.min(...ys)} : {x: 0, y: 0, w: 0, h: 0};
        keyOf[i] = plan.classify([box.x + box.w / 2, box.y + box.h / 2], 'path', box); startOf[i] = pathStart < 0 ? i : pathStart; pathStart = -1; continue; }
      if (op === 'n') { if (pathStart >= 0) for (let j = pathStart; j <= i; j++) clip.add(j); else clip.add(i); pathStart = -1; continue; }
      pathStart = -1;
      switch (op) {
        case 'q': ctmStack.push(ctm); break;
        case 'Q': ctm = ctmStack.pop() || [1, 0, 0, 1, 0, 0]; break;
        case 'cm': if (args.length >= 6) ctm = mul(args.slice(-6), ctm); break;
        case 'BT': tm = tlm = [1, 0, 0, 1, 0, 0]; curBT = i; break;
        case 'ET': tobj[i] = curBT; curBT = -1; break;
        case 'Tf': font = fontInfo.get(args[0]?.s) || null; fs = typeof args[1] === 'number' ? args[1] : fs; break;
        case 'Tz': th = (args[0] || 100) / 100; break;
        case 'Tc': tc = args[0] || 0; break;
        case 'Tw': tw = args[0] || 0; break;
        case 'TL': tl = args[0] || 0; break;
        case 'Td': move(args[0] || 0, args[1] || 0); break;
        case 'TD': tl = -(args[1] || 0); move(args[0] || 0, args[1] || 0); break;
        case 'Tm': if (args.length >= 6) { tlm = tm = args.slice(-6); } break;
        case 'T*': move(0, -tl); break;
        case "'": case '"': case 'Tj': case 'TJ': {
          if (font && font.missing) fontsMissing.add(font.missing);
          if (op === '"') { tw = args[0] || 0; tc = args[1] || 0; }
          if (op !== 'Tj' && op !== 'TJ') move(0, -tl);
          const elems = op === 'TJ' ? (Array.isArray(args[0]) ? args[0] : []) : [args[args.length - 1]];
          const {glyphs, adv} = layout(elems);
          startOf[i] = i;
          { const strs = elems.filter(a => a instanceof Str);
            if (!(font && font.two) && strs.every(x => x.b.every(c => c === 32 || c === 160 || c === 9))) blank.add(i); }
          // which block each letter is in; text that runs across two blocks (like table cells on one line) is split between them
          const keyAt = g => plan.classify(glyphPt((g.x0 + g.x1) / 2), 'text');
          if (glyphs.length > 1 && !blank.has(i)) {
            const k0 = keyAt(glyphs[0]), k1 = keyAt(glyphs[glyphs.length - 1]);
            if (k0 === k1 && !(plan.inline && glyphs.some(g => keyAt(g) !== k0))) keyOf[i] = k0;
            else {
              const ks = glyphs.map(keyAt), segs = [];
              glyphs.forEach((g, gi) => { const kk = ks[gi]; const isSpace = !(font && font.two) && elems[g.ei].b[g.j] === 32;
                const last = segs[segs.length - 1]; if (last && (last.key === kk || isSpace)) last.to = gi; else segs.push({key: kk, from: gi, to: gi}); });
              if (segs.length === 1) keyOf[i] = segs[0].key;
              else { keyOf[i] = '\u0000split' + i; splitOf.set(i, {op, args, elems, glyphs, segs}); }
            }
          } else keyOf[i] = glyphs.length ? keyAt(glyphs[0]) : plan.classify(glyphPt(0), 'text');
          tm = mul([1, 0, 0, 1, adv, 0], tm); break; }
        case 'Do': { const xr = xo.get(args[0]?.s), x = await pdf.get(xr); const st = x instanceof Stream ? x.dict.get('Subtype')?.s : null;
          let corners;
          if (st === 'Form') { await cleanForm(xr); const bb = (await pdf.get(x.dict.get('BBox'))) || [0, 0, 1, 1], m = (await pdf.get(x.dict.get('Matrix'))) || [1, 0, 0, 1, 0, 0];
            const mm = mul(m, ctm); corners = [[bb[0], bb[1]], [bb[2], bb[3]], [bb[0], bb[3]], [bb[2], bb[1]]].map(([a, b]) => ap(vpT, ...ap(mm, a, b))); }
          else corners = [[0, 0], [1, 1], [0, 1], [1, 0]].map(([a, b]) => vp(a, b));
          const xs = corners.map(c => c[0]), ys = corners.map(c => c[1]), box = {x: Math.min(...xs), y: Math.min(...ys), w: Math.max(...xs) - Math.min(...xs), h: Math.max(...ys) - Math.min(...ys)};
          if (st === 'Form' && box.w * box.h > plan.area * 0.5) warn.push(`Page ${pi + 1} draws much of its content as one grouped object, so it was tagged as one piece.`);
          // a grouped object with no text in it is drawing (lines, shading) or a picture, and is treated like one
          let kd = st === 'Form' ? await formKind(xr, x) : 'image';
          keyOf[i] = forced.has(i) ? forced.get(i) : plan.classify([box.x + box.w / 2, box.y + box.h / 2], kd, box); startOf[i] = i; break; }
        case 'BI': { const corners = [[0, 0], [1, 1]].map(([a, b]) => vp(a, b)); const box = {x: Math.min(corners[0][0], corners[1][0]), y: Math.min(corners[0][1], corners[1][1]), w: Math.abs(corners[1][0] - corners[0][0]), h: Math.abs(corners[1][1] - corners[0][1])};
          keyOf[i] = plan.classify([box.x + box.w / 2, box.y + box.h / 2], 'image', box); startOf[i] = i; break; }
        case 'sh': keyOf[i] = null; startOf[i] = i; break;
        case 'BDC': case 'BMC': { const tag = args[0]?.s; if (tag === 'OC') { markStack.push(true); keep.add(i); } else { markStack.push(false); strip.add(i); } break; }
        case 'EMC': { const kept = markStack.pop(); (kept ? keep : strip).add(i); break; }
      }
    }
    // a show op that draws only spaces belongs with the text next to it in the same text object, so no tag gets a stray space of its own
    for (const i of blank) {
      let k;
      for (let j = i - 1; j >= 0 && tobj[j] === tobj[i] && tobj[i] >= 0; j--) if (keyOf[j] !== undefined && SHOW.has(ops[j].op) && !blank.has(j) && !splitOf.has(j)) { k = keyOf[j]; break; }
      if (k === undefined) for (let j = i + 1; j < ops.length && tobj[j] === tobj[i] && tobj[i] >= 0; j++) if (keyOf[j] !== undefined && SHOW.has(ops[j].op) && !blank.has(j) && !splitOf.has(j)) { k = keyOf[j]; break; }
      // no other text in its text object: go with the nearest real text before it (or after it), if that is on the same line or block
      if (k === undefined) { const near = d => { for (let j = i + d; j >= 0 && j < ops.length; j += d) if (SHOW.has(ops[j].op) && !blank.has(j) && !splitOf.has(j) && keyOf[j] !== undefined) return keyOf[j]; return undefined; };
        const a = near(-1), b = near(1); k = a !== undefined && a !== null ? (b === undefined || b === null || b === a ? a : a) : b; }
      keyOf[i] = k === undefined ? null : k;
    }
    // group into runs: one marked-content sequence per block piece where possible, even across lines and graphics groups,
    // so a figure is one whole piece and a paragraph is not split line by line
    const BREAK = new Set(['q', 'Q', 'BT', 'ET']);
    const absorbed = new Set(); // drawn lines and shapes are never folded into a text tag: they stay background
    const cand = []; let cur = null;
    for (let i = 0; i < ops.length; i++) {
      if (keep.has(i) || clip.has(i)) { cur = null; continue; }
      if (keyOf[i] === undefined) continue;
      if (cur && cur.key === keyOf[i] && startOf[i] > cur.mem[cur.mem.length - 1]) { cur.mem.push(i); continue; }
      cur = {key: keyOf[i], mem: [i]}; cand.push(cur);
    }
    const keyedIn = (a, b) => { for (let j = a; j <= b; j++) if (keyOf[j] !== undefined || keep.has(j) || clip.has(j)) return true; return false; };
    const etOf = t => { for (let j = t + 1; j < ops.length; j++) if (ops[j].op === 'ET') return j; return -1; };
    const runs = [];
    for (const c of cand) {
      let start = startOf[c.mem[0]], end = c.mem[c.mem.length - 1], ok = true;
      const ts = tobj[start], te = tobj[end];
      if (ts !== te || ts < 0 && te < 0) {
        if (ts >= 0) { if (keyedIn(ts, start - 1)) ok = false; else start = ts; }
        if (te >= 0) { const et = etOf(te); if (et < 0 || keyedIn(end + 1, et)) ok = false; else end = et; }
      }
      if (ok) { runs.push({key: c.key, start, end}); continue; }
      // could not keep it whole without cutting a text object: split it the safe way
      let r = null; const mine = [];
      for (const i of c.mem) { if (r && !BREAK_BETWEEN(r.end, startOf[i])) { r.end = i; continue; } r = {key: c.key, start: startOf[i], end: i}; runs.push(r); mine.push(r); }
      // folded-in decoration that ended up between the pieces goes back to being background
      for (let j = c.mem[0]; j <= c.mem[c.mem.length - 1]; j++) if (absorbed.has(j) && !mine.some(x => j >= x.start && j <= x.end)) runs.push({key: null, start: startOf[j], end: j});
    }
    function BREAK_BETWEEN(a, b){ for (let j = a + 1; j < b; j++) if (BREAK.has(ops[j].op)) return true; return false; }
    const before = new Map(), after = new Map(); let mcid = 0; const parentArr = [];
    const pieceText = new Map(); // op index -> replacement bytes for a split show op
    for (const r of runs) {
      if (typeof r.key === 'string' && r.key.startsWith('\u0000split')) {
        const i = +r.key.slice(6), S = splitOf.get(i); let txt2 = '';
        S.segs.forEach((sg, si) => {
          // the elements of this piece: each number goes with the letter before it; strings are cut at the piece's first and last letter
          const owner = gi => S.segs.findIndex(x => gi >= x.from && gi <= x.to), parts = [];
          let gi = 0;
          for (let ei = 0; ei < S.elems.length; ei++) { const el = S.elems[ei];
            if (typeof el === 'number') { if (Math.max(0, owner(gi - 1)) === si) parts.push(el); continue; }
            if (!(el instanceof Str)) continue;
            let from = -1, to = -1;
            while (gi < S.glyphs.length && S.glyphs[gi].ei === ei) { if (owner(gi) === si) { const g = S.glyphs[gi]; if (from < 0) from = g.j; to = g.j + g.n; } gi++; }
            if (from >= 0) parts.push(new Str(el.b.subarray(from, to))); }
          const body = ser(parts) + ' TJ';
          const head = si === 0 && S.op === "'" ? 'T* ' : si === 0 && S.op === '"' ? `${NUMF(S.args[0] || 0)} Tw ${NUMF(S.args[1] || 0)} Tc T* ` : '';
          if (sg.key === null) { txt2 += `\n/Artifact BMC ${head}${body} EMC\n`; stats.artifacts++; return; }
          const id = mcid++, tag = opts.tagOf(sg.key);
          txt2 += `\n${nameEsc(tag)} <</MCID ${id}>> BDC ${head}${body} EMC\n`;
          if (!mc.has(sg.key)) mc.set(sg.key, []); mc.get(sg.key).push({pi, mcid: id}); parentArr[id] = sg.key; stats.mcids++;
        });
        pieceText.set(i, txt2); continue;
      }
      if (r.key === null) { before.set(r.start, (before.get(r.start) || '') + '\n/Artifact BMC\n'); after.set(r.end, (after.get(r.end) || '') + '\nEMC\n'); stats.artifacts++; continue; }
      const id = mcid++; const tag = opts.tagOf(r.key);
      before.set(r.start, (before.get(r.start) || '') + `\n${nameEsc(tag)} <</MCID ${id}>> BDC\n`); after.set(r.end, (after.get(r.end) || '') + '\nEMC\n');
      if (!mc.has(r.key)) mc.set(r.key, []); mc.get(r.key).push({pi, mcid: id}); parentArr[id] = r.key; stats.mcids++;
    }
    const chunks = [];
    for (let i = 0; i < ops.length; i++) {
      if (before.has(i)) chunks.push(enc.encode(before.get(i)));
      chunks.push(strip.has(i) ? enc.encode(' ') : pieceText.has(i) ? enc.encode(pieceText.get(i)) : data.subarray(ops[i].s, ops[i].e));
      if (after.has(i)) chunks.push(enc.encode(after.get(i)));
    }
    chunks.push(data.subarray(tail));
    stats.untaggedText += plan.untagged ? plan.untagged() : 0;
    const len = chunks.reduce((n, c) => n + c.length, 0), nd = new Uint8Array(len); let q = 0; for (const c of chunks) { nd.set(c, q); q += c.length; }
    const comp = await deflate(nd), cref = alloc();
    put(cref.n, D('Length', comp.length, 'Filter', N('FlateDecode')), comp);
    page.set('Contents', cref); page.set('StructParents', pi); page.set('Tabs', N('S'));
    pageInfo[pi] = {ref, page, parentArr, vpT};
    stats.pages++;
  }

  /* ---------- fonts: add the program of each font the pages use but the file does not carry ---------- */
  const fontsEmbedded = [];
  if (opts.getFont) for (const name of [...fontsMissing]) {
    const M = missingInfo.get(name); if (!M || M.st !== 'TrueType' || !(M.fd instanceof Map)) continue;
    let prog = null; try { prog = await opts.getFont(name, {flags: M.fd.get('Flags') || 0}); } catch {}
    if (!prog || !prog.length) continue;
    const fileRef = alloc(), comp = await deflate(prog);
    put(fileRef.n, D('Length1', prog.length, 'Filter', N('FlateDecode')), comp);
    const base = M.fdRef instanceof Ref && out.has(M.fdRef.n) ? out.get(M.fdRef.n).val : M.fd, nd = new Map(base);
    nd.set('FontFile2', fileRef); nd.delete('CIDSet'); nd.delete('CharSet');
    if (M.fdRef instanceof Ref) put(M.fdRef.n, nd);
    else if (M.fr instanceof Ref) { const fb = out.has(M.fr.n) ? out.get(M.fr.n).val : M.f, nf = new Map(fb); nf.set('FontDescriptor', nd); put(M.fr.n, nf); }
    else continue;
    fontsMissing.delete(name); fontsEmbedded.push(name);
  }

  /* ---------- form fields: the fields set up in the tool are written into the form (AcroForm), each with its tooltip, name, flags and box ---------- */
  const widgetOf = new Map(), handled = new Set(); // block id -> {ref, dict}; widgets that get their Form tag from a block
  let acroOut = null;
  if (opts.forms && (opts.forms.some(f => f && f.length) || opts.only)) {
    const root0 = await pdf.get(pdf.trailer.get('Root')), acroRef = root0.get('AcroForm'), acro0 = await pdf.get(acroRef);
    const acro = new Map(acro0 instanceof Map ? acro0 : []);
    let top = ((await pdf.get(acro.get('Fields'))) || []).slice();
    const latest = async r => r instanceof Ref ? (out.has(r.n) ? out.get(r.n).val : await pdf.get(r)) : r;
    const edited = new Map(); // object number -> dict being changed (written at the end)
    const ed = async r => { if (!(r instanceof Ref)) return null; if (!edited.has(r.n)) { const v = await latest(r); if (!(v instanceof Map)) return null; edited.set(r.n, new Map(v)); } return edited.get(r.n); };
    const INH = ['FT', 'Ff', 'V', 'DV', 'DA', 'Q', 'Opt', 'MaxLen', 'TU', 'AA', 'DR'];
    const fullName = async r => { const parts = []; let d = await ed(r); for (let i = 0; d && i < 30; i++) { const t = d.get('T'); if (t instanceof Str) parts.unshift(strText(t)); const p = d.get('Parent'); d = p ? await ed(p) : null; } return parts.join('.'); };
    const inhGet = async (r, k) => { let d = await ed(r); for (let i = 0; d && i < 30; i++) { if (d.has(k)) return await pdf.get(d.get(k)); const p = d.get('Parent'); d = p ? await ed(p) : null; } return undefined; };
    const dropKid = async (parentRef, kidRef) => { const p = await ed(parentRef); if (!p) return; const K = ((await pdf.get(p.get('Kids'))) || []).filter(k => !(k instanceof Ref && k.n === kidRef.n)); p.set('Kids', K); return K.length; };
    const unhook = async (fieldRef) => { // take a field out of the form: out of its parent's kids, or out of the top list
      const d = await ed(fieldRef), par = d && d.get('Parent');
      if (par instanceof Ref) { const left = await dropKid(par, fieldRef); if (!left) await unhook(par); }
      else top = top.filter(k => !(k instanceof Ref && k.n === fieldRef.n));
    };
    const pageAnnots = async pi => { const P = pageInfo[pi]; const a = await pdf.get(P.page.get('Annots')); const arr = Array.isArray(a) ? a.slice() : []; P.page.set('Annots', arr); return arr; };
    const helv = alloc(), zadb = alloc(); let usedHelv = false, usedZa = false, helvEmb = null;
    put(helv.n, D('Type', N('Font'), 'Subtype', N('Type1'), 'BaseFont', N('Helvetica'), 'Encoding', N('WinAnsiEncoding')));
    put(zadb.n, D('Type', N('Font'), 'Subtype', N('Type1'), 'BaseFont', N('ZapfDingbats')));
    const apStream = (w, h, body, border) => { const r = alloc(), s = enc.encode((border ? `q 0.5 G 0.75 w 0.375 0.375 ${(w - 0.75).toFixed(2)} ${(h - 0.75).toFixed(2)} re S Q\n` : '') + body);
      put(r.n, D('Type', N('XObject'), 'Subtype', N('Form'), 'BBox', [0, 0, +w.toFixed(2), +h.toFixed(2)], 'Resources', new Map(), 'Length', s.length), s); return r; };
    const checkMark = (w, h) => { const s = Math.min(w, h), ox = (w - s) / 2, oy = (h - s) / 2, p = (x, y) => `${(ox + x * s).toFixed(2)} ${(oy + y * s).toFixed(2)}`;
      return `q 0 g 0 G ${(s * 0.11).toFixed(2)} w 1 J 1 j ${p(0.2, 0.52)} m ${p(0.42, 0.28)} l ${p(0.8, 0.76)} l S Q`; };
    const dot = (w, h) => { const r = Math.min(w, h) * 0.27, cx = w / 2, cy = h / 2, k = r * 0.5523, f = v => v.toFixed(2);
      return `q 0 g ${f(cx + r)} ${f(cy)} m ${f(cx + r)} ${f(cy + k)} ${f(cx + k)} ${f(cy + r)} ${f(cx)} ${f(cy + r)} c ${f(cx - k)} ${f(cy + r)} ${f(cx - r)} ${f(cy + k)} ${f(cx - r)} ${f(cy)} c ${f(cx - r)} ${f(cy - k)} ${f(cx - k)} ${f(cy - r)} ${f(cx)} ${f(cy - r)} c ${f(cx + k)} ${f(cy - r)} ${f(cx + r)} ${f(cy - k)} ${f(cx + r)} ${f(cy)} c f Q`; };
    const FT = {text: 'Tx', check: 'Btn', radio: 'Btn', button: 'Btn', combo: 'Ch', list: 'Ch', sig: 'Sig'};
    const flagsFor = (f, base) => { let ff = base || 0; const bit = (n, on) => { ff = on ? ff | (1 << (n - 1)) : ff & ~(1 << (n - 1)); };
      bit(1, f.ro); bit(2, f.req);
      if (f.t === 'text') { bit(13, f.multi && !f.comb); bit(25, f.comb && f.max > 0); if (f.comb) { bit(14, false); bit(21, false); } }
      if (f.t === 'radio') { bit(16, true); bit(15, true); bit(17, false); }
      if (f.t === 'check') { bit(16, false); bit(17, false); }
      if (f.t === 'combo' || f.t === 'list') { bit(18, f.t === 'combo'); bit(19, f.t === 'combo' && !!f.edit); bit(22, f.t === 'list' && !!f.msel); }
      return ff; };
    const optArr = f => (f.opts || []).map(o => o.e && o.e !== o.d ? [txt(o.e), txt(o.d)] : txt(o.d));
    const typeOf = async wref => { const ft = (await inhGet(wref, 'FT'))?.s, ff = (await inhGet(wref, 'Ff')) || 0;
      return ft === 'Tx' ? 'text' : ft === 'Sig' ? 'sig' : ft === 'Ch' ? (ff & (1 << 17) ? 'combo' : 'list') : ff & (1 << 16) ? 'button' : ff & (1 << 15) ? 'radio' : 'check'; };
    const setFieldProps = async (fd, f, keepFlags, isNew) => { // fd: the field dict (for radio buttons: the group)
      fd.set('FT', N(FT[f.t])); if (isNew) fd.set('T', txt(f.name)); if ((f.tu || '').trim()) fd.set('TU', txt(f.tu.trim())); else fd.delete('TU');
      fd.set('Ff', flagsFor(f, keepFlags));
      if (f.t === 'text') { if (f.max > 0) fd.set('MaxLen', f.max | 0); else fd.delete('MaxLen'); if (!fd.has('DA')) { fd.set('DA', txt('/Helv 0 Tf 0 g')); usedHelv = true; } }
      if (f.t === 'combo' || f.t === 'list') { fd.set('Opt', optArr(f)); if (!fd.has('DA')) { fd.set('DA', txt('/Helv 0 Tf 0 g')); usedHelv = true; } }
    };
    const flatten = async fref => { // a renamed field that sat inside another field moves to the top, keeping what it inherited
      const d = await ed(fref); if (!d || !(d.get('Parent') instanceof Ref)) return;
      for (const k of INH) if (!d.has(k)) { const v = await inhGet(fref, k); if (v !== undefined && v !== null) d.set(k, v); }
      const par = d.get('Parent'); d.delete('Parent'); const left = await dropKid(par, fref); if (!left) await unhook(par);
      top.push(fref);
    };
    const groups = new Map(); // radio group name -> field ref
    const all = []; (opts.forms || []).forEach((list, pi) => (list || []).forEach(f => all.push({...f, pi})));
    // 1. fields that were already in the PDF
    for (const f of all.filter(f => f.src)) {
      if (!pageInfo[f.pi]) continue;
      const wref = new Ref(f.src, 0), w = await ed(wref); if (!w) continue;
      const fref = w.has('T') || !(w.get('Parent') instanceof Ref) ? wref : w.get('Parent'); // the field: the widget itself, or its parent (radio groups, shared fields)
      const was = await typeOf(wref);
      if (f.remove || was !== f.t) { // removed, or its type changed: the old one goes, a changed one is made again below
        const ann = await pageAnnots(f.pi); pageInfo[f.pi].page.set('Annots', ann.filter(a => !(a instanceof Ref && a.n === wref.n)));
        if (fref === wref) await unhook(wref); else { const left = await dropKid(fref, wref); if (!left) await unhook(fref); }
        if (f.remove) continue; f.src = null; f.retyped = true; continue;
      }
      const fd = await ed(fref);
      if (await fullName(fref) !== f.name) { await flatten(fref); fd.set('T', txt(f.name)); }
      const keep = (await inhGet(fref, 'Ff')) || 0;
      if (f.t === 'radio') { groups.set(f.name, fref);
        // this button's own choice value: the name of its "on" look
        const apd = await pdf.get(w.get('AP')), nd = apd instanceof Map ? await pdf.get(apd.get('N')) : null;
        if (nd instanceof Map && f.on) { const cur = [...nd.keys()].find(k => k !== 'Off'); if (cur && cur !== f.on) {
          const ren = async v => { const m = await pdf.get(v); if (!(m instanceof Map)) return v; const o = new Map(); for (const [k, x] of m) o.set(k === cur ? f.on : k, x); return o; };
          const a2 = new Map(apd); for (const k of ['N', 'D', 'R']) if (a2.has(k)) a2.set(k, await ren(a2.get(k))); w.set('AP', a2);
          if (w.get('AS')?.s === cur) w.set('AS', N(f.on)); } }
      }
      if (f.t === 'check' && f.on) { const apd = await pdf.get(w.get('AP')), nd = apd instanceof Map ? await pdf.get(apd.get('N')) : null;
        if (nd instanceof Map) { const cur = [...nd.keys()].find(k => k !== 'Off'); if (cur && cur !== f.on) { const ren = async v => { const m = await pdf.get(v); if (!(m instanceof Map)) return v; const o = new Map(); for (const [k, x] of m) o.set(k === cur ? f.on : k, x); return o; };
          const a2 = new Map(apd); for (const k of ['N', 'D', 'R']) if (a2.has(k)) a2.set(k, await ren(a2.get(k))); w.set('AP', a2); if (w.get('AS')?.s === cur) w.set('AS', N(f.on)); if ((await pdf.get(fd.get('V')))?.s === cur) fd.set('V', N(f.on)); } } }
      await setFieldProps(fd, f, keep);
      const r0 = (await pdf.get(w.get('Rect'))) || [0, 0, 0, 0];
      if (f.rect.some((v, k) => Math.abs(v - [Math.min(r0[0], r0[2]), Math.min(r0[1], r0[3]), Math.max(r0[0], r0[2]), Math.max(r0[1], r0[3])][k]) > 0.5)) w.set('Rect', f.rect.map(v => +v.toFixed(2)));
      w.set('F', ((w.get('F') || 0) & ~(1 | 2 | 32)) | 4); // printable, not hidden
      if (!w.get('P')) w.set('P', pageInfo[f.pi].ref);
      widgetOf.set(f.id, {ref: wref, pi: f.pi});
    }
    // 2. new fields (and ones whose type changed)
    for (const f of all.filter(f => !f.src && !f.remove)) {
      if (!pageInfo[f.pi]) continue;
      const P = pageInfo[f.pi], [x0, y0, x1, y1] = f.rect, w = x1 - x0, h = y1 - y0, wref = alloc();
      const wd = D('Type', N('Annot'), 'Subtype', N('Widget'), 'Rect', f.rect.map(v => +v.toFixed(2)), 'P', P.ref, 'F', 4);
      const mk = new Map(); if (f.border) { mk.set('BC', [0.5, 0.5, 0.5]); wd.set('BS', D('W', 0.75, 'S', N('S'))); } else wd.set('Border', [0, 0, 0]);
      if (f.t === 'radio') {
        let g = groups.get(f.name);
        if (!g) { g = alloc(); groups.set(f.name, g); const gd = new Map(); await setFieldProps(gd, f, 0, true); gd.set('Kids', []); gd.set('V', N('Off')); edited.set(g.n, gd); top.push(g); }
        const gd = await ed(g); gd.set('Kids', [...((await pdf.get(gd.get('Kids'))) || []), wref]);
        wd.set('Parent', g); mk.set('CA', txt('l')); wd.set('DA', txt('/ZaDb 0 Tf 0 g')); usedZa = true;
        wd.set('AS', N('Off')); wd.set('AP', D('N', D(f.on || 'Choice', apStream(w, h, dot(w, h), f.border), 'Off', apStream(w, h, '', f.border))));
      } else {
        await setFieldProps(wd, f, 0, true);
        if (f.t === 'check') { mk.set('CA', txt('4')); wd.set('DA', txt('/ZaDb 0 Tf 0 g')); usedZa = true; wd.set('V', N('Off')); wd.set('AS', N('Off'));
          wd.set('AP', D('N', D(f.on || 'Yes', apStream(w, h, checkMark(w, h), f.border), 'Off', apStream(w, h, '', f.border)))); }
        else wd.set('AP', D('N', apStream(w, h, f.t === 'sig' ? '' : '/Tx BMC EMC', f.border)));
        if (f.t === 'text') wd.set('Q', f.q || 0);
        top.push(wref);
      }
      wd.set('MK', mk);
      edited.set(wref.n, wd);
      (await pageAnnots(f.pi)).push(wref);
      widgetOf.set(f.id, {ref: wref, pi: f.pi});
    }
    // 3. a page-range export keeps only fields that have a widget on an exported page
    if (opts.only) {
      const on = new Set(); for (const P of pageInfo) if (P) { const a = await pdf.get(P.page.get('Annots')); if (Array.isArray(a)) a.forEach(r => r instanceof Ref && on.add(r.n)); }
      const keep = async r => { if (!(r instanceof Ref)) return false; if (on.has(r.n)) return true; const d = await ed(r); const K = d ? await pdf.get(d.get('Kids')) : null; if (!Array.isArray(K)) return false;
        const k2 = []; for (const k of K) if (await keep(k)) k2.push(k); if (k2.length !== K.length) d.set('Kids', k2); return k2.length > 0; };
      const t2 = []; for (const r of top) if (await keep(r)) t2.push(r); top = t2;
    }
    // field looks (appearance streams) often use fonts that are not in the file, such as Helvetica: embed a matching font so PDF/UA passes
    if (opts.getFont) {
      const made = new Map(); // base font name -> new font ref (or null)
      const embedFor = async (f) => {
        const st = f.get('Subtype')?.s, base = f.get('BaseFont')?.s || ''; if (st !== 'Type1' && st !== 'TrueType') return null;
        if (/^(ZapfDingbats|Symbol)$/i.test(base) || /Dingbat|Symbol/i.test(base)) return null;
        const fd = await pdf.get(f.get('FontDescriptor')); if (fd instanceof Map && (fd.has('FontFile') || fd.has('FontFile2') || fd.has('FontFile3'))) return null;
        if (made.has(base)) return made.get(base);
        let prog = null; try { prog = await opts.getFont(base, {flags: (fd instanceof Map && fd.get('Flags')) || 32}); } catch {}
        const m = prog && ttfMetrics(prog); if (!m) { made.set(base, null); return null; }
        const fileRef = alloc(), comp = await deflate(prog); put(fileRef.n, D('Length1', prog.length, 'Filter', N('FlateDecode')), comp);
        const fdr = alloc(), fr = alloc(), name = (m.ps || base).replace(/[^A-Za-z0-9+-]/g, '');
        put(fdr.n, D('Type', N('FontDescriptor'), 'FontName', N(name), 'Flags', 32 | (m.italic ? 64 : 0), 'FontBBox', m.bbox, 'ItalicAngle', m.italic ? -12 : 0, 'Ascent', m.asc, 'Descent', m.desc, 'CapHeight', m.cap, 'StemV', m.bold ? 140 : 80, 'FontFile2', fileRef));
        put(fr.n, D('Type', N('Font'), 'Subtype', N('TrueType'), 'BaseFont', N(name), 'FirstChar', 32, 'LastChar', 255, 'Widths', m.widths, 'Encoding', N('WinAnsiEncoding'), 'FontDescriptor', fdr));
        made.set(base, fr); fontsEmbedded.push(base + ' (form fields)'); return fr;
      };
      const fixRes = async resV => { const res = await pdf.get(resV); if (!(res instanceof Map)) return null; const fonts = await pdf.get(res.get('Font')); if (!(fonts instanceof Map)) return null;
        let ch = false; const nf = new Map(fonts); for (const [k, v] of fonts) { const f = await pdf.get(v); if (!(f instanceof Map)) continue; const r = await embedFor(f); if (r) { nf.set(k, r); ch = true; } }
        if (!ch) return null; const nr = new Map(res); nr.set('Font', nf); return nr; };
      const fixStream = async ref => { if (!(ref instanceof Ref)) return; const x = out.has(ref.n) && out.get(ref.n).stream ? {dict: out.get(ref.n).val, raw: out.get(ref.n).stream} : await pdf.get(ref); if (!(x instanceof Stream) && !(x && x.raw)) return;
        const nr = await fixRes(x.dict.get('Resources')); if (nr) { const d = new Map(x.dict); d.set('Resources', nr); put(ref.n, d, x.raw); } };
      for (const P of pageInfo) { if (!P) continue; const ann = await pdf.get(P.page.get('Annots')); if (!Array.isArray(ann)) continue;
        for (const a of ann) { const w = a instanceof Ref && edited.has(a.n) ? edited.get(a.n) : await pdf.get(a); if (!(w instanceof Map) || w.get('Subtype')?.s !== 'Widget') continue;
          const apd = await pdf.get(w.get('AP')); if (!(apd instanceof Map)) continue;
          for (const k of ['N', 'D', 'R']) { const v = apd.get(k); if (v === undefined) continue; const dv = v instanceof Ref ? await pdf.get(v) : v;
            if (dv instanceof Map) { for (const [, s] of dv) await fixStream(s); } else await fixStream(v); } } }
      const drFonts = await pdf.get(((await pdf.get(acro.get('DR'))) || new Map()).get('Font')); void drFonts;
      helvEmb = await embedFor(D('Subtype', N('Type1'), 'BaseFont', N('Helvetica')));
    }
    for (const [n, d] of edited) put(n, d);
    for (const f of all) { const W = widgetOf.get(f.id); if (W) W.dict = edited.get(W.ref.n); }
    const dr = new Map((await pdf.get(acro.get('DR'))) || []), fonts = new Map((await pdf.get(dr.get('Font'))) || []);
    if (usedHelv || top.length) { const h0 = await pdf.get(fonts.get('Helv')); if (!fonts.has('Helv') || (helvEmb && h0 instanceof Map && h0.get('BaseFont')?.s === 'Helvetica')) fonts.set('Helv', helvEmb || helv); } if (usedZa && !fonts.has('ZaDb')) fonts.set('ZaDb', zadb);
    dr.set('Font', fonts); acro.set('DR', dr); if (!acro.has('DA')) acro.set('DA', txt('/Helv 0 Tf 0 g'));
    acro.set('Fields', top);
    if (acro.has('XFA')) { acro.delete('XFA'); warn.push('This PDF also had an XFA (LiveCycle) form. It was taken out, so every PDF reader uses the accessible form fields.'); }
    acroOut = acroRef instanceof Ref ? acroRef : alloc(); put(acroOut.n, acro);
  }

  /* ---------- structure tree ---------- */
  const root = await pdf.get(pdf.trailer.get('Root')), cat = new Map(root);
  const docRef = alloc(), strRef = alloc(), ptRef = alloc();
  const elemOfKey = new Map(), parentTree = [];
  let nextKey = pageRefs.length; const ptNums = [];
  const pageRefOf = pi => pageInfo[pi].ref;
  const TEXTATTR = new Set(['Summary', 'ActualText']);
  // children first, so an element with nothing in it gets no object number at all
  const mkElem = spec => {
    if (spec.field) { // a form field: its Form tag points at the field's widget on the page
      const W = widgetOf.get(spec.field); if (!W || !W.dict) return null;
      const ref = alloc(), skey = nextKey++; W.dict.set('StructParent', skey); put(W.ref.n, W.dict); handled.add(W.ref.n); ptNums.push(skey, ref);
      const d = D('Type', N('StructElem'), 'S', N('Form'), 'P', null, 'Pg', pageRefOf(W.pi), 'K', D('Type', N('OBJR'), 'Obj', W.ref, 'Pg', pageRefOf(W.pi)));
      if (spec.alt) d.set('Alt', txt(spec.alt)); if (spec.lang) d.set('Lang', txt(spec.lang));
      put(ref.n, d); return {ref, d, spec, pg: W.pi, first: null};
    }
    const mine = spec.key ? (mc.get(spec.key) || []) : [];
    const kidRecs = []; for (const c of spec.children || []) { const r = mkElem(c); if (r) kidRecs.push(r); }
    if (!mine.length && !kidRecs.length && !spec.keepEmpty) return null;
    const ref = alloc(), kids = [];
    const pg = mine.length ? mine[0].pi : (kidRecs.find(k => k.pg !== undefined && k.pg !== null)?.pg ?? spec.pi);
    const ents = [];
    for (const m of mine) ents.push({pi: m.pi, mcid: m.mcid, v: m.pi === pg ? m.mcid : D('Type', N('MCR'), 'Pg', pageRefOf(m.pi), 'MCID', m.mcid)});
    for (const k of kidRecs) { k.d.set('P', ref); ents.push({pi: k.first ? k.first.pi : Infinity, mcid: k.first ? k.first.mcid : Infinity, v: k.ref}); }
    // a Formula inside a paragraph sits between the text before it and the text after it
    if (spec.ordered) ents.sort((a, b) => a.pi - b.pi || a.mcid - b.mcid);
    for (const e of ents) kids.push(e.v);
    const d = D('Type', N('StructElem'), 'S', N(spec.tag), 'P', null);
    if (pg !== undefined && pg !== null) d.set('Pg', pageRefOf(pg));
    if (spec.alt) d.set('Alt', txt(spec.alt));
    if (spec.lang) d.set('Lang', txt(spec.lang));
    if (spec.title) d.set('T', txt(spec.title));
    if (spec.lang) d.set('Lang', txt(spec.lang));
    if (spec.attrs) { const A = spec.attrs.map(a => { const m = new Map(); for (const [k, v] of Object.entries(a)) m.set(k, typeof v === 'string' && !TEXTATTR.has(k) ? N(v) : typeof v === 'string' ? txt(v) : v); return m; });
      d.set('A', A.length === 1 ? A[0] : A); }
    if (kids.length) d.set('K', kids.length === 1 ? kids[0] : kids);
    const first = mine.length ? mine.reduce((a, b) => (a.pi - b.pi || a.mcid - b.mcid) <= 0 ? a : b) : (kidRecs.find(k => k.first) || {}).first;
    const rec = {ref, d, spec, pg, first};
    if (spec.key) { elemOfKey.set(spec.key, rec); for (const m of mine) pageInfo[m.pi].parentArr[m.mcid] = ref; }
    put(ref.n, d);
    return rec;
  };
  const docRec = {ref: docRef, d: D('Type', N('StructElem'), 'S', N('Document'), 'P', strRef)};
  const topKids = [];
  for (const spec of opts.tree) { const r = mkElem(spec); if (r) { r.d.set('P', docRef); topKids.push(r.ref); } }
  // content that was tagged but has no place in the tree (should not happen): give it a paragraph so nothing is left without a parent
  for (const [key] of mc) if (!elemOfKey.has(key)) { const r = mkElem({tag: 'P', key}); if (r) { r.d.set('P', docRef); topKids.push(r.ref); warn.push('Some content had no block in the reading order, so it was added at the end as a paragraph.'); } }
  // annotations: links go into a Link tag inside the block they sit on; other annotations get their own tag
  for (let pi = 0; pi < pageInfo.length; pi++) {
    const P = pageInfo[pi]; if (!P) continue; const annots = await pdf.get(P.page.get('Annots')); if (!Array.isArray(annots)) continue;
    const newArr = [];
    for (const a of annots) {
      if (a instanceof Ref && handled.has(a.n)) { newArr.push(a); continue; } // a form field already tagged where its block is
      let ad = await pdf.get(a); if (!(ad instanceof Map)) { newArr.push(a); continue; }
      const st = ad.get('Subtype')?.s; if (st === 'Popup') { newArr.push(a); continue; }
      const flags = ad.get('F') || 0; if (flags & 2) { newArr.push(a); continue; } // hidden
      if (st === 'Link' && opts.only) { // a link to a page that is not in this export would go nowhere: leave it out
        const act = await pdf.get(ad.get('A')), dst = await pdf.get(ad.get('Dest') ?? (act instanceof Map && act.get('S')?.s === 'GoTo' ? act.get('D') : null));
        if (Array.isArray(dst) && dst[0] instanceof Ref && pageRefs.some((r, i) => r.n === dst[0].n && !pageInfo[i])) continue; }
      ad = new Map(ad); const aref = a instanceof Ref ? a : alloc();
      const rect = (await pdf.get(ad.get('Rect'))) || [0, 0, 0, 0], c = ap(P.vpT, (rect[0] + rect[2]) / 2, (rect[1] + rect[3]) / 2);
      const key = st === 'Link' ? opts.pages[pi].classify(c, 'annot') : null;
      const host = key && elemOfKey.get(key);
      const eref = alloc(), skey = nextKey++;
      const tag = st === 'Link' ? 'Link' : st === 'Widget' ? 'Form' : 'Annot';
      const parentRef = host ? host.ref : docRef;
      const objr = D('Type', N('OBJR'), 'Obj', aref, 'Pg', P.ref);
      let alt = null;
      if (st === 'Link') { const act = await pdf.get(ad.get('A')), uri = act instanceof Map ? await pdf.get(act.get('URI')) : null;
        const u = uri instanceof Str ? new TextDecoder().decode(uri.b) : null; alt = u ? 'Link to ' + u : 'Link to another place in this document'; }
      else alt = st === 'Widget' ? (ad.get('TU') ? null : 'Form field') : (st + ' annotation');
      if (!ad.get('Contents') && alt) ad.set('Contents', txt(alt));
      ad.set('StructParent', skey);
      put(aref.n, ad); newArr.push(aref);
      put(eref.n, D('Type', N('StructElem'), 'S', N(tag), 'P', parentRef, 'Pg', P.ref, 'K', objr, ...(alt && st !== 'Link' ? ['Alt', txt(alt)] : [])));
      if (host) { const K = host.d.get('K'); host.d.set('K', [...(Array.isArray(K) ? K : [K]), eref]); } else topKids.push(eref);
      ptNums.push(skey, eref);
    }
    P.page.set('Annots', newArr);
  }
  docRec.d.set('K', topKids); put(docRef.n, docRec.d);
  // parent tree: page -> MCID -> element
  const nums = [];
  pageInfo.forEach((P, pi) => { const arr = []; for (let i = 0; i < P.parentArr.length; i++) arr.push(P.parentArr[i] instanceof Ref ? P.parentArr[i] : null); const r = alloc(); put(r.n, arr); nums.push(pi, r); });
  nums.push(...ptNums);
  put(ptRef.n, D('Nums', nums));
  put(strRef.n, D('Type', N('StructTreeRoot'), 'K', docRef, 'ParentTree', ptRef, 'ParentTreeNextKey', nextKey));
  pageInfo.forEach(P => put(P.ref.n, P.page));

  /* ---------- bookmarks from headings ---------- */
  if (opts.outlines && opts.outlines.length) {
    const top = alloc(), nodes = opts.outlines.map(o => ({...o, ref: alloc(), kids: []})), roots = [], stack = [];
    for (const n of nodes) { while (stack.length && stack[stack.length - 1].level >= n.level) stack.pop(); (stack.length ? stack[stack.length - 1].kids : roots).push(n); n.parent = stack.length ? stack[stack.length - 1] : null; stack.push(n); }
    const count = n => n.kids.reduce((s, k) => s + 1 + count(k), 0);
    const emit = (list, parentRef) => list.forEach((n, i) => {
      const iv = inv(pageInfo[n.pi].vpT), [x, y] = ap(iv, n.x, n.y);
      const d = D('Title', txt(n.title), 'Parent', parentRef, 'Dest', [pageInfo[n.pi].ref, N('XYZ'), Math.max(0, x), y, null]);
      if (i > 0) d.set('Prev', list[i - 1].ref); if (i < list.length - 1) d.set('Next', list[i + 1].ref);
      if (n.kids.length) { d.set('First', n.kids[0].ref); d.set('Last', n.kids[n.kids.length - 1].ref); d.set('Count', count(n)); emit(n.kids, n.ref); }
      put(n.ref.n, d);
    });
    emit(roots, top);
    put(top.n, D('Type', N('Outlines'), 'First', roots[0].ref, 'Last', roots[roots.length - 1].ref, 'Count', count({kids: roots})));
    cat.set('Outlines', top); cat.set('PageMode', N('UseOutlines'));
  }

  /* ---------- catalog, metadata, info ---------- */
  const title = opts.title || 'Untitled document', esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const xmp = `<?xpacket begin="﻿" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:format>application/pdf</dc:format><dc:title><rdf:Alt><rdf:li xml:lang="x-default">${esc(title)}</rdf:li></rdf:Alt></dc:title><dc:language><rdf:Bag><rdf:li>${esc(opts.lang)}</rdf:li></rdf:Bag></dc:language></rdf:Description>
<rdf:Description rdf:about="" xmlns:pdfuaid="http://www.aiim.org/pdfua/ns/id/"><pdfuaid:part>1</pdfuaid:part></rdf:Description>
<rdf:Description rdf:about="" xmlns:pdf="http://ns.adobe.com/pdf/1.3/"><pdf:Producer>DocuA11y</pdf:Producer></rdf:Description>
</rdf:RDF></x:xmpmeta>
<?xpacket end="w"?>`;
  const xb = new TextEncoder().encode(xmp), mref = alloc(); put(mref.n, D('Type', N('Metadata'), 'Subtype', N('XML'), 'Length', xb.length), xb);
  // optional content (layers): every configuration needs a name
  const ocRef = cat.get('OCProperties'), ocp = await pdf.get(ocRef);
  if (ocp instanceof Map) {
    const o2 = new Map(ocp); let changed = false;
    const named = async (v, nm) => { const d = await pdf.get(v); if (!(d instanceof Map) || d.get('Name')) return v; const nd = new Map(d); nd.set('Name', txt(nm)); changed = true; if (v instanceof Ref) { put(v.n, nd); return v; } return nd; };
    if (o2.get('D')) o2.set('D', await named(o2.get('D'), 'Default'));
    const cf = await pdf.get(o2.get('Configs')); if (Array.isArray(cf)) { const a = []; for (let i = 0; i < cf.length; i++) a.push(await named(cf[i], 'Layers ' + (i + 1))); o2.set('Configs', a); }
    if (changed) { if (ocRef instanceof Ref) put(ocRef.n, o2); else cat.set('OCProperties', o2); }
  }
  const vprefs = new Map((await pdf.get(cat.get('ViewerPreferences'))) || []); vprefs.set('DisplayDocTitle', true);
  if (acroOut) cat.set('AcroForm', acroOut);
  cat.set('StructTreeRoot', strRef); cat.set('MarkInfo', D('Marked', true)); cat.set('Lang', txt(opts.lang)); cat.set('ViewerPreferences', vprefs); cat.set('Metadata', mref);
  const ver = dec.decode(bytes.subarray(0, 12)).match(/%PDF-(\d\.\d)/); if (!ver || +ver[1] < 1.7) cat.set('Version', N('1.7'));
  // a page-range export: a new page list with only the chosen pages, each carrying the settings it used to get from the old list
  const subset = !!opts.only && pageInfo.filter(Boolean).length < pageRefs.length;
  if (subset) {
    const pagesRef = alloc(), kids = [];
    for (let pi = 0; pi < pageRefs.length; pi++) { const P = pageInfo[pi]; if (!P) continue;
      for (const k of ['Resources', 'MediaBox', 'CropBox', 'Rotate']) if (!P.page.has(k)) { const v = await pdf.inherited(P.ref, k); if (v !== null && v !== undefined) P.page.set(k, v); }
      P.page.set('Parent', pagesRef); kids.push(P.ref); }
    put(pagesRef.n, D('Type', N('Pages'), 'Kids', kids, 'Count', kids.length));
    cat.set('Pages', pagesRef);
    if (!(opts.outlines && opts.outlines.length)) { cat.delete('Outlines'); if (cat.get('PageMode')?.s === 'UseOutlines') cat.delete('PageMode'); }
    cat.delete('PageLabels'); cat.delete('OpenAction'); cat.delete('Threads');
  }
  put(pdf.trailer.get('Root').n, cat);
  const oldInfo = await pdf.get(pdf.trailer.get('Info')), info = new Map(oldInfo instanceof Map ? oldInfo : []);
  info.set('Title', txt(title)); info.set('Producer', txt('DocuA11y'));
  const infoRef = pdf.trailer.get('Info') instanceof Ref ? pdf.trailer.get('Info') : alloc(); put(infoRef.n, info);

  /* ---------- write the update ---------- */
  const full = pdf.rebuilt || subset;
  const pieces = [], offs = new Map(); let pos = 0;
  const add = u8 => { pieces.push(u8); pos += u8.length; };
  if (full) add(Uint8Array.from([...enc.encode('%PDF-1.7\n%'), 0xe2, 0xe3, 0xcf, 0xd3, 10])); else add(bytes);
  if (subset) { // write only what the chosen pages still use, so nothing from the other pages is left hidden in the file
    DROP = new Set(pageRefs.filter((r, i) => !pageInfo[i]).map(r => r.n));
    const seen = new Set(), queue = [];
    const visit = v => { if (v instanceof Ref) { if (!DROP.has(v.n) && !seen.has(v.n)) { seen.add(v.n); queue.push(v); } } else if (Array.isArray(v)) v.forEach(visit); else if (v instanceof Map) v.forEach(visit); };
    visit(pdf.trailer.get('Root')); visit(infoRef);
    while (queue.length) { const r = queue.pop(); let o = out.get(r.n);
      if (!o) { const v = await pdf.get(r); if (v === null || v === undefined) continue; o = v instanceof Stream ? {val: v.dict, stream: v.raw} : {val: v}; out.set(r.n, o); }
      visit(o.val); }
    for (const n of [...out.keys()]) if (!seen.has(n)) out.delete(n);
  } else if (pdf.rebuilt) { // a broken file: write it out whole, so its references are sound
    for (const [n, e] of pdf.xref) { if (e.free || out.has(n)) continue; const v = await pdf.get(new Ref(n, 0)); if (v === null) continue; out.set(n, v instanceof Stream ? {val: v.dict, stream: v.raw} : {val: v}); }
  }
  add(enc.encode('\n'));
  const nums2 = [...out.keys()].sort((a, b) => a - b);
  for (const n of nums2) {
    const {val, stream} = out.get(n); offs.set(n, pos);
    if (stream) { const d = new Map(val); d.set('Length', stream.length); add(enc.encode(`${n} 0 obj\n${ser(d)}\nstream\n`)); add(stream); add(enc.encode('\nendstream\nendobj\n')); }
    else add(enc.encode(`${n} 0 obj\n${ser(val)}\nendobj\n`));
  }
  const size = next;
  const trailer = D('Size', size, 'Root', pdf.trailer.get('Root'), 'Info', infoRef, ...(pdf.trailer.get('ID') ? ['ID', pdf.trailer.get('ID')] : []), ...(full ? [] : ['Prev', lastXref(bytes)]));
  // sections of consecutive numbers
  const secs = []; for (const n of nums2) { const s = secs[secs.length - 1]; if (s && s[0] + s[1].length === n) s[1].push(n); else secs.push([n, [n]]); }
  if (full) secs.unshift([0, []]);
  const xpos = pos;
  if (pdf.xrefIsStream && !full) {
    const xn = size, rows = [];
    for (const [s, ns] of secs) for (const n of ns) rows.push([1, offs.get(n), 0]);
    rows.push([1, xpos, 0]); // the xref stream itself
    const idx = []; for (const [s, ns] of secs) idx.push(s, ns.length); idx.push(xn, 1);
    const data = new Uint8Array(rows.length * 7); rows.forEach((r, i) => { data[i * 7] = r[0]; for (let b = 0; b < 4; b++) data[i * 7 + 1 + b] = (r[1] >>> (24 - b * 8)) & 255; data[i * 7 + 5] = 0; data[i * 7 + 6] = 0; });
    trailer.set('Size', size + 1); trailer.set('Type', N('XRef')); trailer.set('W', [1, 4, 2]); trailer.set('Index', idx); trailer.set('Length', data.length);
    add(enc.encode(`${xn} 0 obj\n${ser(trailer)}\nstream\n`)); add(data); add(enc.encode('\nendstream\nendobj\n'));
  } else {
    let x = 'xref\n';
    if (full) { x = 'xref\n0 1\n0000000000 65535 f \n'; secs.shift(); }
    for (const [s, ns] of secs) { x += `${s} ${ns.length}\n`; for (const n of ns) x += String(offs.get(n)).padStart(10, '0') + ' 00000 n \n'; }
    x += 'trailer\n' + ser(trailer) + '\n';
    add(enc.encode(x));
  }
  add(enc.encode(`startxref\n${xpos}\n%%EOF\n`));
  const total = pieces.reduce((n, p) => n + p.length, 0), res = new Uint8Array(total); let o = 0; for (const p of pieces) { res.set(p, o); o += p.length; }
  DROP = null;
  return {bytes: res, warnings: [...new Set(warn)], fontsMissing: [...fontsMissing], fontsEmbedded, stats};
}
function lastXref(b){ const t = dec.decode(b.subarray(Math.max(0, b.length - 2048))); const m = t.match(/startxref\s+(\d+)/g); return m ? +m[m.length - 1].match(/\d+/)[0] : 0; }

window.TagPDF = {build};
})();
