// Load a PDF in DocuA11y (headless Chrome), auto tag, export Word, save the .docx
const puppeteer = require('puppeteer-core'), fs = require('fs'), path = require('path');
const [, , webDir, pdf, out, pagesArg] = process.argv;
(async () => {
  const http = require('http');
  const srv = http.createServer((q, r) => { const f = path.join(webDir, decodeURIComponent(q.url.split('?')[0]) === '/' ? 'index.html' : decodeURIComponent(q.url.split('?')[0]));
    fs.readFile(f, (e, d) => { if (e) { r.writeHead(404); r.end(); return; }
      if (f.endsWith('app.js')) { const t = d.toString('utf8'), i = t.lastIndexOf('}'); d = Buffer.from(t.slice(0, i) + '\nwindow.__t = {loadBuffer, autoTag, buildDocx, markSups, toLines, get state(){ return state; }};\n' + t.slice(i)); }
      const ext = path.extname(f); r.writeHead(200, {'Content-Type': {'.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.css': 'text/css', '.json': 'application/json', '.wasm': 'application/wasm'}[ext] || 'application/octet-stream'}); r.end(d); }); }).listen(8765);
  const b = await puppeteer.launch({executablePath: '/usr/bin/google-chrome', args: ['--no-sandbox', '--disable-gpu'], headless: true});
  const p = await b.newPage(); const errs = [];
  p.on('pageerror', e => errs.push(String(e))); p.on('console', m => { if (m.type() === 'error') errs.push(m.text()); });
  await p.goto('http://localhost:8765/index.html', {waitUntil: 'load'});
  const b64 = fs.readFileSync(pdf).toString('base64');
  const res = await p.evaluate(async (b64, name, pagesArg) => {
    const bin = atob(b64), u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    const {loadBuffer, autoTag, buildDocx} = window.__t; await loadBuffer(u8.buffer, name);
    for (let k = 0; k < 600 && !(window.__t.state.pages && window.__t.state.pages.length && window.__t.state.pages.every(pg => pg.items)); k++) await new Promise(r => setTimeout(r, 100));
    const only = pagesArg ? new Set(pagesArg.split(',').map(n => +n - 1)) : null;
    autoTag(only ? window.__t.state.pages.filter((pg, i) => only.has(i)) : window.__t.state.pages);
    const blob = await buildDocx(() => {}, only);
    const buf = new Uint8Array(await blob.arrayBuffer()); let s = ''; for (let i = 0; i < buf.length; i += 0x8000) s += String.fromCharCode(...buf.subarray(i, i + 0x8000));
    const texts = []; (only ? window.__t.state.pages.filter((pg, i) => only.has(i)) : window.__t.state.pages).forEach(pg => pg.regions.forEach(r => texts.push(JSON.stringify({p: pg.n + 1, id: r.id, kind: r.kind, skip: !!r.skip, carry: !!r.carry, hs: r.hs ? Math.round(r.hs.size * 10) / 10 : null, x: Math.round(r.x), y: Math.round(r.y), w: Math.round(r.w), h: Math.round(r.h), text: r.kind === 'table' ? (r.cells || r.rows || []).flat ? '' : '' : (r.text || '')}))));
    return {docx: btoa(s), texts};
  }, b64, path.basename(pdf), pagesArg || '');
  fs.writeFileSync(out, Buffer.from(res.docx, 'base64'));
  fs.writeFileSync(out + '.txt', res.texts.join('\n'));
  console.log('errors:', errs.slice(0, 8));
  await b.close(); srv.close();
})().catch(e => { console.error(e); process.exit(1); });
