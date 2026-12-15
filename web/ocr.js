/* OCR (text recognition) for scanned pages, using Tesseract (Apache 2.0) running inside the page.
   Portable on purpose: it only needs a canvas in and gives plain word boxes out, so it can move into a desktop app as is.
   window.OCR.read(canvas, {onProgress, langs: ['spa', 'eng']}) -> {lines: [{words: [{t, conf, dict, x0, y0, x1, y1}], x0, y0, x1, y1, base: {x0, y0, x1, y1}, rowH}], width, height}
   Coordinates are canvas pixels. window.OCR.stop() frees the engine's memory. */
window.OCR = (() => {
  const base = new URL('lib/ocr/', document.baseURI).href;
  let lib = null, wk = null, progress = null, langNow = 'eng';
  const loadLib = () => lib || (lib = new Promise((ok, no) => {
    if (window.Tesseract) return ok();
    const s = document.createElement('script'); s.src = base + 'tesseract.min.js'; s.onload = ok; s.onerror = () => { lib = null; no(new Error('The OCR engine could not be loaded.')); }; document.head.appendChild(s);
  }));
  const worker = langs => wk || (langNow = langs, wk = (async () => {
    await loadLib();
    let failed = null;
    const w = await Tesseract.createWorker(langs, 1, {
      workerPath: base + 'ocr-worker.js', workerBlobURL: false, corePath: base, langPath: base.replace(/\/$/, ''), cacheMethod: 'none', gzip: true,
      logger: m => progress && progress(m), errorHandler: e => { failed = e; }
    });
    if (failed) throw failed;
    // 3 = find the blocks and columns on the page by itself (the default, 6, reads the page as one block and misses large titles)
    await w.setParameters({tessedit_pageseg_mode: '3', preserve_interword_spaces: '1'});
    return w;
  })().catch(e => { wk = null; throw e; }));
  async function read(canvas, opt = {}){
    progress = opt.onProgress || null;
    try {
      const langs = (opt.langs && opt.langs.length ? opt.langs : ['eng']).join('+');
      let w = await worker(langs);
      if (langNow !== langs) { progress && progress({status: 'loading language'}); await w.reinitialize(langs, 1); await w.setParameters({tessedit_pageseg_mode: '3', preserve_interword_spaces: '1'}); langNow = langs; }
      const r = await w.recognize(canvas, {}, {blocks: true, text: false, hocr: false, tsv: false});
      const lines = []; let par = 0;
      for (const b of r.data.blocks || []) for (const p of b.paragraphs || []) { par++; for (const l of p.lines || []) {
        const words = (l.words || []).filter(x => x.text && x.text.trim()).map(x => ({t: x.text.trim(), conf: Math.round(x.confidence), dict: !!x.in_dictionary,
          x0: x.bbox.x0, y0: x.bbox.y0, x1: x.bbox.x1, y1: x.bbox.y1, alt: (x.choices || []).map(c => c.text).filter(t => t && t !== x.text).slice(0, 3)}));
        if (!words.length) continue;
        lines.push({words, x0: l.bbox.x0, y0: l.bbox.y0, x1: l.bbox.x1, y1: l.bbox.y1, base: l.baseline, rowH: (l.rowAttributes && l.rowAttributes.row_height) || (l.bbox.y1 - l.bbox.y0), par});
      } }
      return {lines, width: canvas.width, height: canvas.height};
    } finally { progress = null; }
  }
  async function stop(){ const p = wk; wk = null; if (p) { try { (await p).terminate(); } catch {} } }
  return {read, stop};
})();
