/* Starts the Tesseract text-recognition worker with everything served from this folder.
   Language data is kept as base64 text files in lang/ (some hosts will not serve .gz files),
   so a request for "<code>.traineddata" is answered from lang/<code>.txt instead of the internet. */
const OCR_BASE = self.location.href.replace(/[^/]*$/, '');
const realFetch = self.fetch.bind(self);
self.fetch = (url, opts) => {
  const m = String(url).match(/([A-Za-z_]+)\.traineddata/);
  if (!m) return realFetch(url, opts);
  return realFetch(OCR_BASE + 'lang/' + m[1] + '.txt').then(r => { if (!r.ok) throw new Error('Language data for ' + m[1] + ' could not be loaded (' + r.status + ')'); return r.text(); })
    .then(t => { const s = atob(t.replace(/\s+/g, '')), a = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); return new Response(a); });
};
importScripts(OCR_BASE + 'worker.min.js');
