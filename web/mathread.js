/* Reading math from a PDF page for DocuA11y.
   pageData() walks the page's drawing commands to get every glyph with its real position, font and ink box, plus the
   short horizontal bars that fraction lines and root signs are made of. zones() finds display formulas on the page.
   read() turns the glyphs inside a box into LaTeX by looking at the 2D layout: fractions, roots, limits under and over
   big operators, powers and subscripts per symbol, tall brackets, matrices, cases, accents, several lines, and equation
   numbers. Nothing leaves the computer. */
(() => {
const MATHFONT = /CMMI|CMSY|CMEX|CMBSY|MSAM|MSBM|EUFM|EUSM|EUEX|EURM|RSFS|LMMath|Latin ?Modern ?Math|STIX.*Math|XITS|Cambria ?Math|Asana|TeX ?Gyre.*Math|NewCM.*Math|Fira ?Math|Libertinus ?Math|txmi|txsy|txex|pxmi|pxsy|pxex|rtxmi|rtxsy|rtxex|zplm|ztmcm|MTMI|MTSY|MTEX|Symbol|StandardSym|Euclid|MT ?Extra|esint|wasy|stmary|bbold|dsrom|bbm|MathJax/i;
const EXTFONT = /CMEX|EUEX|txex|pxex|rtxex|MTEX|esint|ztmcm.*ex|Extension/i;
const ITALFONT = /CMMI|Ital|Slant|Oblique|-It\b|MI\d|txmi|pxmi|rtxmi|zplmr7m|MTMI|Math ?Italic|ItalicMT/i;
const BBFONT = /MSBM|bbold|dsrom|bbm|DoubleStruck/i, FRAKFONT = /EUFM|Fraktur/i, CALFONT = /CMSY|CMBSY|EUSM|txsy|pxsy|rtxsy|MTSY|RSFS|Script/i;
const BOLDFONT = /CMBX|CMBSY|Bold|-Bd\b|Black|Heavy|Semibold/i;
const UPRIGHT = /CMR\d|CMBX|Roman|Regular|Times-Roman|TimesNewRomanPSMT|Arial|Helvetica|Calibri|NimbusRom|-Regular/i;

// TeX math extension font (OMX) by character code, for PDFs that carry no text mapping for it
const OMX = {0x00:'(',0x01:')',0x02:'[',0x03:']',0x04:'⌊',0x05:'⌋',0x06:'⌈',0x07:'⌉',0x08:'{',0x09:'}',0x0A:'⟨',0x0B:'⟩',0x0C:'|',0x0D:'‖',0x0E:'/',0x0F:'\\',
  0x10:'(',0x11:')',0x12:'(',0x13:')',0x14:'[',0x15:']',0x16:'⌊',0x17:'⌋',0x18:'⌈',0x19:'⌉',0x1A:'{',0x1B:'}',0x1C:'⟨',0x1D:'⟩',0x1E:'/',0x1F:'\\',
  0x20:'(',0x21:')',0x22:'[',0x23:']',0x24:'⌊',0x25:'⌋',0x26:'⌈',0x27:'⌉',0x28:'{',0x29:'}',0x2A:'⟨',0x2B:'⟩',0x2C:'/',0x2D:'\\',0x2E:'/',0x2F:'\\',
  0x30:'(',0x31:')',0x32:'[',0x33:']',0x34:'[',0x35:']',0x36:'[',0x37:']',0x38:'{',0x39:'}',0x3A:'{',0x3B:'}',0x3C:'{',0x3D:'}',0x3E:'{',0x3F:'|',
  0x40:'(',0x41:')',0x42:'(',0x43:')',0x44:'⟨',0x45:'⟩',0x46:'⊔',0x47:'⊔',0x48:'∮',0x49:'∮',0x4A:'⨀',0x4B:'⨀',0x4C:'⨁',0x4D:'⨁',0x4E:'⨂',0x4F:'⨂',
  0x50:'∑',0x51:'∏',0x52:'∫',0x53:'⋃',0x54:'⋂',0x55:'⨄',0x56:'⋀',0x57:'⋁',0x58:'∑',0x59:'∏',0x5A:'∫',0x5B:'⋃',0x5C:'⋂',0x5D:'⨄',0x5E:'⋀',0x5F:'⋁',
  0x60:'∐',0x61:'∐',0x62:'^',0x63:'^',0x64:'^',0x65:'~',0x66:'~',0x67:'~',0x68:'[',0x69:']',0x6A:'⌊',0x6B:'⌋',0x6C:'⌈',0x6D:'⌉',0x6E:'{',0x6F:'}',
  0x70:'√',0x71:'√',0x72:'√',0x73:'√',0x74:'√',0x75:'√',0x76:'√',0x77:'√',0x78:'↑',0x79:'↓',0x7A:'⏞',0x7B:'⏞',0x7C:'⏟',0x7D:'⏟',0x7E:'⇑',0x7F:'⇓'};
// pieces of tall brackets built from parts: the part's role
const OMXPIECE = new Set([0x30,0x31,0x32,0x33,0x34,0x35,0x36,0x37,0x38,0x39,0x3A,0x3B,0x3C,0x3D,0x3E,0x3F,0x40,0x41,0x42,0x43,0x75,0x76,0x77]);

const BIGOP = {'∑':'\\sum','∏':'\\prod','∐':'\\coprod','∫':'\\int','∬':'\\iint','∭':'\\iiint','∮':'\\oint','⋃':'\\bigcup','⋂':'\\bigcap','⨁':'\\bigoplus','⨂':'\\bigotimes','⨀':'\\bigodot','⋁':'\\bigvee','⋀':'\\bigwedge','⨄':'\\biguplus','⊎':'\\biguplus','⊔':'\\bigsqcup'};
const LIMWORD = /^(lim|limsup|liminf|max|min|sup|inf|argmax|argmin|det|gcd|Pr)$/;
const FUNC = /^(sin|cos|tan|cot|sec|csc|sinh|cosh|tanh|coth|arcsin|arccos|arctan|log|ln|lg|exp|lim|limsup|liminf|max|min|sup|inf|det|dim|ker|deg|gcd|hom|arg|Pr|mod)$/;
const OPEN = '([{⟨⌊⌈|‖', CLOSE = ')]}⟩⌋⌉|‖', PAIR = {'(':')','[':']','{':'}','⟨':'⟩','⌊':'⌋','⌈':'⌉','|':'|','‖':'‖'};
const DELTEX = {'(':'(',')':')','[':'[',']':']','{':'\\{','}':'\\}','⟨':'\\langle','⟩':'\\rangle','⌊':'\\lfloor','⌋':'\\rfloor','⌈':'\\lceil','⌉':'\\rceil','|':'|','‖':'\\|','/':'/','\\':'\\backslash'};
const GR = {'α':'alpha','β':'beta','γ':'gamma','δ':'delta','ε':'varepsilon','ϵ':'epsilon','ζ':'zeta','η':'eta','θ':'theta','ϑ':'vartheta','ι':'iota','κ':'kappa','λ':'lambda','μ':'mu','ν':'nu','ξ':'xi','π':'pi','ϖ':'varpi','ρ':'rho','ϱ':'varrho','σ':'sigma','ς':'varsigma','τ':'tau','υ':'upsilon','φ':'varphi','ϕ':'phi','χ':'chi','ψ':'psi','ω':'omega',
  'Γ':'Gamma','Δ':'Delta','Θ':'Theta','Λ':'Lambda','Ξ':'Xi','Π':'Pi','Σ':'Sigma','Υ':'Upsilon','Φ':'Phi','Ψ':'Psi','Ω':'Omega','µ':'mu'};
const SYM = {'±':'\\pm','∓':'\\mp','×':'\\times','÷':'\\div','·':'\\cdot','⋅':'\\cdot','∗':'\\ast','∘':'\\circ','•':'\\bullet','⊕':'\\oplus','⊗':'\\otimes','⊙':'\\odot','∩':'\\cap','∪':'\\cup','∧':'\\wedge','∨':'\\vee','∖':'\\setminus','−':'-','–':'-','—':'-','⁄':'/',
  '≤':'\\le','≥':'\\ge','≦':'\\leqq','≧':'\\geqq','⩽':'\\leqslant','⩾':'\\geqslant','≠':'\\ne','≈':'\\approx','≡':'\\equiv','∼':'\\sim','≃':'\\simeq','≅':'\\cong','∝':'\\propto','≪':'\\ll','≫':'\\gg','∈':'\\in','∉':'\\notin','∋':'\\ni','⊂':'\\subset','⊃':'\\supset','⊆':'\\subseteq','⊇':'\\supseteq','⊊':'\\subsetneq',
  '→':'\\to','←':'\\leftarrow','↔':'\\leftrightarrow','⇒':'\\Rightarrow','⇐':'\\Leftarrow','⇔':'\\Leftrightarrow','↦':'\\mapsto','⟶':'\\longrightarrow','⟹':'\\Longrightarrow','⟺':'\\Longleftrightarrow','↑':'\\uparrow','↓':'\\downarrow','∣':'\\mid','∥':'\\parallel','⊥':'\\perp','≺':'\\prec','≻':'\\succ','≔':':=','≮':'\\not<','≯':'\\not>','≰':'\\nleq','≱':'\\ngeq','⊄':'\\not\\subset','⊈':'\\nsubseteq','≢':'\\not\\equiv','≁':'\\nsim','≉':'\\not\\approx','∤':'\\nmid','⊢':'\\vdash','⊨':'\\models',
  '∞':'\\infty','∂':'\\partial','∇':'\\nabla','∀':'\\forall','∃':'\\exists','∄':'\\nexists','¬':'\\neg','∅':'\\emptyset','ø':'\\emptyset','ℓ':'\\ell','ℏ':'\\hbar','ℜ':'\\Re','ℑ':'\\Im','ℵ':'\\aleph','℘':'\\wp','′':"'",'″':"''",'‴':"'''",'…':'\\ldots','⋯':'\\cdots','⋮':'\\vdots','⋱':'\\ddots','°':'^{\\circ}','∠':'\\angle','△':'\\triangle','□':'\\square','†':'\\dagger','‡':'\\ddagger','★':'\\star','⋆':'\\star',
  '#':'\\#','%':'\\%','&':'\\&','$':'\\$','_':'\\_','ℝ':'\\mathbb{R}','ℕ':'\\mathbb{N}','ℤ':'\\mathbb{Z}','ℚ':'\\mathbb{Q}','ℂ':'\\mathbb{C}','ℙ':'\\mathbb{P}','∧':'\\wedge'};
const ACCENT = {'ˆ':'hat','^':'hat','˜':'tilde','~':'tilde','¯':'bar','ˉ':'bar','˙':'dot','¨':'ddot','⃗':'vec','→':'vec','ˇ':'check','˘':'breve','´':'acute','`':'grave','ˊ':'acute','ˋ':'grave'};
const REL = /^(=|<|>|\\le|\\ge|\\ne|\\approx|\\equiv|\\sim|\\simeq|\\cong|\\propto|\\in|\\subset|\\subseteq|\\to|\\Rightarrow|\\Leftrightarrow|\\leqq|\\geqq|\\leqslant|\\geqslant|:=)$/;

// Unicode math alphanumerics (Word and other math fonts): back to plain letters with a style
function mathAlnum(ch){
  const cp = ch.codePointAt(0); if (cp < 0x1D400 || cp > 0x1D7FF) return null;
  const FIX = {0x1D455:'h',0x1D49D:'B',0x1D4A0:'E',0x1D4A1:'F',0x1D4A3:'H',0x1D4A4:'I',0x1D4A7:'L',0x1D4A8:'M',0x1D4AD:'R',0x1D4BA:'e',0x1D4BC:'g',0x1D4C4:'o',0x1D506:'C',0x1D50B:'H',0x1D50C:'I',0x1D515:'R',0x1D51D:'Z',0x1D53A:'C',0x1D53F:'H',0x1D545:'N',0x1D547:'P',0x1D548:'Q',0x1D549:'R',0x1D551:'Z'};
  if (FIX[cp]) return {c: FIX[cp], st: ''};
  if (cp >= 0x1D7CE) { const k = (cp - 0x1D7CE) % 10, set = Math.floor((cp - 0x1D7CE) / 10); return {c: String(k), st: set === 0 ? 'bf' : set === 1 ? 'bb' : ''}; }
  if (cp >= 0x1D6A8) { // Greek: bold, italic, bold italic, sans bold, sans bold italic
    const greek = 'ΑΒΓΔΕΖΗΘΙΚΛΜΝΞΟΠΡϴΣΤΥΦΧΨΩ∇αβγδεζηθικλμνξοπρςστυφχψω∂ϵϑϰϕϱϖ', off = (cp - 0x1D6A8) % 58, set = Math.floor((cp - 0x1D6A8) / 58);
    return {c: greek[off] || '', st: set === 0 || set === 2 || set === 3 ? 'bf' : ''}; }
  const off = (cp - 0x1D400) % 52, set = Math.floor((cp - 0x1D400) / 52);
  const c = off < 26 ? String.fromCharCode(65 + off) : String.fromCharCode(97 + off - 26);
  const st = ['bf', 'it', 'bfit', 'cal', 'cal', 'frak', 'bb', 'frak', 'sf', 'bfsf', 'sfit', 'bfsfit', 'tt'][set] || '';
  return {c, st};
}

/* Math fonts (MathType's MTMI/MTSY/MTEX, Symbol, TeX fonts) often put symbols on low character codes with no text mapping,
   so the PDF's text comes out as control characters. The font's own glyph names say what each one is. */
const GLYPHU = {prime:'′',minute:'′',second:'″',negationslash:'\u0338',element:'∈',notelement:'∉',similar:'∼',approxequal:'≈',infinity:'∞',asteriskmath:'∗',asterisk:'*',
  arrowdown:'↓',arrowup:'↑',arrowright:'→',arrowleft:'←',arrowboth:'↔',arrowdblright:'⇒',arrowdblleft:'⇐',arrowdblboth:'⇔',partialdiff:'∂',gradient:'∇',nabla:'∇',
  lessequal:'≤',greaterequal:'≥',notequal:'≠',equivalence:'≡',proportional:'∝',plusminus:'±',minusplus:'∓',multiply:'×',divide:'÷',dotmath:'⋅',periodcentered:'·',minus:'−',
  propersubset:'⊂',propersuperset:'⊃',reflexsubset:'⊆',reflexsuperset:'⊇',union:'∪',intersection:'∩',logicaland:'∧',logicalor:'∨',logicalnot:'¬',emptyset:'∅',universal:'∀',existential:'∃',
  summation:'∑',summationdisplay:'∑',summationtext:'∑',product:'∏',productdisplay:'∏',integral:'∫',integraldisplay:'∫',integraltext:'∫',contintegral:'∮',radical:'√',radicalbig:'√',radicalBig:'√',radicalbigg:'√',
  parenleftbig:'(',parenrightbig:')',parenleftBig:'(',parenrightBig:')',parenleftbigg:'(',parenrightbigg:')',parenleftBigg:'(',parenrightBigg:')',
  bracketleftbig:'[',bracketrightbig:']',bracketleftBig:'[',bracketrightBig:']',bracketleftbigg:'[',bracketrightbigg:']',bracketleftBigg:'[',bracketrightBigg:']',
  braceleftbig:'{',bracerightbig:'}',braceleftBig:'{',bracerightBig:'}',braceleftbigg:'{',bracerightbigg:'}',braceleftBigg:'{',bracerightBigg:'}',braceleft:'{',braceright:'}',
  angleleft:'⟨',angleright:'⟩',bar:'|',bardbl:'‖',ellipsis:'…',degree:'°',circlemultiply:'⊗',circleplus:'⊕',dagger:'†',daggerdbl:'‡',lessmuch:'≪',greatermuch:'≫',
  aleph:'ℵ',weierstrass:'℘',Rfractur:'ℜ',Ifractur:'ℑ',lscript:'ℓ',hatwide:'ˆ',tildewide:'˜',circumflex:'ˆ',tilde:'˜',macron:'¯',dotaccent:'˙',dieresis:'¨',
  alpha:'α',beta:'β',gamma:'γ',delta:'δ',epsilon:'ϵ',epsilon1:'ε',zeta:'ζ',eta:'η',theta:'θ',theta1:'ϑ',iota:'ι',kappa:'κ',lambda:'λ',mu:'μ',nu:'ν',xi:'ξ',omicron:'ο',pi:'π',pi1:'ϖ',
  rho:'ρ',rho1:'ϱ',sigma:'σ',sigma1:'ς',tau:'τ',upsilon:'υ',phi:'ϕ',phi1:'φ',chi:'χ',psi:'ψ',omega:'ω',omega1:'ϖ',
  Gamma:'Γ',Delta:'Δ',Theta:'Θ',Lambda:'Λ',Xi:'Ξ',Pi:'Π',Sigma:'Σ',Upsilon:'Υ',Upsilon1:'ϒ',Phi:'Φ',Phi1:'Φ',Psi:'Ψ',Omega:'Ω',Gamma1:'Γ',Delta1:'Δ',Theta1:'Θ',Lambda1:'Λ',Xi1:'Ξ',Pi1:'Π',Sigma1:'Σ',Psi1:'Ψ',Omega1:'Ω'};
const BADCH = /[\x00-\x08\x0B\x0C\x0E-\x1F\x7F\uFFFE\uFFFF]/;
// a slash on the next symbol: ≠, ∉, ≰ … ("negationslash" is drawn over whatever follows)
const NOTOF = {'=':'≠','<':'≮','>':'≯','≤':'≰','≥':'≱','∈':'∉','≡':'≢','∼':'≁','≈':'≉','⊂':'⊄','⊃':'⊅','⊆':'⊈','⊇':'⊉','|':'∤','∃':'∄'};
const glyphName = (f, code) => { const d = f && f.differences; const n = d && d[code]; return typeof n === 'string' ? n.replace(/^\//, '') : null; };
// one glyph's text: the font's glyph name when pdf.js could only give a control character
function glyphText(u, code, f){
  u = String(u ?? ''); if (!BADCH.test(u)) return u;
  const n = code != null ? glyphName(f, code) : null;
  if (n) { if (GLYPHU[n] != null) return GLYPHU[n]; const m = n.match(/^uni([0-9A-F]{4})$/i) || n.match(/^u([0-9A-F]{4,6})$/i); if (m) return String.fromCodePoint(parseInt(m[1], 16)); }
  return u.replace(new RegExp(BADCH.source, 'g'), '');
}
// a whole piece of text from one font (pdf.js text content): control characters become their symbols; a slash before "=" becomes "≠"
function fixText(str, f){
  str = String(str ?? ''); if (!BADCH.test(str)) return str;
  let out = ''; for (const c of str) out += BADCH.test(c) ? glyphText(c, c.charCodeAt(0), f) : c;
  return fixNot(out);
}
const fixNot = s => s.replace(/\u0338\s*(.)/g, (m, c) => NOTOF[c] || c + '\u0338').replace(/(.)\s*\u0338/g, (m, c) => NOTOF[c] || m);

/* ---------- glyphs and bars from the page's drawing commands ---------- */
const mctx = document.createElement('canvas').getContext('2d');
// pdf.js adds each embedded font to the page under its own name once the page has been drawn
const loadedFam = ln => { for (const f of document.fonts) if (f.family === ln || f.family === `"${ln}"`) return f.status === 'loaded' ? ln : null; return null; };
async function pageData(page, opList){
  const P = window.pdfjsLib, O = P.OPS, U = P.Util;
  const vp = page.getViewport({scale: 1}), ops = opList || await page.getOperatorList();
  const glyphs = [], bars = [], umap = {}; // umap: font name -> character code -> text, for fonts that carry no text mapping
  let ctm = [1, 0, 0, 1, 0, 0]; const stack = [];
  let ts = {font: null, size: 0, Tc: 0, Tw: 0, Th: 1, TL: 0, rise: 0}, Tm = [1, 0, 0, 1, 0, 0], Tlm = [1, 0, 0, 1, 0, 0];
  const fonts = {}; const fontOf = n => n in fonts ? fonts[n] : (fonts[n] = (() => { try { return page.commonObjs.get(n); } catch { return null; } })());
  const dev = (p, m) => { const a = U.applyTransform(p, m); return U.applyTransform(U.applyTransform(a, ctm), vp.transform); };
  const show = arr => {
    const f = ts.font; if (!f || !arr) return;
    const fm = f.fontMatrix || [0.001, 0, 0, 0.001, 0, 0], name = (f.name || '').replace(/^[A-Z]{6}\+/, '');
    let x = 0; // text space, horizontal scaling included
    for (const g of arr) {
      if (typeof g === 'number') { x -= g / 1000 * ts.size * ts.Th; continue; }
      if (!g) continue;
      const gn0 = glyphName(f, g.originalCharCode), gu = gn0 && GLYPHU[gn0] != null ? GLYPHU[gn0] : g.unicode != null ? glyphText(g.unicode, g.originalCharCode, f) : null; // the font's glyph name first: some symbols (∑) come with no text at all
      if (g.originalCharCode != null && gu != null && g.originalCharCode < 256) { const m = umap[f.name] ||= {}; let u = gu;
        const gn = glyphName(f, g.originalCharCode);
        if (gn && GLYPHU[gn] != null) u = GLYPHU[gn];
        else if (EXTFONT.test(name) && OMX[g.originalCharCode] != null && (/^[\x00-\x7f]$/.test(u) || u.length > 1 || !u)) u = OMX[g.originalCharCode];
        if (u && !(g.originalCharCode in m)) m[g.originalCharCode] = u; }
      const adv = (g.width || 0) * fm[0] * ts.size * ts.Th, o = dev([x, ts.rise], Tm), e = dev([x + adv, ts.rise], Tm), up = dev([x, ts.rise + ts.size], Tm);
      const size = Math.hypot(up[0] - o[0], up[1] - o[1]);
      if (Math.abs(e[1] - o[1]) < 0.5 && up[1] < o[1] && gu != null && gu.trim())
        glyphs.push({u: gu, code: g.originalCharCode, gn: glyphName(f, g.originalCharCode), fc: g.fontChar, x: o[0], base: o[1], adv: e[0] - o[0], size, font: name, ln: f.loadedName, fo: f});
      x += adv + (ts.Tc + (g.isSpace ? ts.Tw : 0)) * ts.Th;
    }
    Tm = U.transform(Tm, [1, 0, 0, 1, x, 0]);
  };
  const addBar = (a, b, thick) => { const y = (a[1] + b[1]) / 2, w = Math.abs(b[0] - a[0]); if (Math.abs(a[1] - b[1]) < 1.6 && w >= 1.5 && thick < 2.5) bars.push({y, x0: Math.min(a[0], b[0]), x1: Math.max(a[0], b[0]), t: thick}); };
  let lineW = 1;
  for (let i = 0; i < ops.fnArray.length; i++) {
    const fn = ops.fnArray[i], a = ops.argsArray[i];
    switch (fn) {
      case O.save: stack.push({ctm: ctm.slice(), ts: {...ts}, lineW}); break;
      case O.restore: { const s = stack.pop(); if (s) { ctm = s.ctm; ts = s.ts; lineW = s.lineW; } break; }
      case O.transform: ctm = U.transform(ctm, a); break;
      case O.paintFormXObjectBegin: stack.push({ctm: ctm.slice(), ts: {...ts}, lineW}); if (a && a[0]) ctm = U.transform(ctm, a[0]); break;
      case O.paintFormXObjectEnd: { const s = stack.pop(); if (s) { ctm = s.ctm; ts = s.ts; lineW = s.lineW; } break; }
      case O.setLineWidth: lineW = a[0]; break;
      case O.beginText: Tm = [1, 0, 0, 1, 0, 0]; Tlm = [1, 0, 0, 1, 0, 0]; break;
      case O.setFont: ts.font = fontOf(a[0]); ts.size = a[1]; break;
      case O.setCharSpacing: ts.Tc = a[0]; break;
      case O.setWordSpacing: ts.Tw = a[0]; break;
      case O.setHScale: ts.Th = a[0] / 100; break;
      case O.setLeading: ts.TL = a[0]; break;
      case O.setTextRise: ts.rise = a[0]; break;
      case O.setTextMatrix: Tm = a.slice(0, 6); Tlm = Tm.slice(); break;
      case O.moveText: Tlm = U.transform(Tlm, [1, 0, 0, 1, a[0], a[1]]); Tm = Tlm.slice(); break;
      case O.setLeadingMoveText: ts.TL = -a[1]; Tlm = U.transform(Tlm, [1, 0, 0, 1, a[0], a[1]]); Tm = Tlm.slice(); break;
      case O.nextLine: Tlm = U.transform(Tlm, [1, 0, 0, 1, 0, -ts.TL]); Tm = Tlm.slice(); break;
      case O.showText: case O.showSpacedText: show(a[0]); break;
      case O.nextLineShowText: Tlm = U.transform(Tlm, [1, 0, 0, 1, 0, -ts.TL]); Tm = Tlm.slice(); show(a[0]); break;
      case O.nextLineSetSpacingShowText: ts.Tw = a[0]; ts.Tc = a[1]; Tlm = U.transform(Tlm, [1, 0, 0, 1, 0, -ts.TL]); Tm = Tlm.slice(); show(a[2]); break;
      case O.constructPath: {
        const nxt = ops.fnArray[i + 1]; if ([O.clip, O.eoClip, O.endPath].includes(nxt)) break;
        const sub = a[0], args = a[1]; let k = 0, cur = null;
        const tp = (x, y) => U.applyTransform(U.applyTransform([x, y], ctm), vp.transform);
        const sc = Math.hypot(ctm[2], ctm[3]) * Math.hypot(vp.transform[2], vp.transform[3]);
        for (const op of sub) {
          if (op === O.rectangle) { const x = args[k++], y = args[k++], w = args[k++], h = args[k++]; const p1 = tp(x, y), p2 = tp(x + w, y + h);
            const hh = Math.abs(p2[1] - p1[1]); if (hh < 2.5) addBar([p1[0], (p1[1] + p2[1]) / 2], [p2[0], (p1[1] + p2[1]) / 2], hh); }
          else if (op === O.moveTo) { cur = tp(args[k], args[k + 1]); k += 2; }
          else if (op === O.lineTo) { const q = tp(args[k], args[k + 1]); k += 2; if (cur) addBar(cur, q, lineW * sc); cur = q; }
          else if (op === O.curveTo) { cur = tp(args[k + 4], args[k + 5]); k += 6; }
          else if (op === O.curveTo2 || op === O.curveTo3) { cur = tp(args[k + 2], args[k + 3]); k += 4; }
        }
        break; }
    }
  }
  // a negation slash is drawn over the symbol it cancels: the two become one symbol (≠, ∉ …)
  for (let k = glyphs.length - 1; k >= 0; k--) { const sl = glyphs[k]; if (sl.u !== '\u0338') continue;
    const mid = sl.x + Math.max(sl.adv, sl.size * 0.3) / 2, t = glyphs.find(g => g !== sl && g.u.length === 1 && NOTOF[g.u] && Math.abs(g.base - sl.base) < sl.size * 0.3 && mid >= g.x - sl.size * 0.15 && mid <= g.x + g.adv + sl.size * 0.15);
    if (t) t.u = NOTOF[t.u]; glyphs.splice(k, 1); }
  // ink boxes from the embedded font itself; a rough box when the font is not embedded
  const fams = {}; let rough = false; for (const g of glyphs) if (!(g.ln in fams)) { fams[g.ln] = loadedFam(g.ln); if (!fams[g.ln] && !g.fo.isType3Font && !g.fo.missingFile) rough = true; }
  for (const g of glyphs) {
    const ext = EXTFONT.test(g.font);
    g.ext = ext;
    let ch = g.u;
    // the font's own glyph name first (MathType's MTEX and others are not laid out like TeX's extension font)
    const named = g.gn && GLYPHU[g.gn] != null;
    if (named) ch = GLYPHU[g.gn];
    else if (ext && (OMX[g.code] != null) && (!ch || /^[\x00-\x7f]$/.test(ch) || ch.length > 1)) ch = OMX[g.code];
    if (ext && (g.gn && !named ? /(tp|bt|mid|ex)$/.test(g.gn) : !named && OMXPIECE.has(g.code))) g.piece = true;
    const ma = mathAlnum(ch); if (ma) { ch = ma.c; g.st = ma.st; }
    g.c = ch.normalize('NFC');
    const fam = fams[g.ln]; let m = null;
    if (fam && g.fc) { mctx.font = `100px "${fam}"`; const t = mctx.measureText(g.fc); if (t.actualBoundingBoxAscent + t.actualBoundingBoxDescent > 0.5 || /\S/.test(g.c) === false) m = t; }
    if (m) { g.x0 = g.x - m.actualBoundingBoxLeft * g.size / 100; g.x1 = g.x + m.actualBoundingBoxRight * g.size / 100; g.y0 = g.base - m.actualBoundingBoxAscent * g.size / 100; g.y1 = g.base + m.actualBoundingBoxDescent * g.size / 100; }
    else if (ext) { g.x0 = g.x; g.x1 = g.x + Math.max(g.adv, g.size * 0.5); g.y0 = g.base - g.size * 0.05; g.y1 = g.base + g.size * (BIGOP[g.c] ? 1.0 : 1.15); }
    else { g.x0 = g.x; g.x1 = g.x + g.adv; g.y0 = g.base - g.size * (/[a-z]/.test(g.c) && !/[bdfhklt]/.test(g.c) ? 0.45 : 0.7); g.y1 = g.base + g.size * (/[gjpqy,;()\[\]{}|]/.test(g.c) ? 0.2 : 0.01); }
    if (g.x1 - g.x0 < 0.5) { g.x1 = g.x0 + Math.max(0.5, g.adv); }
    g.ital = ITALFONT.test(g.font) || g.st === 'it' || g.st === 'bfit';
    g.math = MATHFONT.test(g.font) || /[=+−×÷±∓≤≥≠≈≡∑∏∫√∂∇∞∈∉⊂⊆∪∩→⇒⇔′α-ωΓΔΘΛΞΠΣΦΨΩ]/.test(g.c) || !!g.st;
    delete g.fo;
  }
  return {glyphs, bars, w: vp.width, h: vp.height, rough, umap};
}

/* ---------- finding display formulas on a page ---------- */
function runsOf(glyphs){ // glyphs on one baseline, close together
  const gs = glyphs.slice().sort((a, b) => a.base - b.base || a.x0 - b.x0), runs = [];
  for (const g of gs) {
    const r = runs.find(r => Math.abs(r.base - g.base) < Math.min(r.size, g.size) * 0.25 && g.x0 - r.x1 < Math.max(r.size, g.size) * 1.2 && r.x0 - g.x1 < Math.max(r.size, g.size) * 1.2);
    if (r) { r.gs.push(g); r.x0 = Math.min(r.x0, g.x0); r.x1 = Math.max(r.x1, g.x1); r.y0 = Math.min(r.y0, g.y0); r.y1 = Math.max(r.y1, g.y1); r.size = Math.max(r.size, g.size); }
    else runs.push({gs: [g], base: g.base, size: g.size, x0: g.x0, x1: g.x1, y0: g.y0, y1: g.y1});
  }
  for (const r of runs) {
    r.gs.sort((a, b) => a.x0 - b.x0);
    let t = '', prev = null; for (const g of r.gs) { if (prev && g.x0 - prev.x1 > g.size * 0.18) t += ' '; t += g.c; prev = g; } r.text = t;
    // real words: three or more upright letters from a text font, or five or more small italic letters (emphasis)
    const words = []; let w = '', wi = true; prev = null;
    for (const g of r.gs.concat([{c: ' '}])) { if (/\p{L}/u.test(g.c) && !g.math && !GR[g.c]) { if (w && prev && (g.x0 - prev.x1 > g.size * 0.18 || !!prev.ital !== !!g.ital)) { words.push([w, wi]); w = ''; wi = true; } w += g.c; wi = wi && !!g.ital; } else { if (w) words.push([w, wi]); w = ''; wi = true; } prev = g; }
    r.words = words.filter(([x, it]) => !FUNC.test(x) && (it ? x.length >= 5 && /^[a-z]+$/.test(x) : x.length >= 3)).length;
    r.mathN = r.gs.filter(g => g.math).length;
    const lets = r.gs.filter(g => /\p{L}/u.test(g.c)), itl = lets.filter(g => g.ital || g.math).length;
    r.strong = r.words === 0 && (r.mathN >= Math.max(1, r.gs.length * 0.4) || r.gs.some(g => BIGOP[g.c] || g.ext) || /[=<>≤≥≠≈+−±×·→∈]/.test(r.text) && itl >= lets.length * 0.6);
    r.tag = /^\(\s*[\dA-Za-z]{1,3}(\.\d{1,3})?[a-z]?\s*\)$/.test(r.text.trim());
  }
  return runs;
}
function zones(data){
  const runs = runsOf(data.glyphs); if (!runs.length) return [];
  const sizes = data.glyphs.map(g => g.size).sort((a, b) => a - b), body = sizes[sizes.length >> 1] || 10;
  const text = runs.filter(r => r.words >= 2 || r.words >= 1 && r.gs.length > 12);
  const out = [];
  const near = (z, r, k) => r.y0 < z.y1 + body * k && r.y1 > z.y0 - body * k && r.x0 < z.x1 + body * 0.6 && r.x1 > z.x0 - body * 0.6;
  // an equation number sits level with its own formula: each piece belongs with the nearest number
  const tags = runs.filter(r => r.tag && r.x0 > data.w * 0.55), cyr = r => (r.y0 + r.y1) / 2;
  const owner = r => { const ds = tags.map(t => [Math.abs(cyr(t) - cyr(r)), t]).sort((a, b) => a[0] - b[0]); if (!ds.length || ds[0][0] > body * 2.5) return null; if (ds[1] && ds[1][0] - ds[0][0] < body * 0.3) return null; return ds[0][1]; };
  // two things in different columns of the page (a gap of more than a letter across the middle) never belong together
  const across = (a, b) => Math.max(a.x0 - b.x1, b.x0 - a.x1) > body && ((a.x1 < data.w * 0.55 && b.x0 > data.w * 0.45) || (b.x1 < data.w * 0.55 && a.x0 > data.w * 0.45));
  const dist = (a, b) => Math.max(0, a.y0 - b.y1, b.y0 - a.y1) + 0.3 * Math.max(0, a.x0 - b.x1, b.x0 - a.x1);
  for (const seed of runs) {
    if (!seed.strong || seed.used || seed.tag) continue;
    // a short math run inside a line of text is inline math, not a display formula
    if (text.some(t => Math.abs(t.base - seed.base) < body * 0.4 && (t.x1 > seed.x0 - body * 3 && t.x0 < seed.x1 + body * 3))) continue;
    const z = {x0: seed.x0, x1: seed.x1, y0: seed.y0, y1: seed.y1, runs: [seed], own: owner(seed)}; seed.used = true;
    for (let grew = true; grew;) { grew = false;
      for (const r of runs) { if (r.used || r.tag || text.includes(r)) continue;
        const o = owner(r); if (o && z.own && o !== z.own) continue;
        if (near(z, r, 0.45) && r.words === 0) { r.used = true; z.runs.push(r); z.x0 = Math.min(z.x0, r.x0); z.x1 = Math.max(z.x1, r.x1); z.y0 = Math.min(z.y0, r.y0); z.y1 = Math.max(z.y1, r.y1); grew = true; } } }
    const n = z.runs.reduce((s, r) => s + r.gs.length, 0);
    if (n < 3 && !z.runs.some(r => r.gs.some(g => BIGOP[g.c]))) { z.runs.forEach(r => r.used = false); continue; }
    // the equation number at the right edge
    for (const r of runs) if (r.tag && !r.used && r.y0 < z.y1 + body * 1.2 && r.y1 > z.y0 && (r.x0 > z.x1 || r.y0 >= z.y1 - 2 && r.x0 > (z.x0 + z.x1) / 2) && r.x0 - z.x1 < data.w * 0.4) { /* the number can sit just below a tall formula's last line */ r.used = true; z.tag = r; z.x1 = Math.max(z.x1, r.x1); z.y0 = Math.min(z.y0, r.y0); z.y1 = Math.max(z.y1, r.y1); }
    out.push(z);
  }
  // a small piece (a power, a limit) goes with the formula whose own symbols are closest to it
  const core = z => z.runs.filter(r => r.strong);
  for (const z of out) for (const r of z.runs.slice()) { if (r.strong) continue;
    const mine = Math.min(...core(z).map(q => dist(r, q)), 1e9); let best = null, bd = mine - 0.5;
    for (const o of out) if (o !== z && !core(o).some(q => across(r, q))) { const d = Math.min(...core(o).map(q => dist(r, q)), 1e9); if (d < bd) { bd = d; best = o; } }
    if (best) { z.runs.splice(z.runs.indexOf(r), 1); best.runs.push(r); } }
  for (const z of out) { const all = z.runs.concat(z.tag ? [z.tag] : []); z.x0 = Math.min(...all.map(r => r.x0)); z.x1 = Math.max(...all.map(r => r.x1)); z.y0 = Math.min(...all.map(r => r.y0)); z.y1 = Math.max(...all.map(r => r.y1)); }
  // pieces of one formula on several lines become one: a numbered formula's number is on its last line (or in its middle),
  // so two pieces that each carry a number, or an upper piece with a number, are separate formulas
  out.sort((a, b) => a.y0 - b.y0);
  for (let i = 0; i + 1 < out.length; i++) { const a = out[i], b = out[i + 1], gap = b.y0 - a.y1;
    const between = text.some(t => t.y0 > a.y1 - 1 && t.y1 < b.y0 + 1 && t.x1 > Math.min(a.x0, b.x0) && t.x0 < Math.max(a.x1, b.x1));
    // a lower piece that starts with + − = carries on the formula above (the line breaks before the sign)
    const first = b.runs.slice().sort((p, q) => p.x0 - q.x0)[0], cont = first && first.gs.length && /^[+−\-=<>≤≥×·]$/.test(first.gs.slice().sort((p, q) => p.x - q.x)[0].c || '');
    const apart = Math.max(a.x0 - b.x1, b.x0 - a.x1) > body; // side by side in two columns, not one above the other
    if (between || apart || a.tag || gap > body * (cont ? 1.6 : b.tag ? 0.9 : 0.5)) continue;
    a.x0 = Math.min(a.x0, b.x0); a.x1 = Math.max(a.x1, b.x1); a.y0 = Math.min(a.y0, b.y0); a.y1 = Math.max(a.y1, b.y1); a.runs.push(...b.runs); a.tag = b.tag; out.splice(i + 1, 1); i--; }
  // pieces side by side on one line, or overlapping, are one formula (two formulas set apart by a wide space)
  for (let i = 0; i < out.length; i++) for (let j = 0; j < out.length; j++) { if (i === j) continue; const a = out[i], b = out[j];
    const vo = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0), hg = Math.max(a.x0 - b.x1, b.x0 - a.x1);
    const overlap = vo > 0 && hg < 0, side = vo > Math.min(a.y1 - a.y0, b.y1 - b.y0) * 0.5 && hg < body * 5 && !(a.tag && b.tag) && !text.some(t => t.y0 < Math.min(a.y1, b.y1) && t.y1 > Math.max(a.y0, b.y0) && t.x0 > Math.min(a.x1, b.x1) - 1 && t.x1 < Math.max(a.x0, b.x0) + 1);
    const cols = across(a, b); // two columns of a page are never one formula
    if (!overlap && (!side || cols)) continue;
    a.x0 = Math.min(a.x0, b.x0); a.x1 = Math.max(a.x1, b.x1); a.y0 = Math.min(a.y0, b.y0); a.y1 = Math.max(a.y1, b.y1); a.runs.push(...b.runs); a.tag = a.tag || b.tag; out.splice(j, 1); i = -1; break; }
  // only numbers, brackets and stars: a table of results or a chart's axis, not a formula
  const numsOnly = z => [...z.runs, ...(z.tag ? [z.tag] : [])].every(r => r.gs.every(g => /^[0-9.,()\-−+∗*%\s]*$/.test(g.c || g.u || '')));
  // math inside a sentence: a line of text sits right on top of it, with none of the space a displayed formula gets
  const inLine = z => !z.tag && text.some(t => t.x1 > z.x0 && t.x0 < z.x1 && t.y1 <= z.y0 + 2 && t.y1 > z.y0 - body * 0.35);
  return out.filter(z => !numsOnly(z) && !inLine(z)).map(z => ({x: z.x0, y: z.y0, w: z.x1 - z.x0, h: z.y1 - z.y0, pts: [...z.runs, ...(z.tag ? [z.tag] : [])].flatMap(r => r.gs.map(g => [+g.x.toFixed(1), +g.base.toFixed(1)]))}));
}

/* ---------- reading one formula ---------- */
const H = a => a.y1 - a.y0, cx = a => (a.x0 + a.x1) / 2, cy = a => (a.y0 + a.y1) / 2;
const bbox = list => ({x0: Math.min(...list.map(a => a.x0)), x1: Math.max(...list.map(a => a.x1)), y0: Math.min(...list.map(a => a.y0)), y1: Math.max(...list.map(a => a.y1))});
function mainSize(atoms){
  const s = atoms.filter(a => a.g && !a.big && !a.delimTall && !BIGOP[a.c] && !a.g.ext).map(a => a.size); if (!s.length) return Math.max(...atoms.map(a => a.size || 10));
  const top = Math.max(...s), big = s.filter(x => x >= top * 0.8), cnt = {}; for (const x of big) cnt[x.toFixed(1)] = (cnt[x.toFixed(1)] || 0) + 1;
  return +Object.entries(cnt).sort((a, b) => b[1] - a[1] || b[0] - a[0])[0][0];
}
function glyphTex(g){
  let c = g.c;
  if (BIGOP[c]) return BIGOP[c];
  if (GR[c]) return '\\' + GR[c];
  if (SYM[c]) return SYM[c];
  if (/^[A-Za-z]$/.test(c)) {
    if (g.st === 'bb' || BBFONT.test(g.font)) return `\\mathbb{${c}}`;
    if (g.st === 'frak' || FRAKFONT.test(g.font)) return `\\mathfrak{${c}}`;
    if (g.st === 'cal' || /^[A-Z]$/.test(c) && CALFONT.test(g.font)) return `\\mathcal{${c}}`;
    if (g.st === 'bf' || g.st === 'bfit' || BOLDFONT.test(g.font)) return `\\mathbf{${c}}`;
    return c;
  }
  if (/^[0-9]$/.test(c)) return g.st === 'bf' ? `\\mathbf{${c}}` : c;
  if ('{}'.includes(c)) return '\\' + c;
  if (c === '\\') return '\\backslash';
  return c;
}
// an upright word: a function name (sin, log…), letters with a function name inside (i sin), a longer word as text, or single letters
function wordTex(w){
  const fn = x => x === 'Pr' ? '\\Pr' : x === 'mod' ? '\\bmod' : '\\' + x;
  if (FUNC.test(w)) return fn(w);
  if (w.length >= 4 && !/(sin|cos|tan|log|ln|exp|lim|max|min|det)/.test(w)) return `\\text{${w}}`;
  const out = []; let i = 0;
  while (i < w.length) { let hit = null; for (let L = Math.min(6, w.length - i); L >= 2; L--) { const p = w.slice(i, i + L); if (FUNC.test(p)) { hit = p; break; } }
    if (hit) { out.push(fn(hit)); i += hit.length; } else { out.push(w[i]); i++; } }
  return out.reduce((s, t) => s + (s && (/\\[a-zA-Z]+$/.test(s) || t.startsWith('\\')) ? ' ' : '') + t, '');
}
function atomize(glyphs, S){
  glyphs = glyphs.map(g => ({...g}));
  // a slash drawn over a sign negates it: ≠, ∉, ≮…
  const NEG = {'=':'≠','∈':'∉','<':'≮','>':'≯','≤':'≰','≥':'≱','⊂':'⊄','⊆':'⊈','≡':'≢','∼':'≁','≈':'≉','∃':'∄','∣':'∤'};
  for (const g of glyphs) if (/^[\u0338\/̸]$/.test(g.c) && (g.c !== '/' || CALFONT.test(g.font))) { const t = glyphs.find(h => h !== g && !h.negd && NEG[h.c] && Math.abs((h.x0 + h.x1) / 2 - (g.x0 + g.x1) / 2) < g.size * 0.35 && Math.abs(h.base - g.base) < g.size * 0.3); if (t) { t.c = NEG[t.c]; t.negd = true; t.x0 = Math.min(t.x0, g.x0); t.x1 = Math.max(t.x1, g.x1); g.dead = true; } }
  glyphs = glyphs.filter(g => !g.dead);
  const atoms = glyphs.map(g => ({g, c: g.c, size: g.size, x0: g.x0, x1: g.x1, y0: g.y0, y1: g.y1, base: g.base, tex: glyphTex(g), ital: g.ital, font: g.font}));
  // tall bracket pieces drawn from parts become one bracket
  const pieces = atoms.filter(a => a.g.piece && !'√'.includes(a.c)), used = new Set();
  for (const p of pieces) { if (used.has(p)) continue;
    const col = pieces.filter(q => !used.has(q) && Math.abs(q.x0 - p.x0) < S * 0.3 && q.c === p.c);
    if (col.length < 2 && !(OPEN + CLOSE).includes(p.c)) continue;
    col.forEach(q => used.add(q)); const b = bbox(col); Object.assign(col[0], b, {joined: true}); col.slice(1).forEach(q => q.dead = true); }
  let list = atoms.filter(a => !a.dead);
  for (const a of list) {
    a.big = !!BIGOP[a.c] && (a.g.ext || H(a) > S * 1.1 || a.size > S * 1.15);
    a.op = !!BIGOP[a.c];
    a.delim = (OPEN + CLOSE).includes(a.c);
    a.delimTall = a.delim && H(a) > S * 1.25;
    a.small = a.g && !a.op && !a.delimTall && a.size < S * 0.86;
  }
  // upright letters next to each other on one baseline make a word: sin, log, max, lim…
  list.sort((a, b) => a.x0 - b.x0);
  const up = a => /^\p{L}$/u.test(a.c) && !a.ital && !GR[a.c] && !(a.g && a.g.st) && !CALFONT.test(a.font || '') && !BBFONT.test(a.font || '');
  for (const a of list) {
    if (a.dead || !up(a) || a.word != null) continue;
    a.word = a.c; let end = a;
    for (;;) { const n = list.find(b => !b.dead && b !== end && b.word == null && up(b) && Math.abs(b.base - a.base) < a.size * 0.1 && Math.abs(b.size - a.size) < 0.3 && b.g.x > end.g.x && Math.abs(b.g.x - (end.g.x + end.g.adv)) < a.size * 0.08);
      if (!n) break; a.word += n.c; a.x1 = Math.max(a.x1, n.x1); a.y0 = Math.min(a.y0, n.y0); a.y1 = Math.max(a.y1, n.y1); n.dead = true; end = n; }
  }
  const out = list.filter(a => !a.dead);
  // italic letters spelling a function name (some PDFs set sin in italic): leave as letters, they read the same
  for (const a of out) if (a.word != null) {
    if (a.word.length === 1) { delete a.word; continue; }
    a.tex = wordTex(a.word);
    a.limword = LIMWORD.test(a.word);
  }
  return out;
}
// accents above a single symbol
function accents(atoms, S){
  for (const a of atoms) {
    const name = ACCENT[a.c]; if (!name || a.dead) continue;
    const under = atoms.filter(b => b !== a && !b.dead && b.y0 >= a.y1 - S * 0.15 && b.y0 - a.y1 < S * 0.35 && Math.abs(cx(b) - cx(a)) < Math.max(S * 0.3, (b.x1 - b.x0) * 0.6) && H(a) < S * 0.45);
    if (under.length !== 1) continue;
    const b = under[0]; b.tex = `\\${name}{${b.tex}}`; b.y0 = Math.min(b.y0, a.y0); a.dead = true;
  }
  return atoms.filter(a => !a.dead);
}
// fractions, roots, overlines: narrowest bar first so inner ones are read before outer ones
function barsPass(atoms, bars, S){
  bars = bars.slice().sort((a, b) => (a.x1 - a.x0) - (b.x1 - b.x0));
  for (const bar of bars) {
    const live = atoms.filter(a => !a.dead);
    const inSpan = a => cx(a) >= bar.x0 - 1 && cx(a) <= bar.x1 + 1;
    // a root: the root sign ends where the bar starts
    const rad = live.find(a => a.c === '√' && Math.abs(a.x1 - bar.x0) < S * 0.35 && Math.abs(a.y0 - bar.y) < S * 0.45);
    if (rad) {
      const inside = live.filter(a => a !== rad && inSpan(a) && a.y0 >= bar.y - S * 0.15 && a.y1 <= Math.max(rad.y1, bar.y + S * 1.6) + S * 0.2);
      const idx = live.filter(a => a !== rad && a.small && a.x1 <= rad.x0 + (rad.x1 - rad.x0) * 0.7 && a.x0 >= rad.x0 - S * 0.6 && a.y1 <= cy(rad) + S * 0.1 && a.y1 >= rad.y0 - S * 0.6);
      if (!inside.length) continue;
      const tex = `\\sqrt${idx.length ? `[${row(idx, S)}]` : ''}{${parse(inside, [], S)}}`;
      const b = bbox([rad, ...inside, ...idx]); inside.concat(idx).forEach(a => a.dead = true); rad.dead = true;
      atoms.push({comp: true, tex, ...b, y0: Math.min(b.y0, bar.y), base: baseOf(inside, S), size: S});
      continue;
    }
    // a fraction: things right above and right below the bar
    const others = bars.filter(o => o !== bar && o.x1 - o.x0 > (bar.x1 - bar.x0) * 1.05 && o.x0 < bar.x1 && o.x1 > bar.x0);
    const ceil = Math.max(-1e9, ...others.filter(o => o.y < bar.y - 0.5).map(o => o.y)), floor = Math.min(1e9, ...others.filter(o => o.y > bar.y + 0.5).map(o => o.y));
    const grab = (side) => { // stack outward from the bar while there is no big gap
      const cands = live.filter(a => inSpan(a) && (side < 0 ? a.y1 <= bar.y + S * 0.12 && a.y0 > ceil : a.y0 >= bar.y - S * 0.12 && a.y1 < floor)).sort((a, b) => side < 0 ? b.y1 - a.y1 : a.y0 - b.y0);
      const got = []; let edge = bar.y;
      for (const a of cands) { const gap = side < 0 ? edge - a.y1 : a.y0 - edge; if (gap > S * 0.75) break; got.push(a); edge = side < 0 ? Math.min(edge, a.y0) : Math.max(edge, a.y1); }
      // things on the same line as what was taken belong to it too
      const rows = live.filter(a => !got.includes(a) && inSpan(a) && got.some(g => Math.abs(g.base - a.base) < S * 0.3 && (side < 0 ? a.y1 <= bar.y + S * 0.12 : a.y0 >= bar.y - S * 0.12)));
      return got.concat(rows); };
    const num = grab(-1), den = grab(1);
    if (num.length && den.length) {
      const tex = `\\frac{${parse(num, [], S)}}{${parse(den, [], S)}}`, b = bbox([...num, ...den]);
      num.concat(den).forEach(a => a.dead = true);
      atoms.push({comp: true, frac: true, tex, x0: Math.min(b.x0, bar.x0), x1: Math.max(b.x1, bar.x1), y0: b.y0, y1: b.y1, base: bar.y + S * 0.25, size: S});
    } else if (den.length && !num.length && den.every(a => a.y0 - bar.y < S * 0.5)) { // a bar over something
      const tex = `\\overline{${parse(den, [], S)}}`, b = bbox(den); den.forEach(a => a.dead = true);
      atoms.push({comp: true, tex, ...b, y0: Math.min(b.y0, bar.y), base: baseOf(den, S), size: S});
    } else if (num.length && !den.length && num.every(a => bar.y - a.y1 < S * 0.35) && num.length > 1) {
      const tex = `\\underline{${parse(num, [], S)}}`, b = bbox(num); num.forEach(a => a.dead = true);
      atoms.push({comp: true, tex, ...b, y1: Math.max(b.y1, bar.y), base: baseOf(num, S), size: S});
    }
  }
  // a root sign with no bar (some programs draw the line as part of the sign): what sits under its top
  for (const rad of atoms.filter(a => a.c === '√' && !a.dead)) {
    const after = atoms.filter(a => !a.dead && a !== rad && a.x0 >= rad.x1 - S * 0.25 && a.y1 > rad.y0 && a.y0 < rad.y1 + S * 0.3).sort((a, b) => a.x0 - b.x0);
    if (!after.length) continue;
    let take = [after[0]], parens = [];
    if ('([{'.includes(after[0].c)) { let d = 0, k = 0;
      for (; k < after.length; k++) { const c = after[k].c; if (c === after[0].c) d++; else if (c === PAIR[after[0].c]) { d--; if (!d) break; } }
      if (k < after.length) { take = after.slice(1, k); parens = [after[0], after[k]]; } }
    else { // one symbol, with its powers
      const t0 = after[0]; take = [t0, ...after.slice(1).filter(a => a.small && a.x0 - t0.x1 < S * 0.3)]; }
    if (!take.length) continue;
    const tex = `\\sqrt{${parse(take, [], S)}}`, b = bbox([rad, ...take, ...parens]); take.concat(parens).forEach(a => a.dead = true); rad.dead = true;
    atoms.push({comp: true, tex, ...b, base: baseOf(take, S), size: S});
  }
  return atoms.filter(a => !a.dead);
}
function baseOf(list, S){ const m = list.filter(a => a.g && !a.small && !a.delimTall && !a.big); if (m.length) return m.map(a => a.base).sort((a, b) => a - b)[m.length >> 1]; const c = list.find(a => a.comp); return c ? c.base : list[0] ? list[0].base : 0; }
// limits under and over big operators and lim / max / min
function limitsPass(atoms, S){
  const ops = atoms.filter(a => (a.op && (a.big || a.g && a.g.ext)) || a.limword).sort((a, b) => a.x0 - b.x0);
  for (const op of ops) {
    if (op.dead) continue;
    const ov = a => a.x1 > op.x0 - S * 0.25 && a.x0 < op.x1 + S * 0.25 && cx(a) > op.x0 - S * 0.6 && cx(a) < op.x1 + S * 0.6;
    const isLim = (a, side) => !a.dead && a !== op && (a.small || a.comp && a.size < S) && ov(a) && (side > 0 ? a.y1 > op.y1 + S * 0.15 && cy(a) > op.y1 - S * 0.1 && a.y0 - op.y1 < S * 0.9 : a.y0 < op.y0 - S * 0.15 && cy(a) < op.y0 + S * 0.1 && op.y0 - a.y1 < S * 0.9);
    const take = side => { const seed = atoms.filter(a => isLim(a, side)); if (!seed.length) return [];
      // the rest of the limit's line, even where it sticks out past the operator
      const base = seed[0].base, line = atoms.filter(a => !a.dead && a !== op && a.small && Math.abs(a.base - base) < S * 0.25 && (side > 0 ? cy(a) > op.y1 - S * 0.1 : cy(a) < op.y0 + S * 0.1));
      const otherOp = a => ops.some(o => o !== op && !o.dead && cx(a) > o.x0 - S * 0.1 && cx(a) < o.x1 + S * 0.1);
      const got = new Set(seed.filter(a => !otherOp(a))); let grew = true; while (grew) { grew = false; for (const a of line) if (!got.has(a) && !otherOp(a) && [...got].some(g => a.x0 - g.x1 < S * 0.35 && g.x0 - a.x1 < S * 0.35)) { got.add(a); grew = true; } }
      // and anything stacked right under it (two-line limits)
      return [...got]; };
    const lo = take(1), hi = op.limword ? [] : take(-1);
    if (!lo.length && !hi.length) continue;
    lo.concat(hi).forEach(a => a.dead = true);
    const head = op.op ? BIGOP[op.c] : op.tex;
    op.tex = head + (lo.length ? `_{${row(lo, mainSize(lo) || S * 0.7)}}` : '') + (hi.length ? `^{${row(hi, mainSize(hi) || S * 0.7)}}` : '') + (op.op ? '' : ' ');
    op.limits = true; const b = bbox([op, ...lo, ...hi]); Object.assign(op, b);
    op.comp = true; op.size = S;
  }
  return atoms.filter(a => !a.dead);
}
// matrices and cases from tall brackets
function gridPass(atoms, S){
  const tall = atoms.filter(a => a.delimTall && !a.dead).sort((a, b) => a.x0 - b.x0);
  for (const o of tall) {
    if (o.dead || !OPEN.includes(o.c)) continue;
    const cl = tall.find(c => c !== o && !c.dead && c.x0 > o.x1 && c.c === PAIR[o.c] && Math.abs(c.y0 - o.y0) < S * 0.4 && Math.abs(c.y1 - o.y1) < S * 0.4);
    const right = cl ? cl.x0 : Infinity;
    const inside = atoms.filter(a => !a.dead && a !== o && a !== cl && a.x0 >= o.x1 - 1 && a.x1 <= right + 1 && cy(a) > o.y0 && cy(a) < o.y1 && (cl || a.x0 < o.x1 + S * 25));
    const main = inside.filter(a => a.g && !a.small && !a.delimTall && !a.op && !a.limits || a.frac);
    const bases = []; for (const a of main.slice().sort((p, q) => p.base - q.base)) { const r = bases.find(b => Math.abs(b.base - a.base) < S * 0.6); if (r) r.n++; else bases.push({base: a.base, n: 1}); }
    if (bases.length < 2) continue;
    if (!cl && o.c !== '{') continue;
    // rows: each atom to its nearest line
    const rows = bases.map(b => ({base: b.base, its: []}));
    for (const a of inside) rows.slice().sort((p, q) => Math.abs(p.base - (a.small ? a.base : a.base)) - Math.abs(q.base - a.base))[0].its.push(a);
    // columns: gaps wider than a space that line up in every row
    const gapsOf = its => { const s = its.slice().sort((a, b) => a.x0 - b.x0), g = []; let e = -Infinity; for (const a of s) { if (e > -Infinity && a.x0 - e > S * (cl ? 0.8 : 1.4)) g.push([e, a.x0]); e = Math.max(e, a.x1); } return g; };
    const cuts = []; for (const r of rows) for (const g of gapsOf(r.its)) { const m = (g[0] + g[1]) / 2; if (!cuts.some(c => Math.abs(c - m) < S)) cuts.push(m); }
    cuts.sort((a, b) => a - b);
    const keep = cuts.filter(c => rows.every(r => !r.its.some(a => a.x0 < c - 1 && a.x1 > c + 1)));
    const body = rows.map(r => { const cells = Array.from({length: keep.length + 1}, () => []); for (const a of r.its) { let k = 0; while (k < keep.length && cx(a) > keep[k]) k++; cells[k].push(a); }
      return cells.map(c => c.length ? parse(c, [], S) : '').join(' & '); }).join(' \\\\ ');
    const env = !cl ? 'cases' : o.c === '(' ? 'pmatrix' : o.c === '[' ? 'bmatrix' : o.c === '{' ? 'Bmatrix' : o.c === '|' ? 'vmatrix' : o.c === '‖' ? 'Vmatrix' : 'matrix';
    const b = bbox([o, ...(cl ? [cl] : []), ...inside]);
    inside.forEach(a => a.dead = true); o.dead = true; if (cl) cl.dead = true;
    atoms.push({comp: true, tex: `\\begin{${env}}${body}\\end{${env}}`, ...b, base: (o.y0 + o.y1) / 2 + S * 0.25, size: S, wide: true});
  }
  return atoms.filter(a => !a.dead);
}
// one line of a formula: symbols left to right, small raised or lowered ones are powers and subscripts of the symbol before
function row(atoms, S, depth = 0){
  if (!atoms.length) return '';
  if (atoms.length === 1 || depth > 12) return atoms.slice().sort((a, b) => a.x0 - b.x0).map(a => a.tex).join(' ');
  S = S || mainSize(atoms);
  const list = atoms.slice().sort((a, b) => a.x0 - b.x0 || a.y0 - b.y0);
  const mains = list.filter(a => !a.small);
  const B = baseOf(mains.length ? mains : list, S);
  const out = []; // {a, sub: [], sup: []}
  for (const a of list) {
    const last = out[out.length - 1];
    let kind = '';
    if (a.small || (a.g && a.size < S * 0.86)) {
      const ref = last && !last.a.delimTall && !last.a.big && !last.a.comp && last.a.base != null ? last.a.base : B;
      const d = ref - a.base;
      if (d > S * 0.16) kind = 'sup'; else if (d < -S * 0.06) kind = 'sub';
      if (last && last.a.delimTall) { kind = cy(a) < cy(last.a) ? 'sup' : 'sub'; }
      if (last && (last.a.comp || last.a.big) && !last.a.limits) { kind = cy(a) < (last.a.big ? cy(last.a) : B - S * 0.3) ? 'sup' : 'sub'; }
      if (ACCENT[a.c] === 'hat' && a.c === '^') kind = '';
      if (a.c === '′' || a.c === '″') kind = 'sup';
    } else if (a.c === '′' || a.c === "'") kind = 'sup';
    if (kind && last && !REL.test(last.a.tex)) { last[kind].push(a); continue; }
    if (kind && !last && list.length > 1 && !/^'+$/.test(a.tex)) { out.push({a: {tex: '{}'}, sub: kind === 'sub' ? [a] : [], sup: kind === 'sup' ? [a] : []}); continue; }
    out.push({a, sub: [], sup: []});
  }
  // tall brackets that pair up stretch around what they hold
  const toks = out.map(o => {
    let t = o.a.tex;
    if (o.sub.length) t += `_{${row(o.sub, mainSize(o.sub), depth + 1)}}`;
    if (o.sup.length) { const sp = row(o.sup, mainSize(o.sup), depth + 1); t += /^'+$/.test(sp) ? sp : `^{${sp}}`; }
    const all = [o.a, ...o.sub, ...o.sup].filter(x => x.x1 != null);
    return {t, a: o.a, x0: o.a.x0, x1: all.length ? Math.max(...all.map(x => x.x1)) : o.a.x1};
  });
  const stack = [];
  toks.forEach((k, i) => { const a = k.a; if (!a.delimTall) return;
    if (OPEN.includes(a.c) && !(CLOSE.includes(a.c) && stack.length && toks[stack[stack.length - 1]].a.c === a.c)) stack.push(i);
    else if (CLOSE.includes(a.c)) { const j = stack.findLastIndex(s => PAIR[toks[s].a.c] === a.c); if (j >= 0) { const s = stack.splice(j)[0]; toks[s].left = true; k.right = true; } } });
  let pre = '', post = '';
  for (const k of toks) if (k.a.delimTall) {
    const d = DELTEX[k.a.c] || k.a.c, rest = k.t.slice(k.a.tex.length);
    if (k.left) k.t = '\\left' + d + rest; else if (k.right) k.t = '\\right' + d + rest;
    else if (OPEN.includes(k.a.c) && !CLOSE.includes(k.a.c)) { k.t = '\\left' + d + rest; post = ' \\right.'; }
    else if (CLOSE.includes(k.a.c) && !OPEN.includes(k.a.c)) { k.t = '\\right' + d + rest; pre = '\\left. '; }
    else k.t = d + rest;
  }
  // wide gaps between parts are spaces
  let s = '', prev = null;
  for (const k of toks) {
    if (prev && k.x0 != null && prev.x1 != null && k.x0 - prev.x1 > S * 0.9 && !REL.test(k.a.tex || '') && !REL.test(prev.a.tex || '')) s += ' \\quad ';
    const glue = s && /^[A-Za-z0-9.]$/.test(prev && prev.t || '') && /^[A-Za-z0-9.]/.test(k.t) && !/\\quad $/.test(s);
    s += glue ? k.t : (s && !/[\s{(]$/.test(s) ? ' ' : '') + k.t;
    prev = k;
  }
  return tidy(pre + s + post);
}
function tidy(s){ return s.replace(/\. ?\. ?\./g, '\\ldots ').replace(/\s+/g, ' ').replace(/ ([_^])/g, '$1').replace(/\{ /g, '{').replace(/ \}/g, '}').replace(/\( /g, '(').replace(/ \)/g, ')').replace(/ ,/g, ',').trim(); }
// everything after the bars: limits, grids, then the lines of the formula
function parse(atoms, bars, S){
  if (!atoms.length) return '';
  S = mainSize(atoms) || S;
  let list = atoms.slice();
  list = barsPass(list, bars || [], S);
  list = limitsPass(list, S);
  list = gridPass(list, S);
  // lines: by the baselines of normal-size symbols
  const mains = list.filter(a => !a.small && !a.delimTall && !a.big && !(a.limits && !a.limword));
  const lines = [];
  for (const a of mains.slice().sort((p, q) => p.base - q.base)) { const l = lines.find(l => Math.abs(l.base - a.base) < S * 0.9); if (l) { l.its.push(a); l.base = (l.base * (l.its.length - 1) + a.base) / l.its.length; } else lines.push({base: a.base, its: [a]}); }
  if (lines.length <= 1) return row(list, S);
  // two lines that never overlap in height are separate lines of the formula; everything else goes to its nearest line
  lines.sort((a, b) => a.base - b.base);
  for (const a of list) if (!mains.includes(a)) { const c = (a.big || a.delimTall || a.limits) ? cy(a) + S * 0.25 : a.base; lines.slice().sort((p, q) => Math.abs(p.base - c) - Math.abs(q.base - c))[0].its.push(a); }
  const rows = lines.map(l => ({x0: Math.min(...l.its.map(a => a.x0)), tex: row(l.its, S), its: l.its}));
  // line up at the first = (or other relation) when the lines share one
  const relX = r => { const a = r.its.filter(a => REL.test(a.tex)).sort((p, q) => p.x0 - q.x0)[0]; return a ? a.x0 : null; };
  const xs = rows.map(relX), aligned = xs.filter(x => x != null).length >= 2 && xs.every(x => x == null || Math.abs(x - xs.find(v => v != null)) < S * 0.6);
  if (aligned) return `\\begin{aligned}${rows.map((r, i) => { const t = r.tex; if (xs[i] == null) return '& ' + t; const m = t.match(/(^|[^\\a-zA-Z])(=|<|>|\\le|\\ge|\\ne|\\approx|\\equiv|\\to|:=)/); return m ? t.slice(0, m.index + m[1].length) + '&' + t.slice(m.index + m[1].length) : '& ' + t; }).join(' \\\\ ')}\\end{aligned}`;
  return `\\begin{gathered}${rows.map(r => r.tex).join(' \\\\ ')}\\end{gathered}`;
}
function read(data, box, pts){
  const pad = 1.5, inBox = a => cx(a) >= box.x - pad && cx(a) <= box.x + box.w + pad && cy(a) >= box.y - pad && cy(a) <= box.y + box.h + pad;
  const mine = pts && pts.length ? g => pts.some(p => Math.abs(p[0] - g.x) < 0.6 && Math.abs(p[1] - g.base) < 0.6) : inBox;
  let glyphs = data.glyphs.filter(g => mine(g) && String(g.c).trim());
  if (!glyphs.length) return {latex: '', tag: ''};
  const bars = data.bars.filter(b => (b.x0 + b.x1) / 2 >= box.x - pad && (b.x0 + b.x1) / 2 <= box.x + box.w + pad && b.y >= box.y - pad && b.y <= box.y + box.h + pad);
  let S = mainSize(glyphs.map(g => ({g, c: g.c, size: g.size})));
  // the equation number at the right: (3), (2.1), (4a), set apart from the formula by a wide gap
  let tag = '';
  { const xs = glyphs.slice().sort((a, b) => b.x1 - a.x1), last = xs[0];
    if (last && last.c === ')') { const band = xs.filter(g => Math.abs(g.base - last.base) < S * 0.3); let t = ''; let k = 0;
      for (; k < band.length && k < 8; k++) { t = band[k].c + t; if (band[k].c === '(') break; }
      const open = band[k], restG = glyphs.filter(g => !band.slice(0, k + 1).includes(g));
      if (open && /^\(\s*[\dA-Za-z]{1,3}(\.\d{1,3})?[a-z]?\s*\)$/.test(t) && restG.length && open.x0 - Math.max(...restG.filter(g => g.y1 > open.y0 && g.y0 < open.y1 || true).filter(g => g.x1 < open.x0 + 1).map(g => g.x1).concat([-1e9])) > S * 0.7
        && !restG.some(g => g.x0 > open.x0)) { tag = t.slice(1, -1).trim(); glyphs = restG; } } }
  let atoms = atomize(glyphs, S);
  S = mainSize(atoms) || S;
  atoms = accents(atoms, S);
  const latex = parse(atoms, bars, S);
  return {latex: latex.replace(/\s+/g, ' ').trim(), tag};
}
window.MathRead = {pageData, zones, read, runsOf, fixText, fixNot, isMathFont: name => MATHFONT.test(String(name || '').replace(/^[A-Z]{6}\+/, ''))};
})();
