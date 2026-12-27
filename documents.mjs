// Turns Word, Excel, PowerPoint and text files into pictures of their pages, all inside the browser
// (nothing is uploaded anywhere). readDocument() yields pages: { w, h, n, total, draw(scale) -> canvas }.
// Each reader lays the document out in a hidden frame, so the board's own styles never touch it.

const lib = name => import(`./vendor/office-${name}.min.mjs`);
const tick = ms => new Promise(r => setTimeout(r, ms));
const say = m => Object.assign(new Error(m), { friendly: true });
export const DOC_ACCEPT = '.pdf,.docx,.docm,.dotx,.doc,.xlsx,.xlsm,.xltx,.xls,.xlsb,.ods,.csv,.tsv,.pptx,.ppsx,.pptm,.potx,.txt,.md,.log,application/pdf,image/*';

/* ---------- what is this file? ---------- */
const EXT = {
  docx: 'word', docm: 'word', dotx: 'word', doc: 'doc', xlsx: 'sheet', xlsm: 'sheet', xltx: 'sheet', xls: 'sheet', xlsb: 'sheet', ods: 'sheet',
  csv: 'csv', tsv: 'csv', pptx: 'slides', ppsx: 'slides', pptm: 'slides', potx: 'slides', txt: 'text', md: 'text', log: 'text',
};
export function docKind(file) { return EXT[(file.name.split('.').pop() || '').toLowerCase()] || (file.type === 'text/plain' ? 'text' : file.type === 'text/csv' ? 'csv' : null); }

export async function* readDocument(file) {
  let kind = docKind(file); const buf = await file.arrayBuffer(), head = new Uint8Array(buf, 0, Math.min(8, buf.byteLength));
  if (!buf.byteLength) throw say('the file is empty.');
  const zip = head[0] === 0x50 && head[1] === 0x4b, ole = head[0] === 0xd0 && head[1] === 0xcf;
  if (ole && kind !== 'text' && kind !== 'csv') {   // old Office file, or a new one locked with a password
    const { CFB } = await lib('xlsx'), box = CFB.read(new Uint8Array(buf), { type: 'array' });
    if (CFB.find(box, 'EncryptedPackage')) throw say('it is locked with a password. Remove the password and upload it again.');
    if (kind === 'word') kind = 'doc';
    if (kind === 'slides') throw say('it is an old PowerPoint file. Save it as .pptx or PDF and upload it again.');
    if (kind === 'doc') { yield* textPages(oldWordText(box, CFB)); return; }
  } else if (kind === 'doc') {
    if (zip) kind = 'word'; else if (head[0] === 0x7b) throw say('it is an RTF file. Save it as .docx or PDF and upload it again.'); else kind = 'text';
  } else if (!zip && (kind === 'word' || kind === 'slides')) throw say('the file is damaged or is not really a ' + (kind === 'word' ? 'Word' : 'PowerPoint') + ' file.');
  if (kind === 'word') yield* wordPages(buf);
  else if (kind === 'slides') yield* slidePages(buf);
  else if (kind === 'sheet') yield* sheetPages(buf);
  else if (kind === 'csv') yield* sheetPages(null, decode(buf));
  else yield* textPages(decode(buf));
}
function decode(buf) {
  const b = new Uint8Array(buf);
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(buf);
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(buf);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch { return new TextDecoder('windows-1252').decode(buf); }
}

/* ---------- hidden frame + picture of an element ---------- */
let carlito;   // stands in for Calibri (same letter widths) on computers that don't have it
async function calibriFont() {
  if (carlito === undefined) {
    const c = document.createElement('canvas').getContext('2d'), wide = f => { c.font = `72px ${f}`; return c.measureText('Working mmm iii 123').width; };
    if (wide('Calibri, monospace') !== wide('monospace')) return carlito = '';
    try {
      carlito = (await Promise.all([[400, 'normal'], [700, 'normal'], [400, 'italic'], [700, 'italic']].map(async ([w, s]) => {
        const r = await fetch(`vendor/fonts/carlito-latin-${w}-${s}.woff2`); if (!r.ok) throw 0;
        return `@font-face{font-family:Carlito;font-weight:${w};font-style:${s};src:url(${await dataURL(await r.blob())}) format('woff2')}`;
      }))).join('\n');
    } catch { carlito = ''; }
  }
  return carlito;
}
function dataURL(blob) { return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(blob); }); }
function fontStack(f) {
  if (!f || /sans-serif|monospace|[^-]serif\s*$/.test(f)) return f;
  const tail = /times|cambria|georgia|garamond|roman|book|palatino|serif/i.test(f) ? "'Times New Roman',Times,serif"
    : /courier|consol|mono|menlo/i.test(f) ? "'Courier New',monospace"
    : /calibri|aptos|carlito|--docx/i.test(f) ? 'Calibri,Carlito,Arial,sans-serif' : 'Arial,Helvetica,sans-serif';
  return `${f}, ${tail}`;
}
async function frame(width) {
  const fr = document.createElement('iframe');
  fr.style.cssText = `position:fixed;left:-20000px;top:0;width:${width}px;height:1200px;border:0;pointer-events:none`;
  fr.setAttribute('aria-hidden', 'true'); fr.tabIndex = -1;
  document.body.append(fr);
  const d = fr.contentDocument; d.open(); d.write('<!doctype html><html><head></head><body style="margin:0"></body></html>'); d.close();
  const font = await calibriFont();
  if (font) {
    const st = d.createElement('style'); st.textContent = font; d.head.append(st);
    await Promise.all(['400', '700', 'italic 400', 'italic 700'].map(v => d.fonts.load(`${v} 16px Carlito`))).catch(() => {});
  }
  const root = d.createElement('div'); root.className = 'dq-root'; d.body.append(root);
  return { d, root, font, close: () => fr.remove() };
}
const isSafari = /^((?!chrome|chromium|android|crios|fxios|edg).)*safari/i.test(navigator.userAgent);
// html is drawn through an SVG picture, so the browser itself sets the text, tables and lists
async function picture(el, w, h, css, scale, rootStyle = '', view) {
  const v = view || { x: 0, y: 0, w, h };
  const body = new XMLSerializer().serializeToString(el);
  const W = Math.round(w * scale), H = Math.round(h * scale);
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="${v.x} ${v.y} ${v.w} ${v.h}"><foreignObject x="0" y="0" width="${Math.max(w, v.w)}" height="${Math.max(h, v.h)}">`
    + `<div xmlns="http://www.w3.org/1999/xhtml" class="dq-root" style="${rootStyle.replace(/"/g, '&quot;')}"><style>${css.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</style>${body}</div></foreignObject></svg>`;
  const img = new Image(); img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg.replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]/g, '').replace(/&#(?:x(?:[0-8bcef]|1[0-9a-f])|[0-8]|1[124-9]|2\d|3[01]);/gi, ''));
  await new Promise((res, rej) => { img.onload = res; img.onerror = () => rej(new Error('a page could not be drawn')); });
  try { await img.decode(); } catch { /* older browsers */ }
  const c = document.createElement('canvas'); c.width = W; c.height = H;
  const ctx = c.getContext('2d'), paint = () => { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, W, H); ctx.drawImage(img, 0, 0, W, H); };
  paint(); if (isSafari) { await tick(180); paint(); }   // Safari shows pictures inside the page only on a second go
  return c;
}
// pictures the page points to have to travel inside it
async function inlinePictures(el) {
  const got = new Map(), get = async u => { if (!got.has(u)) got.set(u, dataURL(await (await fetch(u)).blob()).catch(() => '')); return got.get(u); };
  for (const c of el.querySelectorAll('canvas')) {
    const i = c.ownerDocument.createElement('img'); try { i.src = c.toDataURL(); } catch { continue; }
    i.style.cssText = c.style.cssText; i.style.width = i.style.width || c.clientWidth + 'px'; i.style.height = i.style.height || c.clientHeight + 'px'; c.replaceWith(i);
  }
  for (const n of [el, ...el.querySelectorAll('*')]) {
    for (const a of ['src', 'href', 'xlink:href']) { const v = n.getAttribute(a); if (v && v.startsWith('blob:')) n.setAttribute(a, await get(v)); }
    const st = n.getAttribute('style');
    if (st && st.includes('blob:')) { let out = st; for (const u of new Set(st.match(/blob:[^"')\s]+/g))) out = out.split(u).join(await get(u)); n.setAttribute('style', out); }
  }
}

/* ---------- filling pages: move blocks onto a page until it is full ---------- */
// shell() returns { page, into }: an empty page already in the frame, and the place its blocks go
function fill(blocks, shell, limit) {
  const pages = []; let cur = shell(), used = 0; pages.push(cur.page);
  const extra = () => Math.max(cur.page.scrollHeight, cur.page.offsetHeight) - limit, over = () => extra() > 1;
  const next = () => { cur = shell(); used = 0; pages.push(cur.page); };
  // the line on the screen where this page is full
  const foot = () => cur.into.getBoundingClientRect().bottom - (parseFloat(cur.into.ownerDocument.defaultView.getComputedStyle(cur.into).paddingBottom) || 0) - extra();
  const lastHeading = b => { const h = b.previousElementSibling; return used > 1 && h && isHeading(h) ? h : null; };   // a heading never stays alone at the foot of a page
  const queue = [...blocks].reverse();
  while (queue.length) {
    const b = queue.pop(); cur.into.append(b);
    if (!over()) { used++; continue; }
    if (b.tagName === 'TABLE') { table(b); continue; }
    const at = foot(); if (b.getBoundingClientRect().bottom <= at + 1) { b.style.marginBottom = '0'; used++; continue; }
    const rest = splitText(b, at); if (rest) { next(); queue.push(rest); continue; }
    if (!used) { used++; continue; }                       // one picture taller than a page: it is shrunk to fit later
    const h = lastHeading(b); b.remove(); queue.push(b); if (h) { h.remove(); queue.push(h); } next();
  }
  function table(t) {
    const rows = [...t.rows].filter(r => r.closest('table') === t).reverse(), h = lastHeading(t); t.remove();
    const empty = () => { const k = t.cloneNode(false); for (const c of t.children) if (c.tagName === 'COLGROUP') k.append(c.cloneNode(true)); cur.into.append(k); return k; };
    let part = empty(), n = 0;
    while (rows.length) {
      const r = rows.pop(); part.append(r); if (!over()) { n++; continue; }
      const rest = splitRow(r, foot());
      if (rest) { rows.push(rest); next(); part = empty(); n = 0; continue; }
      if (!n && !used) { n++; continue; }
      r.remove(); rows.push(r); if (!n) { part.remove(); if (h) h.remove(); }
      next(); if (!n && h) { cur.into.append(h); used++; } part = empty(); n = 0;
    }
    used++;
  }
  return pages;
}
// Cut a paragraph at the line that no longer fits; returns the part that goes on the next page.
function splitText(p, bottom) {
  if (p.tagName !== 'P' || p.querySelector('img,svg,table,canvas')) return null;
  const d = p.ownerDocument, r = d.createRange(), w = d.createTreeWalker(p, NodeFilter.SHOW_TEXT), top = p.getBoundingClientRect().top; let t;
  while ((t = w.nextNode())) {
    if (!t.data) continue; r.selectNodeContents(t);
    if (![...r.getClientRects()].some(q => q.bottom > bottom + 1)) continue;
    let lo = 0, hi = t.data.length - 1;
    while (lo < hi) { const m = (lo + hi) >> 1; r.setStart(t, m); r.setEnd(t, m + 1); if (r.getBoundingClientRect().bottom > bottom + 1) hi = m; else lo = m + 1; }
    r.setStart(t, lo); r.setEnd(t, Math.min(lo + 1, t.data.length)); const q = r.getBoundingClientRect(); if (q.top - top < 24) return null;
    r.setStart(t, lo); r.setEndAfter(p.lastChild);
    const rest = p.cloneNode(false); rest.append(r.extractContents()); rest.classList.add('dq-on'); rest.style.marginTop = '0'; rest.style.textIndent = '0'; p.style.marginBottom = '0';
    return rest;
  }
  return null;
}
function splitRow(row, bottom) {
  const cells = [...row.cells]; if (cells.some(c => c.rowSpan > 1) || bottom - row.getBoundingClientRect().top < 60) return null;
  const cut = cells.map(c => {   // first thing in each cell that does not fit
    const k = [...c.children].findIndex(e => e.getBoundingClientRect().bottom > bottom - 4); return k < 0 ? null : { c, k, e: c.children[k] };
  });
  if (!cut.some(Boolean)) return null;
  const moves = cut.map(x => { if (!x) return []; const rest = x.e.getBoundingClientRect().top < bottom - 20 ? splitText(x.e, bottom - 4) : null; return rest ? [rest, ...[...x.c.children].slice(x.k + 1)] : [...x.c.children].slice(x.k); });
  // nothing would stay behind: move the whole row instead
  if (cut.every((x, i) => x && x.k === 0 && moves[i][0] === x.e)) return null;
  const rest = row.cloneNode(false); rest.style.height = row.style.height = '';
  cells.forEach((c, i) => { const n = c.cloneNode(false); n.style.height = c.style.height = ''; n.append(...moves[i]); rest.append(n); });
  return rest;
}
const isHeading = el => /^H[1-6]$/.test(el.tagName) || /heading|title/i.test(el.className || '');

/* ---------- Word (.docx) ---------- */
const SYMBOLS = { 0xa7: '▪', 0xa8: '□', 0x6e: '■', 0x6c: '●', 0x75: '◆', 0x71: '❑', 0x76: '❖', 0xd8: '➢', 0xfc: '✓', 0xfb: '✗', 0xe0: '→', 0xf0: '⇨', 0xb7: '•' };   // Wingdings and Symbol
const PAGE_NO = '\ue000', PAGE_ALL = '\ue001';
async function prepareWord(buf, JSZip) {
  const zip = await JSZip.loadAsync(buf), W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  if (!zip.file('word/document.xml')) throw say('the Word file is damaged or is not a .docx file.');
  const edit = async (name, fn) => { const f = zip.file(name); if (!f) return; const x = new DOMParser().parseFromString(await f.async('string'), 'application/xml'); if (x.querySelector('parsererror')) return; fn(x); zip.file(name, new XMLSerializer().serializeToString(x)); };
  await edit('word/document.xml', x => {
    // Word notes where its own pages began. Keep the note where a paragraph starts a page, so ours start there too.
    for (const b of [...x.getElementsByTagNameNS(W, 'lastRenderedPageBreak')]) {
      let p = b; while (p && !(p.localName === 'p' && p.namespaceURI === W)) p = p.parentNode;
      const first = p && [...p.getElementsByTagNameNS(W, '*')].find(n => ['t', 'drawing', 'pict', 'object', 'br', 'tab', 'lastRenderedPageBreak'].includes(n.localName)) === b;
      b.remove();
      if (!first || !p.parentNode || p.parentNode.localName !== 'body') continue;
      let pr = [...p.childNodes].find(n => n.localName === 'pPr');
      if (!pr) { pr = x.createElementNS(W, 'w:pPr'); p.insertBefore(pr, p.firstChild); }
      if (!pr.getElementsByTagNameNS(W, 'pageBreakBefore').length) pr.append(x.createElementNS(W, 'w:pageBreakBefore'));
    }
  });
  await edit('word/document.xml', x => {   // some programs leave the page size out: use Letter with 1 inch margins
    const body = x.getElementsByTagNameNS(W, 'body')[0]; if (!body) return;
    if (![...body.children].some(n => n.localName === 'sectPr')) body.append(x.createElementNS(W, 'w:sectPr'));
    const add = (s, name, o) => { if ([...s.children].some(n => n.localName === name)) return; const e = x.createElementNS(W, 'w:' + name); for (const k in o) e.setAttributeNS(W, 'w:' + k, o[k]); s.append(e); };
    for (const s of x.getElementsByTagNameNS(W, 'sectPr')) { add(s, 'pgSz', { w: 12240, h: 15840 }); add(s, 'pgMar', { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 720, footer: 720, gutter: 0 }); }
  });
  const parts = Object.keys(zip.files).filter(n => /^word\/(header|footer)\d*\.xml$/.test(n));
  for (const n of parts) await edit(n, x => {
    const mark = (nodes, m) => { let done = false; for (const t of nodes) { t.textContent = done ? '' : m; done = true; } };
    const which = s => /^\s*PAGE\b/.test(s) ? PAGE_NO : /^\s*(NUMPAGES|SECTIONPAGES)\b/.test(s) ? PAGE_ALL : null;
    for (const f of x.getElementsByTagNameNS(W, 'fldSimple')) { const m = which(f.getAttributeNS(W, 'instr') || ''); if (m) mark([...f.getElementsByTagNameNS(W, 't')], m); }
    let m = null, shown = false, code = ''; const texts = [];
    for (const e of [...x.getElementsByTagNameNS(W, '*')]) {
      if (e.localName === 'fldChar') {
        const t = e.getAttributeNS(W, 'fldCharType');
        if (t === 'begin') { m = null; shown = false; code = ''; texts.length = 0; }
        else if (t === 'separate') { m = which(code); shown = true; }
        else if (t === 'end') { if (m && shown) mark(texts.splice(0), m); m = null; shown = false; }
      } else if (e.localName === 'instrText') code += e.textContent; else if (e.localName === 't' && shown) texts.push(e);
    }
  });
  return zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
}
async function* wordPages(buf) {
  const { parseAsync, renderDocument, JSZip } = await lib('docx');
  const opt = { inWrapper: false, useBase64URL: true, breakPages: true, ignoreLastRenderedPageBreak: false, renderComments: false, renderChanges: false };
  const nodes = await renderDocument(await parseAsync(await prepareWord(buf, JSZip), opt), opt);
  const f = await frame(1600);
  try {
    let css = nodes.filter(n => n.nodeName === 'STYLE').map(n => n.textContent).join('\n')
      .replace(/:root/g, '.dq-root').replace(/font-family:\s*([^;}]+)/g, (m, v) => `font-family: ${fontStack(v.trim())}`);
    css = css.replace(/[\uf000-\uf0ff]/g, c => SYMBOLS[c.charCodeAt(0) & 255] || '•');
    css += '\np.dq-on::before{content:none!important;counter-increment:none!important} p.dq-on{counter-set:none!important;display:block!important}\nsection.docx{hyphens:manual} section.docx>footer{display:flex;flex-direction:column;justify-content:flex-end} .docx img{max-width:none}';
    const st = f.d.createElement('style'); st.textContent = css; f.d.head.append(st);
    const sections = nodes.filter(n => n.nodeName === 'SECTION'); f.root.append(...sections);
    for (const e of f.root.querySelectorAll('[style*="font-family"]')) e.style.fontFamily = fontStack(e.style.fontFamily);
    { const w = f.d.createTreeWalker(f.root, NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode())) if (/[\uf000-\uf0ff]/.test(t.data)) t.data = t.data.replace(/[\uf000-\uf0ff]/g, c => SYMBOLS[c.charCodeAt(0) & 255] || '•'); }
    await Promise.all([...f.root.querySelectorAll('img')].map(i => i.decode().catch(() => {})));
    const hasInk = s => [...s.querySelectorAll(':scope > article')].some(a => a.textContent.trim() || a.querySelector('img,svg,table,canvas'));
    const pages = [];
    for (const s of sections) {
      if (!hasInk(s) && sections.length > 1) { s.remove(); continue; }
      const limit = parseFloat(getComputedStyle(s).minHeight) || 0, arts = [...s.querySelectorAll(':scope > article')];
      if (!limit || s.scrollHeight <= limit * 1.06 || !arts.length) { pages.push({ s, limit }); continue; }
      const columns = arts.some(a => parseInt(a.style.columnCount) > 1), notes = [...s.children].filter(c => c.tagName === 'OL');
      const blocks = arts.flatMap(a => [...a.children]);
      if (columns && s.scrollHeight <= limit * 1.25) { pages.push({ s, limit }); continue; }
      notes.forEach(n => n.remove());
      const out = fill(blocks, () => {
        const page = s.cloneNode(false), into = arts[0].cloneNode(false);
        for (const c of s.children) { if (c.tagName === 'ARTICLE') { if (!into.isConnected && !into.parentNode) page.append(into); } else page.append(c.cloneNode(true)); }
        s.before(page); return { page, into };
      }, limit);
      if (notes.length) out[out.length - 1].querySelector(':scope > article').after(...notes);
      s.remove(); for (const p of out) pages.push({ s: p, limit });
    }
    // list numbers carry on from page to page
    const count = {}, view = f.d.defaultView, apply = (v, set) => { if (!v || v === 'none') return; const t = v.trim().split(/\s+/); for (let i = 0; i + 1 < t.length; i += 2) count[t[i]] = set ? +t[i + 1] : (count[t[i]] || 0) + +t[i + 1]; };
    apply(view.getComputedStyle(f.root).counterReset, true);
    pages.forEach((p, i) => {
      p.counters = Object.entries(count).map(([k, v]) => `${k} ${v}`).join(' ');
      for (const e of p.s.querySelectorAll('p')) { if (!/-num-/.test(e.className) && !e.className) continue; apply(view.getComputedStyle(e).counterSet, true); apply(view.getComputedStyle(e, '::before').counterIncrement, false); }
      const w = f.d.createTreeWalker(p.s, NodeFilter.SHOW_TEXT); let t;
      while ((t = w.nextNode())) if (/[\ue000\ue001]/.test(t.data)) t.data = t.data.replaceAll(PAGE_NO, i + 1).replaceAll(PAGE_ALL, pages.length);
    });
    for (let i = 0; i < pages.length; i++) {
      const { s, limit, counters } = pages[i], w = s.offsetWidth, full = Math.max(s.scrollHeight, s.offsetHeight), h = limit || full;
      const k = full > h + 1 ? full / h : 1;   // a little too tall: the whole page is made slightly smaller
      yield { w, h, n: i + 1, total: pages.length, draw: scale => picture(s, w, h, f.font + css, scale, counters ? `counter-reset:${counters}` : '', { x: -(w * k - w) / 2, y: 0, w: w * k, h: h * k }) };
    }
  } finally { f.close(); }
}

/* ---------- old Word (.doc): the words only ---------- */
function oldWordText(box, CFB) {
  const get = n => { const e = CFB.find(box, n); return e && Uint8Array.from(e.content); };
  const doc = get('/WordDocument') || get('WordDocument'); if (!doc) throw say('it is not a Word file.');
  const v = new DataView(doc.buffer), flags = v.getUint16(0x0a, true);
  if (flags & 0x100) throw say('it is locked with a password. Remove the password and upload it again.');
  const tab = get(flags & 0x200 ? '1Table' : '0Table'); if (!tab) throw say('it is a very old Word file. Save it as .docx or PDF and upload it again.');
  const t = new DataView(tab.buffer), end0 = v.getUint32(0x4c, true); let p = v.getUint32(0x1a2, true); const stop = p + v.getUint32(0x1a6, true);
  while (p < stop && tab[p] === 1) p += 3 + t.getUint16(p + 1, true);
  if (tab[p] !== 2) throw say('its text could not be read. Save it as .docx or PDF and upload it again.');
  const len = t.getUint32(p + 1, true), n = (len - 4) / 12, a = p + 5; let out = '';
  const ansi = new TextDecoder('windows-1252'), wide = new TextDecoder('utf-16le');
  for (let i = 0; i < n; i++) {
    const c0 = t.getUint32(a + i * 4, true), c1 = Math.min(t.getUint32(a + i * 4 + 4, true), end0); if (c0 >= c1) continue;
    const fc = t.getUint32(a + (n + 1) * 4 + i * 8 + 2, true);
    out += fc & 0x40000000 ? ansi.decode(doc.subarray((fc & 0x3fffffff) / 2, (fc & 0x3fffffff) / 2 + (c1 - c0))) : wide.decode(doc.subarray(fc, fc + (c1 - c0) * 2));
  }
  let depth = 0, codeAt = [], clean = '';
  for (const ch of out) {   // fields hold a hidden code and then the text people see
    if (ch === '\x13') { depth++; codeAt.push(true); } else if (ch === '\x14') codeAt[depth - 1] = false;
    else if (ch === '\x15') { depth = Math.max(0, depth - 1); codeAt.length = depth; } else if (!codeAt.includes(true)) clean += ch;
  }
  return clean.replace(/\x07\x07/g, '\n').replace(/\x07/g, '\t').replace(/\r/g, '\n').replace(/\x0b/g, '\n').replace(/\x1e/g, '-').replace(/[\x00-\x08\x0e-\x1f]/g, '');
}

/* ---------- plain text ---------- */
async function* textPages(text) {
  const f = await frame(900), w = 794, h = 1123;
  const css = '.pg{box-sizing:border-box;width:794px;min-height:1123px;padding:72px 76px;background:#fff;color:#1d1d1f;font:16px/1.55 Calibri,Carlito,Arial,sans-serif} .pg p{margin:0;min-height:1.55em;white-space:pre-wrap;overflow-wrap:anywhere;tab-size:6}';
  try {
    const st = f.d.createElement('style'); st.textContent = css; f.d.head.append(st);
    const blocks = [];
    for (const part of text.replace(/\r\n?/g, '\n').replace(/\s+$/, '').split('\n')) for (const bit of part.split('\f')) {
      // very long lines are cut at spaces so they can run over to the next page
      for (const s of bit.length > 1200 ? bit.match(/[\s\S]{1,1100}(?:\s|$)|[\s\S]{1,1100}/g) : [bit]) { const p = f.d.createElement('p'); p.textContent = s; blocks.push(p); }
    }
    const pages = fill(blocks, () => { const page = f.d.createElement('div'); page.className = 'pg'; f.root.append(page); return { page, into: page }; }, h);
    for (let i = 0; i < pages.length; i++) yield { w, h, n: i + 1, total: pages.length, draw: s => picture(pages[i], w, h, f.font + css, s) };
  } finally { f.close(); }
}

/* ---------- PowerPoint (.pptx) ---------- */
async function* slidePages(buf) {
  const { init, setThemeFonts, JSZip } = await lib('pptx');
  let ratio = 9 / 16; const fonts = {};
  try {
    const zip = await JSZip.loadAsync(buf), x = await zip.file('ppt/presentation.xml').async('string'), th = await zip.file('ppt/theme/theme1.xml')?.async('string') || '';
    for (const k of ['major', 'minor']) fonts[k] = th.match(new RegExp(`<a:${k}Font>\\s*<a:latin typeface="([^"]*)"`))?.[1];
    const m = x.match(/<p:sldSz[^>]*>/)[0]; ratio = +m.match(/cy="(\d+)"/)[1] / +m.match(/cx="(\d+)"/)[1];
  } catch { throw say('the PowerPoint file is damaged or is not a .pptx file.'); }
  const w = 1280, h = Math.round(w * ratio), f = await frame(w + 40);
  try {
    const box = f.d.createElement('div'); f.root.append(box);
    const base = f.d.createElement('style'); base.textContent = `.pptx-preview-slide-wrapper{font-family:${fontStack(`'${(fonts.minor || 'Calibri').replace(/['"<>&;{}]/g, '')}'`)}}`; f.d.head.append(base);
    setThemeFonts(fonts);
    await init(box, { width: w, height: h }).preview(buf);
    const slides = [...box.querySelectorAll('.pptx-preview-slide-wrapper')];
    await tick(80);   // charts are drawn a moment after the slides
    const css = [...f.d.querySelectorAll('style'), ...document.querySelectorAll('style[data-pptx]')].map(s => s.textContent).join('\n');
    for (let i = 0; i < slides.length; i++) {
      const s = slides[i];
      yield { w, h, n: i + 1, total: slides.length, draw: async scale => {
        await inlinePictures(s); s.style.margin = '0';
        for (const e of s.querySelectorAll('[style*="font-family"]')) e.style.fontFamily = fontStack(e.style.fontFamily);
        return picture(s, w, h, css, scale);
      } };
    }
  } finally { f.close(); }
}

/* ---------- Excel and CSV ---------- */
const MAX_SHEET_PAGES = 60;
const PALETTE = ('000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF800000008000000080808000800080008080C0C0C0808080' +
  '9999FF993366FFFFCCCCFFFF660066FF80800066CCCCCCFF000080FF00FFFFFF0000FFFF800080800000008080 0000FF00CCFFCCFFFFCCFFCCFFFF9999CCFFFF99CCCC99FFFFCC99' +
  '3366FF33CCCC99CC00FFCC00FF9900FF6600666699969696003366339966003300333300993300993366333399333333').replace(/ /g, '').match(/.{6}/g);
function tinted(hex, t) {
  if (!t) return '#' + hex;
  const c = hex.match(/../g).map(x => parseInt(x, 16)); return '#' + c.map(v => Math.round(t < 0 ? v * (1 + t) : v + (255 - v) * t).toString(16).padStart(2, '0')).join('');
}
// colours, bold, borders and alignment of every cell, read straight from the file
async function sheetLook(buf, JSZip, names) {
  const zip = await JSZip.loadAsync(buf), xml = async n => { const f = zip.file(n); return f && new DOMParser().parseFromString(await f.async('string'), 'application/xml'); };
  const kids = (e, n) => e ? [...e.children].filter(c => !n || c.localName === n) : [], kid = (e, n) => kids(e, n)[0];
  const theme = await xml('xl/theme/theme1.xml'), st = await xml('xl/styles.xml'), wb = await xml('xl/workbook.xml'), rel = await xml('xl/_rels/workbook.xml.rels');
  if (!st || !wb || !rel) return null;
  const sch = theme && theme.getElementsByTagNameNS('*', 'clrScheme')[0], base = kids(sch).map(c => { const k = c.firstElementChild; return (k && (k.getAttribute('lastClr') || k.getAttribute('val'))) || '000000'; });
  const th = base.length > 11 ? [base[1], base[0], base[3], base[2], ...base.slice(4)] : ['FFFFFF', '000000'];
  const color = e => {
    if (!e) return null; const t = +(e.getAttribute('tint') || 0);
    if (e.getAttribute('rgb')) return tinted(e.getAttribute('rgb').slice(-6), t);
    if (e.getAttribute('theme')) return tinted(th[+e.getAttribute('theme')] || '000000', t);
    const i = e.getAttribute('indexed'); return i !== null && PALETTE[+i] ? '#' + PALETTE[+i] : null;
  };
  const root = st.documentElement, on = e => e && e.getAttribute('val') !== '0' && e.getAttribute('val') !== 'false';
  const fonts = kids(kid(root, 'fonts')).map(x => ({ size: +(kid(x, 'sz')?.getAttribute('val') || 11), name: kid(x, 'name')?.getAttribute('val') || 'Calibri', b: on(kid(x, 'b')), i: on(kid(x, 'i')), u: !!kid(x, 'u'), s: on(kid(x, 'strike')), color: color(kid(x, 'color')) }));
  const fills = kids(kid(root, 'fills')).map(x => {
    const p = kid(x, 'patternFill'), g = kid(x, 'gradientFill');
    if (g) return color(g.getElementsByTagNameNS('*', 'color')[0]);
    if (!p || !p.getAttribute('patternType') || p.getAttribute('patternType') === 'none') return null;
    return p.getAttribute('patternType') === 'gray125' ? null : color(kid(p, 'fgColor'));
  });
  const WID = { thin: '1px solid', hair: '1px dotted', dotted: '1px dotted', dashed: '1px dashed', dashDot: '1px dashed', dashDotDot: '1px dashed', medium: '2px solid', mediumDashed: '2px dashed', thick: '3px solid', double: '3px double' };
  const borders = kids(kid(root, 'borders')).map(x => { const o = {}; for (const s of ['left', 'right', 'top', 'bottom']) { const e = kid(x, s), k = e && WID[e.getAttribute('style')]; if (k) o[s] = `${k} ${color(kid(e, 'color')) || '#000'}`; } return o; });
  const xfs = kids(kid(root, 'cellXfs')).map(x => { const a = kid(x, 'alignment'); return { font: fonts[+x.getAttribute('fontId')] || fonts[0], fill: fills[+x.getAttribute('fillId')], border: borders[+x.getAttribute('borderId')] || {}, h: a?.getAttribute('horizontal'), v: a?.getAttribute('vertical'), wrap: on2(a?.getAttribute('wrapText')), indent: +(a?.getAttribute('indent') || 0) }; });
  const paths = new Map(kids(rel.documentElement).map(r => [r.getAttribute('Id'), r.getAttribute('Target')])), sheets = {};
  for (const s of wb.getElementsByTagNameNS('*', 'sheet')) {
    const id = [...s.attributes].find(a => a.localName === 'id' && a.name !== 'sheetId'), target = id && paths.get(id.value); if (!target || !names.includes(s.getAttribute('name'))) continue;
    const f = zip.file(target.startsWith('/') ? target.slice(1) : 'xl/' + target); if (!f) continue;
    const src = await f.async('string'), cells = {}, rows = {}, cols = [];
    for (const m of src.matchAll(/<(?:\w+:)?c\s([^>]*?)\/?>/g)) { const r = m[1].match(/\br="([A-Z]+\d+)"/), k = m[1].match(/\bs="(\d+)"/); if (r && k) cells[r[1]] = +k[1]; }
    for (const m of src.matchAll(/<(?:\w+:)?row\s([^>]*?)\/?>/g)) { const r = m[1].match(/\br="(\d+)"/), k = m[1].match(/\bs="(\d+)"/), h = m[1].match(/\bht="([\d.]+)"/); if (r) rows[+r[1] - 1] = { s: k && /customFormat="(1|true)"/.test(m[1]) ? +k[1] : null, ht: h ? +h[1] * 96 / 72 : null }; }
    for (const m of src.matchAll(/<(?:\w+:)?col\s([^>]*?)\/?>/g)) { const g = n => { const q = m[1].match(new RegExp(`\\b${n}="([^"]+)"`)); return q && q[1]; }; cols.push({ a: +g('min') - 1, b: +g('max') - 1, s: g('style') === null ? null : +g('style') }); }
    sheets[s.getAttribute('name')] = { cells, rows, cols, grid: !/showGridLines="(0|false)"/.test(src) };
  }
  return { xfs, sheets };
}
const on2 = v => v === '1' || v === 'true';
const spread = (sizes, room) => {   // cut a run of columns or rows into groups that fit
  const out = []; let from = 0, sum = 0;
  sizes.forEach((s, i) => { if (sum + s > room && i > from) { out.push([from, i]); from = i; sum = 0; } sum += s; });
  out.push([from, sizes.length]); return out;
};
async function* sheetPages(buf, csv) {
  const { read, utils, JSZip } = await lib('xlsx');
  let wb; try { wb = csv != null ? read(csv, { type: 'string', raw: true }) : read(new Uint8Array(buf), { type: 'array', cellStyles: true, cellFormula: false }); }
  catch (e) { throw say(/password/i.test(e.message) ? 'it is locked with a password. Remove the password and upload it again.' : 'the sheet is damaged or could not be read.'); }
  const visible = wb.SheetNames.filter((n, i) => !(wb.Workbook?.Sheets?.[i]?.Hidden) && wb.Sheets[n]['!ref']);
  let look = null; if (buf && new Uint8Array(buf, 0, 2)[0] === 0x50) try { look = await sheetLook(buf, JSZip, visible); } catch (e) { console.warn('sheet colours', e); }
  const W = 1123, H = 794, PAD = 26, TOP = 40, NUM = 40, HEADH = 22, f = await frame(W + 40);
  const css = `.xs{position:relative;width:${W}px;height:${H}px;background:#fff;overflow:hidden;font:14.67px/1.25 Calibri,Carlito,Arial,sans-serif;color:#000}
.xs .nm{position:absolute;left:${PAD}px;top:12px;font-size:15px;font-weight:700;color:#3d4450}.xs .grid{position:absolute;left:${PAD}px;top:${TOP}px;transform-origin:0 0;overflow:hidden}
.xs .c,.xs .h{position:absolute;box-sizing:border-box;display:flex}.xs .c{border-right:1px solid #d9dce1;border-bottom:1px solid #d9dce1}.xs .c.ng{border-color:transparent}
.xs .c span{padding:0 3px;white-space:pre;flex:0 0 auto}.xs .c.w span{white-space:pre-wrap;overflow-wrap:anywhere;flex:1 1 auto;min-width:0}
.xs .h{background:#eef0f3;border-right:1px solid #cfd3d9;border-bottom:1px solid #cfd3d9;color:#5b6370;font-size:12px;align-items:center;justify-content:center}`;
  try {
    const st = f.d.createElement('style'); st.textContent = css; f.d.head.append(st);
    const ruler = document.createElement('canvas').getContext('2d'); ruler.font = '14.67px Calibri, Carlito, Arial';
    const plan = [];
    for (const name of visible) {
      const ws = wb.Sheets[name], lk = look && look.sheets[name], R = utils.decode_range(ws['!ref']);
      const styleOf = (r, c) => { if (!lk) return null; const a = utils.encode_cell({ r, c }), i = lk.cells[a] ?? lk.rows[r]?.s ?? lk.cols.find(k => c >= k.a && c <= k.b)?.s; return i == null ? null : look.xfs[i]; };
      const textOf = c => c == null || c.t === 'z' ? '' : c.w != null ? String(c.w) : c.v == null ? '' : String(c.v);
      const colored = s => s && ((s.fill && s.fill.toLowerCase() !== '#ffffff') || Object.keys(s.border).length);
      // the part that is really used
      let r1 = -1, c1 = -1;
      for (const a in ws) { if (a[0] === '!') continue; const p = utils.decode_cell(a); if (textOf(ws[a]) || (lk && lk.cells[a] != null && colored(look.xfs[lk.cells[a]]))) { r1 = Math.max(r1, p.r); c1 = Math.max(c1, p.c); } }
      if (r1 < 0) continue;
      const merges = (ws['!merges'] || []).filter(m => m.s.r <= r1 && m.s.c <= c1); for (const m of merges) { if (textOf(ws[utils.encode_cell(m.s)])) { r1 = Math.max(r1, Math.min(m.e.r, m.s.r + 200)); c1 = Math.max(c1, Math.min(m.e.c, m.s.c + 60)); } }
      const cw = []; for (let c = 0; c <= c1; c++) {
        const k = ws['!cols']?.[c]; let w = k?.hidden ? 0 : k?.wpx || 64;
        if (csv != null || !ws['!cols']) { w = csv != null ? 40 : 64; for (let r = 0; r <= Math.min(r1, 400); r++) w = Math.max(w, Math.min(320, ruler.measureText(textOf(ws[utils.encode_cell({ r, c })])).width * 1.06 + 16)); }
        cw.push(Math.round(w));
      }
      { // text in the last column may run on past it, as in Excel: give it a few empty columns
        let need = 0; for (let r = 0; r <= Math.min(r1, 2000); r++) { const cell = ws[utils.encode_cell({ r, c: c1 })], t = textOf(cell), s = styleOf(r, c1); if (t && cell.t === 's' && !s?.wrap && !t.includes('\n') && !merges.some(m => r >= m.s.r && r <= m.e.r && c1 >= m.s.c && c1 <= m.e.c)) need = Math.max(need, ruler.measureText(t).width * ((s?.font?.size || 11) / 11) + 12 - cw[c1]); }
        for (let k = 0; need > 0 && k < 7; k++, need -= 64) { cw.push(64); c1++; }
      }
      const total = cw.reduce((a, b) => a + b, 0) || 1, zoom = (() => { const z = (W - PAD * 2 - 2) / (total + NUM); if (z >= .62) return Math.min(1.3, z);
        let best = .85, n = 1e9; for (const q of [.85, .8, .75, .7, .65]) { const k = spread(cw, (W - PAD * 2) / q - NUM).length; if (k < n) { n = k; best = q; } } return best; })();
      const rowCap = MAX_SHEET_PAGES * 60, lastRow = Math.min(r1, rowCap);
      const measure = f.d.createElement('div'); measure.className = 'xs'; measure.style.height = 'auto'; f.root.append(measure);
      const tall = []; const inMerge = new Map(); for (const m of merges) for (let r = m.s.r; r <= Math.min(m.e.r, lastRow); r++) for (let c = m.s.c; c <= Math.min(m.e.c, c1); c++) inMerge.set(r * 20000 + c, m);
      for (let r = 0; r <= lastRow; r++) {
        const k = ws['!rows']?.[r]; if (k?.hidden) { tall.push(0); continue; }
        let h = lk?.rows[r]?.ht || k?.hpx || 0;
        {   // tall enough for its text, even where the file's own row would cut it
          const set = h; h = h || 20;
          for (let c = 0; c <= c1; c++) {
            const s = styleOf(r, c), t = textOf(ws[utils.encode_cell({ r, c })]); if (!t || inMerge.has(r * 20000 + c)) continue;
            const px = (s?.font?.size || 11) * 96 / 72; if (!set) h = Math.max(h, px * 1.36);
            if (s?.wrap || t.includes('\n')) { const e = cellBox(f.d, t, s, 0, 0, cw[c], null, 'left', true); measure.append(e); e.style.position = 'static'; e.style.height = 'auto'; h = Math.max(h, e.offsetHeight + 2); e.remove(); }
          }
        }
        tall.push(Math.round(Math.min(h, 560)));
      }
      measure.remove();
      const colsets = spread(cw, (W - PAD * 2) / zoom - NUM), rowsets = spread(tall, (H - TOP - PAD) / zoom - HEADH);
      const xs = [0], ys = [0]; cw.forEach((w, i) => xs.push(xs[i] + w)); tall.forEach((h, i) => ys.push(ys[i] + h));
      let part = 0; const parts = colsets.length * rowsets.length;
      for (const cs of colsets) for (const rs of rowsets) plan.push({ name, ws, styleOf, textOf, merges, inMerge, xs, ys, cs, rs, zoom, c1, lastRow, grid: !lk || lk.grid, csv: csv != null, label: (csv != null ? '' : name) + (parts > 1 ? `${csv != null ? '' : '  ·  '}part ${++part} of ${parts}` : '') });
    }
    if (!plan.length) throw say('there is nothing in this sheet.');
    const count = Math.min(plan.length, MAX_SHEET_PAGES);
    for (let i = 0; i < count; i++) {
      const p = plan[i];
      yield { w: W, h: H, n: i + 1, total: count, cut: plan.length > count ? plan.length : 0, draw: async scale => {
        const page = f.d.createElement('div'); page.className = 'xs';
        const nm = f.d.createElement('div'); nm.className = 'nm'; nm.textContent = p.label; page.append(nm);
        const g = f.d.createElement('div'); g.className = 'grid'; page.append(g);
        const x0 = p.xs[p.cs[0]], y0 = p.ys[p.rs[0]], gw = p.xs[p.cs[1]] - x0, gh = p.ys[p.rs[1]] - y0;
        g.style.cssText = `width:${NUM + gw + 1}px;height:${HEADH + gh + 1}px;transform:scale(${p.zoom})`;
        const area = f.d.createElement('div'); area.style.cssText = `position:absolute;left:${NUM}px;top:${HEADH}px;width:${gw + 1}px;height:${gh + 1}px;overflow:hidden`;
        const head = (t, x, y, w, h) => { const e = f.d.createElement('div'); e.className = 'h'; e.style.cssText = `left:${x}px;top:${y}px;width:${w}px;height:${h}px`; e.textContent = t; g.append(e); };
        head('', 0, 0, NUM, HEADH);
        for (let c = p.cs[0]; c < p.cs[1]; c++) if (p.xs[c + 1] > p.xs[c]) head(utils.encode_col(c), NUM + p.xs[c] - x0, 0, p.xs[c + 1] - p.xs[c], HEADH);
        const later = [], done = new Set();
        for (let r = p.rs[0]; r < p.rs[1]; r++) {
          const h = p.ys[r + 1] - p.ys[r]; if (!h) continue; head(r + 1, 0, HEADH + p.ys[r] - y0, NUM, h);
          for (let c = p.cs[0]; c < p.cs[1]; c++) {
            const w = p.xs[c + 1] - p.xs[c]; if (!w) continue; const m = p.inMerge.get(r * 20000 + c);
            if (m) {
              if (done.has(m)) continue; done.add(m);
              const a = m.s, mw = p.xs[Math.min(m.e.c, p.c1) + 1] - p.xs[a.c], mh = p.ys[Math.min(m.e.r, p.lastRow) + 1] - p.ys[a.r], cell = p.ws[utils.encode_cell(a)], s = p.styleOf(a.r, a.c);
              area.append(cellBox(f.d, p.textOf(cell), s, p.xs[a.c] - x0, p.ys[a.r] - y0, mw, mh, side(cell, p), false, p.grid)); continue;
            }
            const cell = p.ws[utils.encode_cell({ r, c })], t = p.textOf(cell), s = p.styleOf(r, c), al = s?.h || side(cell, p);
            const e = cellBox(f.d, t, s, p.xs[c] - x0, p.ys[r] - y0, w, h, side(cell, p), false, p.grid);
            // like Excel: long text runs over empty neighbours, but never over a filled one
            if (t && !s?.wrap && !t.includes('\n') && (!cell || cell.t !== 'n')) {
              let run = w; const empty = k => k <= p.c1 && !p.inMerge.has(r * 20000 + k) && !p.textOf(p.ws[utils.encode_cell({ r, c: k })]);
              if (al !== 'right' && al !== 'center') for (let k = c + 1; empty(k) && k < p.cs[1]; k++) run += p.xs[k + 1] - p.xs[k]; else if (al === 'center') run = w;
              if (c === p.c1 && c + 1 === p.cs[1]) run += 0;
              const sp = e.querySelector('span');
              if (run > w) { const o = e.cloneNode(false); o.style.width = run + 'px'; o.style.background = 'none'; o.style.border = '0'; o.style.overflow = 'hidden'; o.append(sp); later.push(o); }
            }
            area.append(e);
          }
        }
        area.append(...later); g.append(area); f.root.append(page);
        try { return await picture(page, W, H, f.font + css, scale); } finally { page.remove(); }
      } };
    }
  } finally { f.close(); }
}
const side = (cell, p) => !cell ? 'left' : cell.t === 'n' || cell.t === 'd' || (p.csv && /^\s*[-+]?[\d,]*\.?\d+%?\s*$/.test(String(cell.v))) ? 'right' : cell.t === 'b' || cell.t === 'e' ? 'center' : 'left';
function cellBox(d, text, s, x, y, w, h, auto, measuring, grid = true) {
  const e = d.createElement('div'), wrap = s?.wrap || text.includes('\n'); e.className = 'c' + (wrap ? ' w' : '') + (grid ? '' : ' ng');
  const al = { left: 'flex-start', right: 'flex-end', center: 'center', centerContinuous: 'center' }[s?.h] || { left: 'flex-start', right: 'flex-end', center: 'center' }[auto];
  let css = `left:${x}px;top:${y}px;width:${w}px;${h == null ? '' : `height:${h}px;`}overflow:hidden;justify-content:${al};align-items:${{ top: 'flex-start', center: 'center' }[s?.v] || 'flex-end'};`;
  if (s) {
    const f = s.font;
    if (f) css += `font-family:${fontStack(`'${f.name.replace(/['"<>&;]/g, '')}'`)};font-size:${(f.size * 96 / 72).toFixed(2)}px;` + (f.b ? 'font-weight:700;' : '') + (f.i ? 'font-style:italic;' : '') + (f.u || f.s ? `text-decoration:${f.u ? 'underline ' : ''}${f.s ? 'line-through' : ''};` : '') + (f.color ? `color:${f.color};` : '');
    if (s.fill) css += `background:${s.fill};border-color:${s.fill};`;
    for (const k in s.border) css += `border-${k}:${s.border[k]};`;
  }
  e.style.cssText = css;
  if (text) { const t = d.createElement('span'); t.textContent = text; t.style.textAlign = { 'flex-start': 'left', 'flex-end': 'right', center: 'center' }[al]; if (s?.indent) t.style[al === 'flex-end' ? 'marginRight' : 'marginLeft'] = s.indent * 9 + 'px'; e.append(t); }
  return e;
}
