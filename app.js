import * as pdfjs from './pdf.min.mjs';
pdfjs.GlobalWorkerOptions.workerSrc = './pdf.worker.min.mjs';

const $ = s => document.querySelector(s);
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const doc = $('#doc'), scroller = $('#scroll');
const store = { get(k) { try { return localStorage.getItem(k); } catch { return null; } }, set(k, v) { try { localStorage.setItem(k, v); } catch {} } };
let current = null, pdf = null, zoom = 1, turn = 0, urls = [], job = 0, observer = null, found = [], at = -1, lastQ = '';

const toast = (msg, ms = 4000) => { $('#toast').textContent = msg; clearTimeout(toast.t); if (ms) toast.t = setTimeout(() => $('#toast').textContent = '', ms); };
const blobURL = blob => { const u = URL.createObjectURL(blob); urls.push(u); return u; };

/* ---------- safe HTML: no scripts, no remote loads ---------- */
DOMPurify.addHook('afterSanitizeAttributes', n => {
  for (const a of ['src', 'srcset', 'poster', 'background', 'xlink:href']) {
    if (n.hasAttribute?.(a) && !/^(data:|blob:)/i.test(n.getAttribute(a))) n.removeAttribute(a);
  }
  if (n.tagName === 'A' && n.hasAttribute('href') && !n.getAttribute('href').startsWith('#')) { n.target = '_blank'; n.rel = 'noopener noreferrer'; }
});
const clean = html => DOMPurify.sanitize(html, { FORBID_TAGS: ['style', 'form', 'input', 'button', 'video', 'audio'], FORBID_ATTR: ['style'] });
function sheet(cls = '') { const s = el('article', 'sheet ' + cls); doc.append(s); return s; }
const note = (s, t) => s.append(el('p', 'note', t));

/* ---------- XML helpers ---------- */
const xml = s => new DOMParser().parseFromString(s, 'application/xml');
const tags = (node, name) => Array.from(node.getElementsByTagNameNS('*', name));
const part = async (zip, path) => { const f = zip.file(path); return f ? xml(await f.async('string')) : null; };
const resolve = (base, target) => {
  const out = target.startsWith('/') ? [] : base.split('/').slice(0, -1);
  for (const p of target.split('/')) { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); }
  return out.join('/');
};
async function rels(zip, path) {
  const i = path.lastIndexOf('/'), d = await part(zip, path.slice(0, i + 1) + '_rels/' + path.slice(i + 1) + '.rels'), map = {};
  if (d) for (const r of tags(d, 'Relationship')) map[r.getAttribute('Id')] = resolve(path, r.getAttribute('Target'));
  return map;
}
const rid = n => n.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || n.getAttribute('r:id');
const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', svg: 'image/svg+xml', bmp: 'image/bmp', avif: 'image/avif' };
const ext = n => (n.includes('.') ? n.split('.').pop() : '').toLowerCase();
async function zipImage(zip, path) {
  const f = zip.file(path), type = MIME[ext(path)];
  if (!f || !type) return null;
  const img = el('img'); img.src = blobURL(new Blob([await f.async('uint8array')], { type })); return img;
}

/* ---------- grids (xlsx, ods, csv) ---------- */
const MAXR = 3000, MAXC = 100;
const colName = i => { let s = ''; for (i++; i; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };
function grid(rows, cut) {
  doc.replaceChildren();
  const s = sheet('wide'), t = el('table'), width = rows.reduce((m, r) => Math.max(m, r ? r.length : 0), 0);
  if (cut) note(s, `Large sheet: showing the first ${MAXR} rows and ${MAXC} columns.`);
  if (!width) { note(s, 'This sheet is empty.'); return; }
  const head = t.insertRow(); head.append(el('th'));
  for (let c = 0; c < width; c++) head.append(el('th', '', colName(c)));
  for (let r = 0; r < rows.length; r++) {
    const tr = t.insertRow(); tr.append(el('th', '', r + 1));
    for (let c = 0; c < width; c++) tr.insertCell().textContent = rows[r]?.[c] ?? '';
  }
  s.append(t);
}
function tabs(names, show) {
  const box = $('#tabs'); box.replaceChildren();
  names.forEach((n, i) => { const b = el('button', '', n); b.onclick = async () => { [...box.children].forEach(x => x.classList.toggle('on', x === b)); resetFind(); await show(i); scroller.scrollTo(0, 0); }; box.append(b); });
  return box.children[0]?.onclick();
}

async function xlsx(zip) {
  const wb = await part(zip, 'xl/workbook.xml');
  if (!wb) throw new Error('No workbook inside this file.');
  const map = await rels(zip, 'xl/workbook.xml');
  const ss = await part(zip, 'xl/sharedStrings.xml');
  const text = n => tags(n, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
  const shared = ss ? tags(ss, 'si').map(text) : [];
  const st = await part(zip, 'xl/styles.xml'), custom = {};
  let xfs = [];
  if (st) {
    for (const f of tags(st, 'numFmt')) custom[f.getAttribute('numFmtId')] = f.getAttribute('formatCode');
    const cx = tags(st, 'cellXfs')[0]; if (cx) xfs = tags(cx, 'xf').map(x => +x.getAttribute('numFmtId'));
  }
  const epoch = tags(wb, 'workbookPr')[0]?.getAttribute('date1904') === '1' ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30);
  const show = (raw, style) => {
    const id = xfs[style] || 0, code = (custom[id] || '').replace(/"[^"]*"|\[[^\]]*\]|\\./g, ''), n = +raw;
    if (raw === '' || Number.isNaN(n)) return raw;
    if ((id >= 14 && id <= 22) || /[dy]|h.*m|m.*s/i.test(code)) {
      const iso = new Date(epoch + Math.round(n * 86400000)).toISOString();
      return n < 1 ? iso.slice(11, 16) : n % 1 ? iso.slice(0, 16).replace('T', ' ') : iso.slice(0, 10);
    }
    if (id === 9 || id === 10 || code.includes('%')) return +(n * 100).toFixed(2) + '%';
    return String(+n.toPrecision(12));
  };
  const sheets = tags(wb, 'sheet');
  await tabs(sheets.map(s => s.getAttribute('name')), async i => {
    const d = await part(zip, map[rid(sheets[i])]), rows = []; let cut = false, rn = -1;
    for (const row of d ? tags(d, 'row') : []) {
      rn = row.getAttribute('r') ? row.getAttribute('r') - 1 : rn + 1;
      if (rn >= MAXR) { cut = true; break; }
      const out = rows[rn] = []; let cn = -1;
      for (const c of tags(row, 'c')) {
        const ref = c.getAttribute('r');
        cn = ref ? [...ref.match(/^[A-Z]+/)[0]].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1 : cn + 1;
        if (cn >= MAXC) { cut = true; continue; }
        const t = c.getAttribute('t'), v = tags(c, 'v')[0]?.textContent ?? '';
        out[cn] = t === 's' ? shared[+v] : t === 'inlineStr' ? text(c) : t === 'b' ? (v === '1' ? 'TRUE' : 'FALSE') : t === 'str' || t === 'e' ? v : show(v, +c.getAttribute('s') || 0);
      }
    }
    grid(rows, cut);
  });
}

async function pptx(zip) {
  const pres = await part(zip, 'ppt/presentation.xml');
  if (!pres) throw new Error('No slides inside this file.');
  const map = await rels(zip, 'ppt/presentation.xml');
  const slides = tags(pres, 'sldId').map(n => map[rid(n)]);
  for (let i = 0; i < slides.length; i++) {
    const d = await part(zip, slides[i]); if (!d) continue;
    const s = sheet(); if (!i) note(s, 'Reading view: slide text, tables and pictures. Original slide layout and animations are not drawn.');
    s.append(el('small', '', `Slide ${i + 1} of ${slides.length}`));
    for (const p of tags(d, 'p')) { const t = tags(p, 't').map(x => x.textContent).join(''); if (t.trim()) s.append(el('p', '', t)); }
    const map2 = await rels(zip, slides[i]);
    for (const b of tags(d, 'blip')) {
      const id = b.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed');
      const img = id && map2[id] && await zipImage(zip, map2[id]); if (img) s.append(img);
    }
  }
}

async function odf(zip, kind) {
  const d = await part(zip, 'content.xml');
  if (!d) throw new Error('No content inside this file.');
  if (kind === 'ods') {
    const tables = tags(d, 'table');
    await tabs(tables.map((t, i) => t.getAttribute('table:name') || 'Sheet ' + (i + 1)), i => {
      const rows = []; let cut = false;
      for (const tr of tags(tables[i], 'table-row')) {
        const row = [];
        for (const c of Array.from(tr.children)) {
          let n = +c.getAttribute('table:number-columns-repeated') || 1;
          const v = tags(c, 'p').map(p => p.textContent).join('\n');
          if (row.length + n > MAXC) { if (v) cut = true; n = MAXC - row.length; }
          while (n-- > 0) row.push(v);
        }
        while (row.length && !row[row.length - 1]) row.pop();
        let n = +tr.getAttribute('table:number-rows-repeated') || 1;
        if (!row.length) n = Math.min(n, 50);
        while (n-- > 0 && rows.length < MAXR) rows.push(row);
        if (rows.length >= MAXR) { cut = true; break; }
      }
      while (rows.length && !rows[rows.length - 1].length) rows.pop();
      grid(rows, cut);
    });
    return;
  }
  const groups = kind === 'odp' ? tags(d, 'page') : [tags(d, 'text')[0] || d.documentElement];
  for (let i = 0; i < groups.length; i++) {
    const s = sheet(); if (!i) note(s, 'Reading view: text, tables and pictures. Original styling is simplified.');
    const walk = async (node, into) => {
      for (const c of node.childNodes) {
        if (c.nodeType === 3) { into.append(c.textContent); continue; }
        if (c.nodeType !== 1) continue;
        const n = c.localName;
        if (n === 'image') { const img = await zipImage(zip, c.getAttribute('xlink:href') || ''); if (img) into.append(img); continue; }
        if (n === 's') { into.append(' '.repeat(Math.min(+c.getAttribute('text:c') || 1, 80))); continue; }
        if (n === 'tab') { into.append('\t'); continue; }
        if (n === 'line-break') { into.append(el('br')); continue; }
        const tag = { h: 'h3', p: 'p', list: 'ul', 'list-item': 'li', table: 'table', 'table-row': 'tr', 'table-cell': 'td' }[n];
        const next = tag ? el(tag) : into; if (tag) into.append(next);
        await walk(c, next);
      }
    };
    await walk(groups[i], s);
  }
}

async function epub(zip) {
  const box = await part(zip, 'META-INF/container.xml');
  const opfPath = box && tags(box, 'rootfile')[0]?.getAttribute('full-path');
  const opf = opfPath && await part(zip, opfPath);
  if (!opf) throw new Error('This EPUB is missing its book index.');
  if (zip.file('META-INF/rights.xml')) throw new Error('This book is DRM protected. Open it in the store app it came from.');
  const items = {}; for (const i of tags(opf, 'item')) items[i.getAttribute('id')] = resolve(opfPath, decodeURIComponent(i.getAttribute('href')));
  for (const ref of tags(opf, 'itemref')) {
    const path = items[ref.getAttribute('idref')], f = path && zip.file(path); if (!f) continue;
    const page = new DOMParser().parseFromString(await f.async('string'), 'text/html');
    for (const im of page.querySelectorAll('img')) {
      const img = await zipImage(zip, resolve(path, decodeURIComponent(im.getAttribute('src') || '')));
      if (img) im.setAttribute('src', img.src); else im.remove();
    }
    sheet().innerHTML = clean(page.body.innerHTML);
  }
}

function archive(zip) {
  const s = sheet(); s.append(el('h3', '', 'Inside this ZIP'));
  const files = Object.values(zip.files).filter(f => !f.dir);
  note(s, `${files.length} file(s). Tap one to view it.`);
  for (const f of files.slice(0, 1000)) {
    const b = el('button', 'zrow', f.name);
    b.onclick = async () => { try { open(new File([await f.async('blob')], f.name.split('/').pop())); } catch { toast('Could not unpack that file. It may be password protected.'); } };
    s.append(b);
  }
}

/* ---------- text family ---------- */
function decode(buf) {
  const b = new Uint8Array(buf);
  if (b[0] === 0xff && b[1] === 0xfe) return new TextDecoder('utf-16le').decode(b);
  if (b[0] === 0xfe && b[1] === 0xff) return new TextDecoder('utf-16be').decode(b);
  try { return new TextDecoder('utf-8', { fatal: true }).decode(b); } catch { return new TextDecoder('windows-1252').decode(b); }
}
function csv(text, sep) {
  if (!sep) { const first = text.split('\n')[0]; sep = [',', ';', '\t', '|'].sort((a, b) => first.split(b).length - first.split(a).length)[0]; }
  const rows = []; let row = [], cell = '', quoted = false, cut = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else quoted = false; } else cell += c; }
    else if (c === '"' && !cell) quoted = true;
    else if (c === sep) { row.push(cell); cell = ''; }
    else if (c === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; if (rows.length >= MAXR) { cut = i < text.length - 1; break; } }
    else if (c !== '\r') cell += c;
  }
  if ((cell || row.length) && rows.length < MAXR) { row.push(cell); rows.push(row); }
  grid(rows.map(r => { if (r.length > MAXC) cut = true; return r.slice(0, MAXC); }), cut);
}
function plain(text) {
  const s = sheet(), MAX = 800000;
  if (text.length > MAX) note(s, 'Very large file: showing the first 800,000 characters.');
  s.append(el('pre', '', text.slice(0, MAX)));
}
function rtf(src) {
  const cp = new TextDecoder('windows-1252');
  let out = '', skip = 0, depth = 0;
  const re = /\\'([0-9a-fA-F]{2})|\\u(-?\d+) ?\??|\\([a-zA-Z]+)(-?\d+)? ?|\\([^a-zA-Z])|([{}])|[\r\n]+|([^\\{}\r\n]+)/g;
  for (const m of src.matchAll(re)) {
    const [, hex, uni, word, , sym, brace, text] = m;
    if (brace === '{') { depth++; continue; }
    if (brace === '}') { if (skip === depth) skip = 0; depth--; continue; }
    if (skip) continue;
    if (sym === '*' || /^(fonttbl|colortbl|stylesheet|info|pict|header|footer|object)$/.test(word || '')) skip = depth;
    else if (hex) out += cp.decode(new Uint8Array([parseInt(hex, 16)]));
    else if (uni) out += String.fromCharCode((+uni + 65536) % 65536);
    else if (word === 'par' || word === 'line' || word === 'row') out += '\n';
    else if (word === 'tab' || word === 'cell') out += '\t';
    else if (sym && '\\{}'.includes(sym)) out += sym;
    else if (text) out += text;
  }
  plain(out.trim());
}

/* ---------- PDF ---------- */
async function openPdf(data, my) {
  const task = pdfjs.getDocument({ data, standardFontDataUrl: './', isEvalSupported: false });
  task.onPassword = (give, reason) => {
    const p = prompt(reason === 2 ? 'Wrong password. Try again:' : 'This PDF is locked. Password:');
    if (p === null) task.destroy(); else give(p);
  };
  const loaded = await task.promise;
  if (my !== job) return loaded.destroy();
  pdf = loaded;
  const first = await pdf.getPage(1), v = first.getViewport({ scale: 1 });
  zoom = Math.min(1.5, (scroller.clientWidth - 28) / v.width);
  $('#pages').hidden = $('#rot').hidden = false; $('#total').textContent = '/ ' + pdf.numPages;
  layout(v);
  const saved = +store.get('page:' + current.name + ':' + current.size);
  if (saved > 1 && saved <= pdf.numPages) { goPage(saved); toast('Back to page ' + saved + ', where you stopped.'); }
}
let base = null;
function layout(v) {
  base = v || base; observer?.disconnect(); doc.replaceChildren(); $('#zoom').textContent = Math.round(zoom * 100) + '%';
  observer = new IntersectionObserver(es => es.forEach(e => e.isIntersecting ? render(e.target) : unrender(e.target)), { root: scroller, rootMargin: '900px' });
  const turned = turn % 180 !== 0;
  for (let n = 1; n <= pdf.numPages; n++) {
    const d = el('div', 'pdfpage'); d.dataset.n = n;
    d.style.width = (turned ? base.height : base.width) * zoom + 'px';
    d.style.height = (turned ? base.width : base.height) * zoom + 'px';
    doc.append(d); observer.observe(d);
  }
  mark();
}
function render(d) {
  return d.ready ||= (async () => {
    const token = d.token = {};
    const page = await pdf.getPage(+d.dataset.n);
    const vp = page.getViewport({ scale: zoom, rotation: (page.rotate + turn) % 360 });
    if (d.token !== token) return;
    d.style.width = vp.width + 'px'; d.style.height = vp.height + 'px';
    // at least 2x for crisp text, up to 3x on phones; capped at 16.7 megapixels (the iOS canvas limit)
    const ratio = Math.min(Math.max(devicePixelRatio || 1, 2), 3, Math.sqrt(16.7e6 / (vp.width * vp.height)));
    const c = el('canvas'); c.width = Math.floor(vp.width * ratio); c.height = Math.floor(vp.height * ratio);
    await page.render({ canvasContext: c.getContext('2d', { alpha: false }), viewport: vp, transform: [c.width / vp.width, 0, 0, c.height / vp.height, 0, 0] }).promise;
    const layer = el('div', 'textLayer'); layer.style.setProperty('--scale-factor', zoom);
    await new pdfjs.TextLayer({ textContentSource: await page.getTextContent(), container: layer, viewport: vp }).render();
    if (d.token !== token) return;
    d.replaceChildren(c, layer); layer.style.width = vp.width + 'px'; layer.style.height = vp.height + 'px';
  })().catch(e => { if (pdf) console.warn(e); });
}
function unrender(d) { d.token = null; d.ready = null; d.replaceChildren(); }
const pageNow = () => {
  const y = scroller.getBoundingClientRect().top + scroller.clientHeight * .35, list = doc.children;
  let lo = 0, hi = list.length - 1;
  while (lo < hi) { const m = (lo + hi + 1) >> 1; if (list[m].getBoundingClientRect().top <= y) lo = m; else hi = m - 1; }
  return lo + 1;
};
function goPage(n) {
  const d = doc.children[Math.max(1, Math.min(pdf.numPages, n || 1)) - 1];
  scroller.scrollTop += d.getBoundingClientRect().top - scroller.getBoundingClientRect().top - 8; mark();
}
function mark() {
  const max = scroller.scrollHeight - scroller.clientHeight;
  $('#filament i').style.width = (max > 0 ? scroller.scrollTop / max * 100 : 100) + '%';
  if (pdf && doc.children.length) {
    const n = pageNow(); if (document.activeElement !== $('#page')) $('#page').value = n;
    store.set('page:' + current.name + ':' + current.size, n);
  }
}
async function printAll() {
  if (!pdf) return window.print();
  if (pdf.numPages > 60) return toast('Printing here is limited to 60 pages. Use "Save copy" and print from your PDF app.', 7000);
  toast('Preparing pages…', 0); observer.disconnect();
  for (const d of doc.children) await render(d);
  toast(''); window.print();
  for (const d of doc.children) observer.observe(d);
}

/* ---------- find ---------- */
function resetFind() { found = []; at = -1; lastQ = ''; $('#hits').textContent = ''; window.CSS?.highlights?.delete('hit'); }
function ranges(root, q) {
  const out = [], w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  for (let n; (n = w.nextNode());) {
    const t = n.data.toLowerCase();
    for (let i = t.indexOf(q); i >= 0 && out.length < 2000; i = t.indexOf(q, i + q.length)) { const r = new Range(); r.setStart(n, i); r.setEnd(n, i + q.length); out.push(r); }
  }
  return out;
}
const paint = list => { if (window.CSS?.highlights) CSS.highlights.set('hit', new Highlight(...list)); };
async function find(q) {
  q = q.trim().toLowerCase(); if (!q) return resetFind();
  if (q !== lastQ) {
    resetFind(); lastQ = q; const my = job;
    if (pdf) {
      $('#hits').textContent = '…';
      for (let n = 1; n <= pdf.numPages; n++) {
        const items = (await (await pdf.getPage(n)).getTextContent()).items;
        if (my !== job || q !== lastQ) return;
        if (items.map(i => i.str + (i.hasEOL ? ' ' : '')).join('').toLowerCase().includes(q)) found.push(n);
      }
    } else found = ranges(doc, q);
  }
  if (!found.length) { $('#hits').textContent = 'none'; return; }
  at = (at + 1) % found.length;
  $('#hits').textContent = `${at + 1}/${found.length}${pdf ? ' pages' : ''}`;
  if (pdf) {
    goPage(found[at]); const d = doc.children[found[at] - 1]; await render(d);
    const r = ranges(d, q); paint(r); r[0]?.startContainer.parentElement.scrollIntoView({ block: 'center' });
  } else { paint(found); found[at].startContainer.parentElement.scrollIntoView({ block: 'center' }); }
}

/* ---------- open ---------- */
const PLAIN = 'txt md log json xml yaml yml ini cfg conf js mjs ts css py java c h cpp cs php rb go rs sh bat ps1 sql srt vtt ics vcf eml toml env'.split(' ');
function reset() {
  job++; observer?.disconnect(); pdf?.destroy(); pdf = null; urls.forEach(URL.revokeObjectURL); urls = [];
  doc.replaceChildren(); $('#tabs').replaceChildren(); zoom = 1; turn = 0; doc.style.setProperty('--z', 1);
  $('#zoom').textContent = '100%'; $('#pages').hidden = $('#rot').hidden = true; resetFind(); $('#q').value = '';
}
async function open(file) {
  if (!file) return;
  if (file.size > 250 * 1048576) return toast('That file is over 250 MB, too heavy for a browser.');
  reset(); const my = job; current = file;
  $('#landing').hidden = true; $('#viewer').hidden = false; $('#name').textContent = file.name; document.title = file.name + ' · Pixel Lantern';
  scroller.scrollTo(0, 0); toast('Lighting…', 0);
  try {
    let kind = ext(file.name);
    const buf = await file.arrayBuffer(); if (my !== job) return;
    const head = String.fromCharCode(...new Uint8Array(buf.slice(0, 5)));
    if (head === '%PDF-' || file.type === 'application/pdf') kind = 'pdf';
    if (kind === 'pdf') await openPdf(new Uint8Array(buf), my);
    else if (MIME[kind]) { const img = el('img', 'pic'); img.src = blobURL(new Blob([buf], { type: MIME[kind] })); img.alt = file.name; await img.decode(); doc.append(img); }
    else if (['doc', 'xls', 'ppt'].includes(kind)) throw new Error(`Old .${kind} format is not supported. Save it as .${kind}x and open it again.`);
    else if (['docx', 'dotx', 'xlsx', 'xlsm', 'pptx', 'ppsx', 'odt', 'ods', 'odp', 'epub', 'zip'].includes(kind)) {
      if (kind !== 'zip' && head.charCodeAt(0) === 0xd0) throw new Error('This Office file is password locked. Open it in Office and remove the password.');
      const zip = await JSZip.loadAsync(buf); if (my !== job) return;
      if (kind === 'docx' || kind === 'dotx') { const r = await mammoth.convertToHtml({ arrayBuffer: buf }); if (my !== job) return; const s = sheet(); note(s, 'Reading view: page breaks and exact Word layout are not reproduced.'); s.insertAdjacentHTML('beforeend', clean(r.value)); }
      else if (kind.startsWith('xls')) await xlsx(zip);
      else if (kind.startsWith('pp')) await pptx(zip);
      else if (kind.startsWith('od')) await odf(zip, kind);
      else if (kind === 'epub') await epub(zip);
      else archive(zip);
    }
    else if (kind === 'csv' || kind === 'tsv') csv(decode(buf), kind === 'tsv' ? '\t' : '');
    else if (kind === 'rtf') rtf(decode(buf));
    else if (kind === 'html' || kind === 'htm') { const s = sheet(); note(s, 'Safe view: scripts, styles and remote pictures are switched off.'); s.insertAdjacentHTML('beforeend', clean(decode(buf))); }
    else if (PLAIN.includes(kind) || !new Uint8Array(buf.slice(0, 4000)).includes(0)) plain(decode(buf));
    else throw new Error('This file type cannot be viewed yet.');
    if (my === job) { if ($('#toast').textContent === 'Lighting…') toast(''); mark(); }
  } catch (e) {
    if (my !== job) return;
    console.warn(e); doc.replaceChildren(); $('#tabs').replaceChildren(); toast('');
    const s = sheet(); s.append(el('h3', '', 'The lantern could not read this one.'));
    s.append(el('p', '', /password/i.test(e.name + e.message) ? e.message || 'Password needed.' : /zip|central directory|Invalid PDF|decod|encod/i.test(e.name + e.message) ? 'The file looks damaged or is not really a .' + ext(file.name) + ' file.' : e.message));
  }
}

/* ---------- controls ---------- */
function setZoom(z) {
  const n = pdf ? pageNow() : 0;
  zoom = Math.max(.25, Math.min(4, z)); $('#zoom').textContent = Math.round(zoom * 100) + '%';
  if (pdf) { layout(); goPage(n); } else doc.style.setProperty('--z', zoom);
}
const LIGHTS = ['day', 'night', 'lantern'];
function light(mode) { requestAnimationFrame(() => $('#lamp').style.setProperty('--top', scroller.offsetTop + 'px')); document.body.dataset.light = mode; $('#light').textContent = mode[0].toUpperCase() + mode.slice(1); store.set('light', mode); }
light(LIGHTS.includes(store.get('light')) ? store.get('light') : 'day');
const actions = {
  prev: () => goPage(pageNow() - 1), next: () => goPage(pageNow() + 1),
  in: () => setZoom(zoom * 1.2), out: () => setZoom(zoom / 1.2),
  fit: () => setZoom(pdf ? (scroller.clientWidth - 28) / (turn % 180 ? base.height : base.width) : 1),
  rot: () => { const n = pageNow(); turn = (turn + 90) % 360; layout(); goPage(n); },
  light: () => light(LIGHTS[(LIGHTS.indexOf(document.body.dataset.light) + 1) % 3]),
  print: printAll,
  save: () => { const a = el('a'); a.href = blobURL(current); a.download = current.name; a.click(); }
};
$('#bar').addEventListener('click', e => { const a = e.target.dataset.a; if (a) actions[a](); });
$('#page').onchange = e => pdf && goPage(+e.target.value);
$('#find').onsubmit = e => { e.preventDefault(); find($('#q').value); };
scroller.addEventListener('scroll', () => requestAnimationFrame(mark), { passive: true });
$('#viewer').addEventListener('pointermove', e => { const r = $('#viewer').getBoundingClientRect(); $('#lamp').style.setProperty('--x', e.clientX - r.left + 'px'); $('#lamp').style.setProperty('--top', scroller.offsetTop + 'px'); $('#lamp').style.setProperty('--y', e.clientY - r.top - scroller.offsetTop + 'px'); });
$('#file').onchange = e => { open(e.target.files[0]); e.target.value = ''; };
$('#pick').onclick = () => $('#file').click();
$('.open').onkeydown = e => { if (e.key === 'Enter') $('#file').click(); };
$('#home').onclick = () => { reset(); current = null; $('#viewer').hidden = true; $('#landing').hidden = false; $('#name').textContent = ''; document.title = 'Pixel Lantern: free document viewer'; toast(''); };
addEventListener('dragover', e => { e.preventDefault(); document.body.classList.add('drag'); });
addEventListener('dragleave', e => { if (!e.relatedTarget) document.body.classList.remove('drag'); });
addEventListener('drop', e => { e.preventDefault(); document.body.classList.remove('drag'); open(e.dataTransfer.files[0]); });
addEventListener('keydown', e => {
  if (!current || !(e.ctrlKey || e.metaKey)) return;
  const k = { f: () => $('#q').focus(), p: printAll, '=': actions.in, '+': actions.in, '-': actions.out, '0': actions.fit }[e.key];
  if (k) { e.preventDefault(); k(); }
});

/* ---------- pinch / ctrl+wheel zoom: redraws the page so it stays sharp ---------- */
let pinch = null, wheelTimer, wheelScale = 1;
const gap = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
const preview = k => { doc.style.transformOrigin = `${scroller.scrollLeft + scroller.clientWidth / 2}px ${scroller.scrollTop + scroller.clientHeight / 2}px`; doc.style.transform = `scale(${k})`; };
function commit(k) { doc.style.transform = ''; if (current && Math.abs(k - 1) > .03) setZoom(zoom * k); }
scroller.addEventListener('touchstart', e => { if (e.touches.length === 2) pinch = { d: gap(e.touches), k: 1 }; }, { passive: true });
scroller.addEventListener('touchmove', e => { if (!pinch || e.touches.length !== 2) return; e.preventDefault(); pinch.k = Math.max(.25 / zoom, Math.min(4 / zoom, gap(e.touches) / pinch.d)); preview(pinch.k); }, { passive: false });
for (const end of ['touchend', 'touchcancel']) scroller.addEventListener(end, e => { if (pinch && e.touches.length < 2) { const k = pinch.k; pinch = null; commit(k); } });
scroller.addEventListener('wheel', e => {
  if (!e.ctrlKey) return;
  e.preventDefault();
  wheelScale = Math.max(.25 / zoom, Math.min(4 / zoom, wheelScale * Math.exp(-e.deltaY / 300))); preview(wheelScale);
  clearTimeout(wheelTimer); wheelTimer = setTimeout(() => { const k = wheelScale; wheelScale = 1; commit(k); }, 180);
}, { passive: false });
let width = innerWidth, density = devicePixelRatio, resizeTimer;
addEventListener('resize', () => { clearTimeout(resizeTimer); resizeTimer = setTimeout(() => {
  if (!pdf || (innerWidth === width && devicePixelRatio === density)) return;
  const turnedPhone = devicePixelRatio === density; width = innerWidth; density = devicePixelRatio;
  if (turnedPhone && matchMedia('(pointer: coarse)').matches) actions.fit(); else if (!turnedPhone) { const n = pageNow(); layout(); goPage(n); }
}, 200); });

/* ---------- lantern drum + rising embers ---------- */
['PDF', 'DOC', 'XLS', 'PPT', 'ODT', 'EPUB', 'CSV', 'TXT', 'IMG', 'ZIP'].forEach((t, i) => { const d = el('div', 'leaf', t); d.style.transform = `rotateY(${i * 36}deg) translateZ(98px)`; $('#drum').append(d); });
const sky = $('#sky'), g = sky.getContext('2d'), still = matchMedia('(prefers-reduced-motion: reduce)').matches;
const size = () => { sky.width = innerWidth; sky.height = innerHeight; };
size(); addEventListener('resize', size);
const embers = Array.from({ length: 90 }, () => ({ x: Math.random(), y: Math.random(), s: 2 + Math.random() * 4, v: .0003 + Math.random() * .0012, p: Math.random() * 6 }));
function draw(t) {
  if (!document.hidden && !$('#landing').hidden) {
    g.clearRect(0, 0, sky.width, sky.height);
    for (const e of embers) {
      e.y -= e.v; if (e.y < -.02) { e.y = 1.02; e.x = Math.random(); }
      const x = e.x * sky.width + Math.sin(t / 1100 + e.p) * 16, y = e.y * sky.height;
      g.globalAlpha = .25 + .5 * Math.abs(Math.sin(t / 700 + e.p)); g.fillStyle = e.p > 4 ? '#46e6d0' : e.p > 2 ? '#ffb347' : '#fff';
      g.save(); g.translate(x, y); g.rotate(.785); g.fillRect(-e.s / 2, -e.s / 2, e.s, e.s); g.restore();
    }
  } else g.clearRect(0, 0, sky.width, sky.height);
  if (!still) requestAnimationFrame(draw);
}
requestAnimationFrame(draw);

/* ---------- install, offline, open-with, share-to ---------- */
let prompter;
addEventListener('beforeinstallprompt', e => { e.preventDefault(); prompter = e; $('#install').hidden = false; });
$('#install').onclick = async () => { await prompter?.prompt(); $('#install').hidden = true; };
if ('serviceWorker' in navigator) navigator.serviceWorker.register('./sw.js').catch(() => {});
window.launchQueue?.setConsumer(async p => { if (p.files.length) open(await p.files[0].getFile()); });
if (new URLSearchParams(location.search).has('shared')) {
  history.replaceState(null, '', './');
  caches.open('lantern-share').then(async c => {
    const r = await c.match('./shared-file'); if (!r) return;
    await c.delete('./shared-file');
    open(new File([await r.blob()], decodeURIComponent(r.headers.get('x-name') || 'shared')));
  });
}
