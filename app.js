'use strict';
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const today = t => new Date(t).toLocaleDateString('en-GB', {day:'numeric', month:'short', year:'numeric'});
function toast(m){ const t=$('#toast'); t.textContent=m; t.style.display='block'; clearTimeout(t._t); t._t=setTimeout(()=>t.style.display='none',3200); }
const pref = (k, v) => { try { if (v === undefined) return localStorage.getItem(k); localStorage.setItem(k, v); } catch { return null; } };

/* ---------- storage (this browser only) ---------- */
let db = null; const mem = {docs:new Map(), files:new Map()};
const openDB = () => new Promise(res => {
  try {
    const r = indexedDB.open('marginalia', 1);
    r.onupgradeneeded = () => { r.result.createObjectStore('docs'); r.result.createObjectStore('files'); };
    r.onsuccess = () => res(r.result); r.onerror = () => res(null);
  } catch { res(null); }
});
function idb(store, mode, fn){
  return new Promise((res, rej) => { const tx = db.transaction(store, mode); const q = fn(tx.objectStore(store));
    tx.oncomplete = () => res(q && q.result); tx.onerror = tx.onabort = () => rej(tx.error); });
}
async function put(store, key, val){
  mem[store].set(key, val);
  if (db) try { await idb(store, 'readwrite', s => s.put(val, key)); } catch { toast('Could not save. Browser storage may be full.'); }
}
const getFile = async id => mem.files.get(id) || (db && await idb('files', 'readonly', s => s.get(id)));
async function removeDoc(id){ for (const s of ['docs','files']) { mem[s].delete(id); if (db) await idb(s, 'readwrite', o => o.delete(id)); } }
const save = d => put('docs', d.id, d);
const docs = () => [...mem.docs.values()].sort((a,b) => b.opened - a.opened);

/* ---------- state ---------- */
const S = { view:'library', doc:null, at:0, grid:false, query:'', filter:'All', index:null, back:[], fwd:[], theme: pref('theme') || 'light', size: +pref('size') || 18 };
const D = () => mem.docs.get(S.doc);

/* ---------- import: everything becomes clean HTML, stored once ---------- */
const HEADS = 'H1,H2,H3,H4,H5,H6'.split(',');
function protectMath(src){
  const math = [];
  const text = src.replace(/\$\$([\s\S]+?)\$\$|\\\[([\s\S]+?)\\\]|\\\(([\s\S]+?)\\\)|(?<![\\$\w])\$(?![\s\d])([^$\n]+?)(?<!\s)\$(?!\d)/g,
    (m, a, b, c, d) => { math.push({tex: a ?? b ?? c ?? d, block: a !== undefined || b !== undefined}); return `@@M${math.length-1}@@`; });
  return {text, math};
}
const tex = (t, block) => window.katex ? katex.renderToString(t, {displayMode:block, output:'mathml', throwOnError:false}) : esc(t);

/* Word equations (OMML) to MathML, which mammoth would otherwise drop */
function omml(n){
  const kids = e => [...e.children].map(omml).join('');
  const part = name => { const e = [...n.children].find(c => c.localName === name); return `<mrow>${e ? kids(e) : ''}</mrow>`; };
  const chr = (name, def) => { const e = n.getElementsByTagName('m:'+name)[0]; return e ? e.getAttribute('m:val') ?? '' : def; };
  switch (n.localName) {
    case 'r': return ([...n.getElementsByTagName('m:t')].map(t => t.textContent).join('').match(/\d+(\.\d+)?|\s+|./gu) || [])
      .map(c => /^\d/.test(c) ? `<mn>${c}</mn>` : /\p{L}/u.test(c) ? `<mi>${esc(c)}</mi>` : /\s/.test(c) ? '<mspace width="0.3em"></mspace>' : `<mo>${esc(c)}</mo>`).join('');
    case 'f': return `<mfrac>${part('num')}${part('den')}</mfrac>`;
    case 'sSub': return `<msub>${part('e')}${part('sub')}</msub>`;
    case 'sSup': return `<msup>${part('e')}${part('sup')}</msup>`;
    case 'sSubSup': return `<msubsup>${part('e')}${part('sub')}${part('sup')}</msubsup>`;
    case 'nary': return `<mrow><munderover><mo>${esc(chr('chr','∫'))}</mo>${part('sub')}${part('sup')}</munderover>${part('e')}</mrow>`;
    case 'd': return `<mrow><mo>${esc(chr('begChr','('))}</mo>${[...n.children].filter(c => c.localName==='e').map(e => `<mrow>${kids(e)}</mrow>`).join('<mo>,</mo>')}<mo>${esc(chr('endChr',')'))}</mo></mrow>`;
    case 'rad': { const deg = [...n.children].find(c => c.localName==='deg'); return deg && deg.textContent ? `<mroot>${part('e')}${part('deg')}</mroot>` : `<msqrt>${part('e')}</msqrt>`; }
    case 'bar': return `<mover>${part('e')}<mo>‾</mo></mover>`;
    case 'acc': return `<mover>${part('e')}<mo>${esc(chr('chr','^'))}</mo></mover>`;
    case 'func': return `<mrow>${part('fName')}${part('e')}</mrow>`;
    case 'limLow': return `<munder>${part('e')}${part('lim')}</munder>`;
    case 'eqArr': return `<mtable>${[...n.children].filter(c => c.localName==='e').map(e => `<mtr><mtd>${kids(e)}</mtd></mtr>`).join('')}</mtable>`;
    case 'm': return `<mtable>${[...n.children].filter(c => c.localName==='mr').map(r => `<mtr>${[...r.children].map(e => `<mtd>${kids(e)}</mtd>`).join('')}</mtr>`).join('')}</mtable>`;
    default: return /Pr$/.test(n.localName) ? '' : kids(n);
  }
}
async function fromDocx(buf){
  const zip = await JSZip.loadAsync(buf), path = 'word/document.xml', math = [];
  const xml = new DOMParser().parseFromString(await zip.file(path).async('string'), 'application/xml');
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const swap = (node, block) => {
    const eqs = node.localName === 'oMathPara' ? [...node.getElementsByTagName('m:oMath')] : [node];
    math.push(eqs.map(q => `<math display="${block?'block':'inline'}"><mrow>${omml(q)}</mrow></math>`).join(''));
    const r = xml.createElementNS(W, 'w:r'), t = xml.createElementNS(W, 'w:t'); t.textContent = `@@M${math.length-1}@@`; r.appendChild(t); node.replaceWith(r);
  };
  [...xml.getElementsByTagName('m:oMathPara')].forEach(n => swap(n, true));
  [...xml.getElementsByTagName('m:oMath')].forEach(n => swap(n, false));
  zip.file(path, new XMLSerializer().serializeToString(xml));
  const out = await mammoth.convertToHtml({arrayBuffer: await zip.generateAsync({type:'arraybuffer'})});
  return out.value.replace(/@@M(\d+)@@/g, (m, i) => math[+i]);
}
function clean(html){
  return DOMPurify.sanitize(html, {FORBID_TAGS:['style','form','input','button','textarea','select','iframe'], FORBID_ATTR:['style'], ADD_TAGS:['semantics','annotation']});
}
function prepare(html){
  const box = document.createElement('div'); box.innerHTML = clean(html);
  if (window.renderMathInElement) renderMathInElement(box, {output:'mathml', throwOnError:false, delimiters:[{left:'$$',right:'$$',display:true},{left:'\\[',right:'\\]',display:true},{left:'\\(',right:'\\)',display:false}]});
  box.querySelectorAll('.katex-display math').forEach(m => m.setAttribute('display','block'));
  let w; while ((w = box.querySelector(':scope > div:not(.scroll), :scope > section, :scope > article, :scope > main, :scope > header'))) w.replaceWith(...w.childNodes);
  [...box.childNodes].forEach(n => { if (n.nodeType === 3 && n.textContent.trim()) { const p = document.createElement('p'); n.replaceWith(p); p.append(n); } else if (n.nodeType !== 1) n.remove(); });
  box.querySelectorAll('table').forEach(t => { const d = document.createElement('div'); d.className = 'scroll'; t.replaceWith(d); d.append(t); });
  box.querySelectorAll('a[href^="http"]').forEach(a => { a.target = '_blank'; a.rel = 'noopener'; });
  [...box.children].forEach((e,i) => e.setAttribute('data-b', i));
  return box;
}
const KINDS = ['Headings','Equations','Figures','Tables','Definitions','Assumptions','Propositions','Theorems','References'];
function analyse(box){
  const ix = Object.fromEntries(KINDS.map(k => [k, []])), blocks = []; let refs = false;
  const rules = {Definitions:/^(definition|definisi)\b/i, Assumptions:/^(assumption|asumsi)\b/i, Propositions:/^(proposition|proposisi)\b/i, Theorems:/^(theorem|teorema)\b/i};
  [...box.children].forEach((el, b) => {
    const copy = el.cloneNode(true); copy.querySelectorAll('annotation').forEach(a => a.remove());
    const t = copy.textContent.replace(/\s+/g,' ').trim(), head = HEADS.includes(el.tagName), e = {t: t.slice(0,160), b};
    blocks.push({k: head ? 'h' : 'p', t});
    if (head) { ix.Headings.push(e); refs = /^(references|bibliography|daftar pustaka)$/i.test(t); return; }
    el.querySelectorAll('math[display=block]').length || (el.matches('math[display=block]')) ? ix.Equations.push({t: el.querySelector('annotation')?.textContent || t.slice(0,160), b}) : 0;
    if (el.querySelector('img') || el.matches('img,figure') || /^(figure|gambar)\s+\d/i.test(t)) ix.Figures.push({t: t.slice(0,160) || el.querySelector('img')?.alt || 'Figure', b});
    if (el.querySelector('table')) ix.Tables.push({t: t.slice(0,120), b});
    for (const k in rules) if (rules[k].test(t)) ix[k].push(e);
    if (refs && t) (el.matches('ul,ol') ? [...el.children].map(li => li.textContent) : [t]).forEach(x => ix.References.push({t: x.slice(0,160), b}));
  });
  return {blocks, index: ix};
}
async function addDoc(html, name, meta = {}){
  const box = prepare(html), {blocks, index} = analyse(box);
  if (!blocks.some(b => b.t) && !box.querySelector('img')) return toast('That file has no readable content.');
  const d = { id:uid(), title: meta.title || index.Headings[0]?.t || name.replace(/\.\w+$/,''), author: meta.author || '', year: meta.year || '', field: meta.field || '',
    html: box.innerHTML, blocks, index, last:0, opened:Date.now(), ann:[], marks:[] };
  await save(d); navigator.storage?.persist?.().catch(() => {});
  $('#toast').style.display = 'none'; S.doc = d.id; S.view = 'overview'; S.index = null; render();
}
async function importFile(f){
  if (!window.DOMPurify) return toast('The app did not load fully. Reload and try again.');
  const ext = f.name.split('.').pop().toLowerCase(); toast('Reading the document…');
  if (ext === 'docx') return addDoc(await fromDocx(await f.arrayBuffer()), f.name);
  const text = await f.text();
  if (ext === 'html' || ext === 'htm') { const doc = new DOMParser().parseFromString(text, 'text/html');
    doc.querySelectorAll('script[type^="math/tex"]').forEach(s => s.replaceWith(/display/.test(s.type) ? `\\[${s.textContent}\\]` : `\\(${s.textContent}\\)`));
    return addDoc(doc.body.innerHTML, f.name, {title: doc.title.trim()}); }
  if (ext === 'md' || ext === 'markdown') return addDoc(fromMarkdown(text), f.name);
  if (ext === 'txt') return addDoc(text.split(/\n\s*\n/).map(p => `<p>${esc(p)}</p>`).join(''), f.name);
  toast('Use an HTML, Word (.docx), Markdown or text file.');
}
function fromMarkdown(src){ const {text, math} = protectMath(src); return marked.parse(text).replace(/@@M(\d+)@@/g, (m,i) => tex(math[+i].tex, math[+i].block)); }
function sample(){
  if (!window.marked || !window.DOMPurify) return toast('The sample could not load. Reload and try again.');
  addDoc(fromMarkdown(String.raw`# Rail Freight and Regional Spillovers

*A fictional sample document. All content is invented.*

## Abstract

This sample describes a multiregional general equilibrium model in which rail investment lowers the transport margin and shifts output between regions.

## 1 Introduction

Lower transport costs change delivered prices, trade flows and real wages. The size of each effect depends on the labour market closure.

## 2 Model specification

**Definition 2.1** The transport margin is the resource cost of moving one unit of a good between two regions. The delivered price of good $i$ from region $r$ to region $s$ is

$$p^{d}_{irs} = p_{ir}\left(1 + \tau_{irs}\right), \qquad \tau_{irs} = \sum_{m} \theta_{m} c_{mrs}$$

**Assumption 2.1** Aggregate labour supply is fixed nationally, while workers move between regions in response to real wages:

$$\frac{L_r}{L_s} = \left(\frac{\omega_r}{\omega_s}\right)^{\eta}$$

**Proposition 2.1** A fall in the margin raises trade between the connected regions.

## 3 Calibration

Table 3.1 Illustrative elasticities

| Parameter | Value | Note |
|---|---|---|
| Trade elasticity | 2.0 | placeholder |
| Migration elasticity | 0.8 | placeholder |

## References

- Author, A. (2019). An invented study of trade costs. Sample Journal.
- Writer, B. (2021). An invented study of labour mobility. Sample Press.
`), 'sample.md', {author:'Fictional sample', year:'2026', field:'Regional Economics'});
}
/* documents imported from PDF by the first version keep their text and notes */
async function upgrade(d){
  const box = prepare(d.pages.map(ps => ps.map(b => b.k==='h' ? `<h3>${esc(b.t)}</h3>` : `<p>${esc(b.t)}</p>`).join('')).join('') || '<p>(No text)</p>');
  const first = []; let n = 0; d.pages.forEach(ps => { first.push(Math.min(n, Math.max(0, box.children.length-1))); n += ps.length; });
  const full = box.textContent;
  for (const a of d.ann) { a.b = first[a.page-1] || 0;
    if (a.type === 'quote') { const i = full.indexOf(a.text); if (i >= 0) Object.assign(a, {type:'highlight', s:i, e:i+a.text.length, color:'yellow'}); } }
  Object.assign(d, analyse(box), {html: box.innerHTML, last: first[d.last-1] || 0, marks: d.marks.map(p => first[p-1] || 0)});
  delete d.pages; await save(d);
}

/* ---------- navigation ---------- */
function go(at, id = S.doc, remember = true){
  const d = mem.docs.get(id); if (!d) return;
  if (remember && S.view === 'reader' && S.doc) { S.back.push([S.doc, S.at]); S.fwd = []; }
  S.doc = id; S.at = Math.min(d.blocks.length-1, Math.max(0, at)); S.view = 'reader';
  d.last = S.at; d.opened = Date.now(); save(d); render(true);
}
function hop(from, to){ const x = from.pop(); if (!x) return; if (!mem.docs.has(x[0])) return hop(from, to);
  to.push([S.doc, S.at]); S.doc = x[0]; go(x[1], x[0], false); }

/* ---------- views ---------- */
const btn = (act, label, extra = '', on = false) => `<button data-act="${act}" ${extra} class="${on?'on':''}">${label}</button>`;
const pct = d => d.blocks.length > 1 ? Math.round(d.last / (d.blocks.length-1) * 100) : 0;
const sectionOf = (d, b) => [...d.index.Headings].reverse().find(h => h.b <= b)?.t || 'Start';
function card(d){
  return `<button class="item" data-act="open" data-id="${d.id}"><b>${esc(d.title)}</b><span class="mut">${esc([d.author,d.year,d.field].filter(Boolean).join(' · '))}<br>${pct(d)}% · ${d.ann.length} annotations · ${today(d.opened)}</span><div class="bar"><i style="width:${pct(d)}%"></i></div></button>`;
}
function library(){
  const all = docs();
  return `<h1>Library</h1><div class="row">${btn('import','Import document','style="flex:1"',true)}${all.length ? btn('grid', S.grid?'List':'Grid') : ''}</div>
  ${!db ? '<p class="mut">This browser is blocking storage, so documents will be lost when you close the page.</p>' : ''}
  ${all.length ? `<h2>Continue reading</h2>${card(all[0]).replace('data-act="open"','data-act="resume"')}<h2>All documents (${all.length})</h2><div class="${S.grid?'grid':''}">${all.map(card).join('')}</div>`
    : `<p class="serif" style="font-size:18px">Your library is empty. Import a thesis or article (HTML, Word, Markdown or text), or try a short sample.</p>${btn('sample','Load sample document')}`}
  <h2>Backup</h2><div class="row">${all.length ? btn('backup','Save backup') : ''}${btn('restoreBtn','Restore backup')}</div>
  <p class="mut" style="margin-top:20px">Files and notes stay in this browser on this device. They do not sync, and clearing website data removes them.</p>`;
}
function overview(){
  const d = D(); const heads = d.index.Headings;
  return `${btn('view','‹ Library','data-v="library"')}<h1>${esc(d.title)}</h1><p class="mut">${esc([d.author,d.year,d.field].filter(Boolean).join(' · ') || 'No details yet')} · ${pct(d)}% read · ${d.ann.length} annotations</p>
  <div class="row">${btn('resume','Continue reading',`data-id="${d.id}" style="flex:1"`,true)}${btn('edit','Edit details')}${btn('del','Delete')}</div>
  <h2>Indexes (detected automatically)</h2><div class="grid">${KINDS.map(k => btn('index', `${k} · ${d.index[k].length}`, `data-k="${k}" ${d.index[k].length?'':'disabled'}`, S.index===k)).join('')}</div>
  ${S.index ? `<h2>${S.index}</h2>${list(d, d.index[S.index])}` : ''}
  <h2>Contents</h2>${heads.length ? list(d, heads) : '<p class="mut">No headings detected.</p>'}
  ${d.marks.length ? `<h2>Bookmarks</h2>${list(d, d.marks.map(b => ({t:d.blocks[b]?.t.slice(0,100) || 'Bookmark', b})))}` : ''}`;
}
const list = (d, a) => a.map(e => `<button class="item" data-act="jump" data-p="${e.b}"><b>${esc(e.t)}</b><span class="mut">${esc(sectionOf(d, e.b))}</span></button>`).join('');
function snippet(t, q){ const i = t.toLowerCase().indexOf(q.toLowerCase()); const a = Math.max(0, i-60);
  return esc((a?'…':'') + t.slice(a, i)) + '<mark>' + esc(t.slice(i, i+q.length)) + '</mark>' + esc(t.slice(i+q.length, i+q.length+80)); }
function results(){
  const q = S.query.trim().toLowerCase(); if (q.length < 2) return '<p class="mut">Type at least two characters.</p>';
  const hits = [];
  for (const d of docs()) {
    for (const a of d.ann) { const t = [mainNote(a), ...follows(a).flatMap(f => [f.text, f.source]), quoted(a)].filter(Boolean).join(' — '); if (t.toLowerCase().includes(q)) hits.push([d, a.b, 'My annotation', t]); }
    d.blocks.forEach((x, i) => { if (x.t.toLowerCase().includes(q)) hits.push([d, i, x.k==='h'?'Heading':'Text', x.t]); });
  }
  return `<p class="mut">${hits.length} results${hits.length>100?', showing 100':''}</p>` + hits.slice(0,100).map(([d,p,k,t]) =>
    `<button class="item" data-act="jumpdoc" data-id="${d.id}" data-p="${p}"><span class="mut">${k} · ${esc(d.title)} · ${esc(sectionOf(d,p))}</span><br><span class="serif">${snippet(t, q)}</span></button>`).join('');
}
const search = () => `<h1>Search</h1><input id="q" type="search" placeholder="Search all documents and notes" value="${esc(S.query)}"><div id="res">${results()}</div>`;
const mainNote = a => (a.type === 'note' ? a.text : a.note) || '';
const quoted = a => a.type === 'note' ? '' : a.text;
const follows = a => a.follow || [];
const TYPES = {All:null, Highlights:a => a.type==='highlight', Notes:a => mainNote(a) || follows(a).length};
const allAnn = () => docs().flatMap(d => d.ann.filter(a => a.type !== 'pen').map(a => ({d, a}))).filter(x => !TYPES[S.filter] || TYPES[S.filter](x.a)).sort((x,y) => y.a.at - x.a.at);
const label = a => a.type === 'note' ? 'Note' : a.color === 'under' ? 'Underline' : 'Highlight';
function annCard(d, a){
  const q = quoted(a);
  return `<div class="card"><button class="item" data-act="detail" data-id="${d.id}" data-a="${a.id}">
    ${mainNote(a) ? `<b>${esc(mainNote(a))}</b>` : ''}${follows(a).map(f => `<div class="follow" style="margin:6px 0 0">${esc(f.text)}</div>`).join('')}
    ${q ? `<div class="quote" style="margin-top:6px"><mark class="${a.color}">${esc(q)}</mark></div>` : ''}
    <span class="mut">${label(a)} · ${esc(d.title)} · ${esc(sectionOf(d,a.b))} · ${today(a.at)}</span></button></div>`;
}
function notes(){
  const a = allAnn();
  return `<h1>Annotations</h1><div class="row">${Object.keys(TYPES).map(f => btn('filter',f,`data-f="${f}"`,S.filter===f)).join('')}<span class="grow"></span>${dl && a.length ? btn('export','Export') : ''}</div>
  ${a.length ? a.map(({d,a}) => annCard(d,a)).join('') : '<p class="mut">Nothing here yet. In the Reader, select some text, then choose a colour or Note.</p>'}`;
}

/* ---------- one annotation: note on top, follow-ups under it, quoted text last ---------- */
let open_ = null;
function sheet(docId, annId){
  const d = mem.docs.get(docId), a = d?.ann.find(x => x.id === annId), el = $('#sheet'); if (!a) return;
  open_ = {d, a};
  const link = s => /^https:\/\/\S+$/.test(s) ? `<a href="${esc(s)}" target="_blank" rel="noopener">${esc(s)}</a>` : esc(s);
  el.innerHTML = `<div class="row" style="justify-content:space-between"><span class="mut">${esc(sectionOf(d,a.b))}</span><button data-s="close">Done</button></div>
    <h2>Note</h2><textarea id="sNote" rows="2" aria-label="Note" placeholder="e.g. 2006 data, needs updating">${esc(mainNote(a))}</textarea>
    <h2>Follow-up notes</h2>${follows(a).map(f => `<div class="follow">${esc(f.text)}${f.source ? `<div class="mut">Source: ${link(f.source)}</div>` : ''}<div class="row" style="justify-content:space-between"><span class="mut">${today(f.at)}</span><button data-s="unfollow" data-f="${f.id}" aria-label="Delete follow-up">✕</button></div></div>`).join('')}
    <textarea id="sText" rows="3" aria-label="New follow-up note" placeholder="What did you find?"></textarea><input id="sSource" aria-label="Source" placeholder="Source: link or reference (optional)">
    <div class="row" style="margin-top:8px"><button data-s="add" class="primary">Add follow-up</button></div>
    ${quoted(a) ? `<h2>Text in document</h2><div class="quote">${esc(quoted(a))}</div>` : ''}
    <div class="row" style="margin-top:14px">${a.type==='highlight' ? COLORS.map(([c,h,n]) => `<button data-s="color" data-c="${c}" aria-label="${n} highlight" class="${a.color===c?'on':''}"><span class="dot" style="background:${h}"></span></button>`).join('') : ''}
      <span class="grow"></span><button data-s="goto">Go to text</button><button data-s="delete">Delete</button></div>`;
  if (!el.open) { el.showModal(); el.scrollTop = 0; el.querySelector('[data-s=close]').focus(); }
}
/* whatever has been typed is kept, even if the sheet is closed without pressing Add */
function keep(){
  if (!open_ || !$('#sNote')) return;
  const {d, a} = open_, note = $('#sNote').value.trim(), text = $('#sText').value.trim(), source = $('#sSource').value.trim();
  if (a.type === 'note') a.text = note; else a.note = note;
  if (text || source) { (a.follow ||= []).push({id:uid(), text, source, at:Date.now()}); $('#sText').value = $('#sSource').value = ''; }
  save(d);
}
function refresh(){
  if (S.view === 'reader') { const y = $('#stage').scrollTop; $('#art').innerHTML = clean(D().html); paintMarks(D(), $('#art')); $('#stage').scrollTop = y; }
  else render();
}
$('#sheet').addEventListener('input', e => { if (e.target.id === 'sNote' && open_) { const {d,a} = open_; a.type === 'note' ? a.text = e.target.value : a.note = e.target.value; save(d); } });
$('#sheet').addEventListener('close', () => { keep(); open_ = null; $('#sheet').innerHTML = ''; refresh(); });
$('#sheet').addEventListener('click', e => {
  const b = e.target.closest('[data-s]'); if (!b || !open_) return;
  const {d, a} = open_, act = b.dataset.s, again = () => { const y = $('#sheet').scrollTop; sheet(d.id, a.id); $('#sheet').scrollTop = y; };
  if (act === 'close') { keep(); $('#sheet').close(); }
  else if (act === 'add') { if (!$('#sText').value.trim() && !$('#sSource').value.trim()) return toast('Write the follow-up first.'); keep(); again(); }
  else if (act === 'color') { keep(); a.color = b.dataset.c; save(d); again(); }
  else if (act === 'unfollow') ask('Delete this follow-up note?', [], () => { keep(); a.follow = follows(a).filter(f => f.id !== b.dataset.f); save(d); again(); }, 'Delete');
  else if (act === 'delete') ask('Delete this annotation and its follow-up notes?', [], () => { d.ann.splice(d.ann.indexOf(a), 1); save(d); open_ = null; $('#sheet').close(); }, 'Delete');
  else if (act === 'goto') { $('#sheet').close(); go(a.b, d.id); }
});

const STOP = new Set('about above after also among because been before being between both could does each from have into more most only other over same should some such than that their them then there these they this those through under very were what when where which while will with would sample yang dengan untuk dari pada dalam adalah'.split(' '));
function explore(){
  const count = new Map();
  for (const d of docs()) { const seen = new Map();
    for (const b of d.blocks) { const w = b.t.toLowerCase().match(/[a-z]{4,}/g) || [];
      for (let i = 0; i < w.length; i++) { if (STOP.has(w[i])) continue;
        for (const term of [w[i], w[i+1] && !STOP.has(w[i+1]) ? w[i]+' '+w[i+1] : null]) if (term) seen.set(term, (seen.get(term)||0)+1); } }
    for (const [t,n] of seen) { const c = count.get(t) || [0,0]; count.set(t, [c[0]+n, c[1]+1]); }
  }
  const top = [...count].filter(([,c]) => c[0] > 1).sort((a,b) => (b[0].includes(' ')-a[0].includes(' '))*2 + b[1][0]-a[1][0]).slice(0,40);
  return `<h1>Explore</h1><p class="mut">Frequent terms across your library. Tap one to see every passage. This counts words; it does not yet understand concepts.</p>
  ${top.map(([t,[n,k]]) => `<button class="item" data-act="term" data-t="${esc(t)}"><b>${esc(t)}</b><span class="mut">${n} mentions in ${k} document${k>1?'s':''}</span></button>`).join('') || '<p class="mut">Import a document first.</p>'}`;
}
function reader(){
  const d = D();
  if (!d) return `<main><h1>Reader</h1><p class="mut">Open a document from the Library.</p></main>`;
  return `<div class="rhead">${btn('overview','‹','aria-label="Document overview and contents"')}${btn('back','←',`aria-label="Back" ${S.back.length?'':'disabled'}`)}${btn('fwd','→',`aria-label="Forward" ${S.fwd.length?'':'disabled'}`)}
    ${btn('mark','☆','aria-label="Bookmark this place"')}${btn('size','A−','data-z="-1"')}${btn('size','A+','data-z="1"')}${btn('theme',{light:'Light',sepia:'Sepia',dark:'Dark'}[S.theme])}</div>
    <div class="mut" id="crumb" style="padding:0 16px 6px;text-align:center"></div><div class="stage" id="stage"><article class="smart" id="art" style="font-size:${S.size}px"></article></div>`;
}
let seeking = false;
function openText(jump){
  const d = D(), art = $('#art'), stage = $('#stage');
  art.innerHTML = clean(d.html); paintMarks(d, art);
  const seek = () => { const el = art.querySelector(`[data-b="${S.at}"]`); if (el) stage.scrollTop = S.at ? el.offsetTop - stage.offsetTop - 8 : 0; return el; };
  const el = seek(); if (jump && el && S.at) el.classList.add('flash');
  const update = () => {
    const top = stage.getBoundingClientRect().top + 24;
    const cur = [...art.children].find(x => x.getBoundingClientRect().bottom > top); if (!cur) return;
    S.at = +cur.dataset.b; $('#crumb').textContent = sectionOf(d, S.at);
    $('[data-act=mark]').textContent = d.marks.includes(S.at) ? '★' : '☆';
  };
  update(); let t;
  stage.onscroll = () => { update(); clearTimeout(t); t = setTimeout(() => { d.last = S.at; save(d); }, 500); };
}
function render(jump){
  document.documentElement.dataset.theme = S.theme; hideSel();
  const tabs = [['library','Library'],['search','Search'],['reader','Reader'],['notes','Annotations'],['explore','Explore']];
  const body = S.view === 'reader' ? reader() : `<main>${({library, search, notes, explore, overview})[S.view]()}</main>`;
  const keep = S.view === 'overview' ? $('main')?.scrollTop : 0;
  $('#app').innerHTML = body + `<nav>${tabs.map(([v,l]) => btn('view',l,`data-v="${v}"`, S.view===v || (v==='library'&&S.view==='overview'))).join('')}</nav>`;
  if (keep) $('main').scrollTop = keep;
  if (S.view === 'reader' && D()) openText(jump === true);
}

/* ---------- highlights: stored as character positions in the document ---------- */
function textNodes(root){ const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), out = []; let n; while ((n = w.nextNode())) out.push(n); return out; }
function paintMarks(d, art){
  for (const a of d.ann.filter(a => a.type === 'highlight').sort((x,y) => x.s - y.s)) {
    let pos = 0;
    for (const n of textNodes(art)) {
      const len = n.length, from = Math.max(0, a.s - pos), to = Math.min(len, a.e - pos); pos += len;
      if (from >= to) continue;
      const m = n.parentElement.closest('math');
      if (m) { m.classList.add('hl'); m.dataset.a = a.id; continue; }
      if (!n.data.slice(from,to).trim() && n.parentElement.matches('table,thead,tbody,tr,ul,ol,article')) continue;
      let part = n; if (to < len) part.splitText(to); if (from) part = part.splitText(from);
      const mk = document.createElement('mark'); mk.className = a.color + (a.note || a.follow?.length ? ' noted' : ''); mk.dataset.a = a.id; part.replaceWith(mk); mk.append(part);
    }
  }
}
function offsets(range){
  const art = $('#art'); if (!art || !art.contains(range.startContainer) || !art.contains(range.endContainer)) return null;
  const before = (node, off) => { const r = document.createRange(); r.selectNodeContents(art); r.setEnd(node, off); return r.toString().length; };
  let s = before(range.startContainer, range.startOffset), e = before(range.endContainer, range.endOffset);
  const full = art.textContent; while (s < e && /\s/.test(full[s])) s++; while (e > s && /\s/.test(full[e-1])) e--;
  if (e <= s) return null;
  const host = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement;
  return {s, e, text: range.toString().replace(/\s+/g,' ').trim(), b: +(host.closest('[data-b]')?.dataset.b ?? S.at)};
}
let pending = null, active = null;
const COLORS = [['yellow','#F3E3A0','Yellow'],['green','#C4E3C9','Green'],['blue','#C3D8F5','Blue']];
function showSel(){
  const bar = $('#sel');
  bar.innerHTML = COLORS.map(([c,h,n]) => `<button data-mark="${c}" aria-label="${n} highlight"><span class="dot" style="background:${h}"></span></button>`).join('')
    + `<button data-mark="under" aria-label="Underline"><u>U</u></button><button data-mark="note">Note</button>`;
  bar.style.display = 'flex';
}
function hideSel(){ $('#sel').style.display = 'none'; pending = active = null; }
let selTimer;
document.addEventListener('selectionchange', () => {
  clearTimeout(selTimer); selTimer = setTimeout(() => {
    const s = getSelection();
    if (s.rangeCount && !s.isCollapsed) { const o = offsets(s.getRangeAt(0)); if (o) { pending = o; active = null; showSel(); return; } }
    if (!active && !$('#dlg').open) hideSel();
  }, 200);
});
/* keep the selection alive while a toolbar button is pressed */
for (const ev of ['pointerdown','mousedown']) $('#sel').addEventListener(ev, e => e.preventDefault());
$('#sel').addEventListener('click', e => {
  const b = e.target.closest('[data-mark]'); if (!b) return;
  const d = D(), c = b.dataset.mark, sel = pending;
  const done = () => { save(d); getSelection().removeAllRanges(); const y = $('#stage').scrollTop; hideSel(); $('#art').innerHTML = clean(d.html); paintMarks(d, $('#art')); $('#stage').scrollTop = y; };
  const make = extra => { const a = {id:uid(), type:'highlight', color:'yellow', at:Date.now(), ...sel, ...extra}; d.ann.push(a); };
  if (!sel) return;
  if (c === 'note') { make({}); const id = d.ann[d.ann.length-1].id; done(); sheet(d.id, id); setTimeout(() => $('#sNote')?.focus(), 50); }
  else { make({color:c}); done(); }
});

/* ---------- dialog ---------- */
function ask(title, fields, done, okText = 'Save'){
  const dlg = $('#dlg');
  dlg.innerHTML = `<form method="dialog"><h2 style="margin-top:0">${esc(title)}</h2>${fields.map(([k,l,v]) => `<label>${l}${k==='text' ? `<textarea name="${k}" rows="4">${esc(v)}</textarea>` : `<input name="${k}" value="${esc(v)}">`}</label>`).join('')}<div class="row" style="justify-content:flex-end"><button value="no">Cancel</button><button value="ok" class="primary">${okText}</button></div></form>`;
  dlg.returnValue = '';
  dlg.onclose = () => { if (dlg.returnValue === 'ok') done(Object.fromEntries([...dlg.querySelectorAll('[name]')].map(i => [i.name, i.value.trim()]))); };
  dlg.showModal();
}

/* ---------- events ---------- */
const dl = { async save({filename, data}) {
  const file = new File([data], filename, {type: filename.endsWith('.json') ? 'application/json' : 'text/markdown'});
  if (navigator.maxTouchPoints > 1 && navigator.canShare?.({files:[file]})) return navigator.share({files:[file]});
  const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = filename; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 5000);
} };
document.addEventListener('click', async e => {
  const art = e.target.closest('#art');
  if (art) {
    const link = e.target.closest('a[href^="#"]');
    if (link) { e.preventDefault(); const id = link.getAttribute('href').slice(1); const t = [...art.querySelectorAll('[id]')].find(x => x.id === id);
      if (t) go(+t.closest('[data-b]').dataset.b); return; }
    const mk = e.target.closest('[data-a]');
    if (mk && getSelection().isCollapsed) { hideSel(); sheet(S.doc, mk.dataset.a); }
    else if (getSelection().isCollapsed) hideSel();
    return;
  }
  const b = e.target.closest('[data-act]'); if (!b) return;
  const {act, id, p, v, t, z, k, f, a} = b.dataset, d = D();
  const A = {
    view: () => { S.view = v; S.index = null; if (v==='reader') { S.doc = d ? S.doc : docs()[0]?.id; if (D()) S.at = D().last; } },
    import: () => $('#file').click(), sample: () => sample(), grid: () => { S.grid = !S.grid; },
    open: () => { S.doc = id; S.view = 'overview'; S.index = null; }, resume: () => go(mem.docs.get(id).last, id),
    overview: () => { d.last = S.at; save(d); S.view = 'overview'; S.index = null; }, index: () => { S.index = S.index===k ? null : k; },
    jump: () => go(+p), jumpdoc: () => go(+p, id),
    edit: () => ask('Document details', [['title','Title',d.title],['author','Author',d.author],['year','Year',d.year],['field','Field',d.field]], x => { Object.assign(d, x, {title: x.title || d.title}); save(d); render(); }),
    del: () => ask('Delete this document and its annotations? This cannot be undone.', [], async () => { await removeDoc(d.id); S.doc = null; S.view = 'library'; render(); }, 'Delete'),
    back: () => hop(S.back, S.fwd), fwd: () => hop(S.fwd, S.back),
    mark: () => { const i = d.marks.indexOf(S.at); i<0 ? d.marks.push(S.at) : d.marks.splice(i,1); save(d); b.textContent = i<0 ? '★' : '☆'; toast(i<0 ? 'Bookmarked.' : 'Bookmark removed.'); },
    size: () => { S.size = Math.min(28, Math.max(14, S.size + 2*z)); pref('size', S.size); $('#art').style.fontSize = S.size+'px'; },
    theme: () => { S.theme = {light:'sepia', sepia:'dark', dark:'light'}[S.theme]; pref('theme', S.theme); document.documentElement.dataset.theme = S.theme; b.textContent = {light:'Light',sepia:'Sepia',dark:'Dark'}[S.theme]; },
    filter: () => { S.filter = f; },
    unann: () => ask('Delete this annotation?', [], () => { const x = mem.docs.get(id); x.ann = x.ann.filter(y => y.id !== a); save(x); render(); }, 'Delete'),
    term: () => { S.query = t; S.view = 'search'; },
    restoreBtn: () => $('#restore').click(),
    backup: async () => { try { await dl.save({filename:'rajin-baca-backup-' + new Date().toISOString().slice(0,10) + '.json', data: JSON.stringify({app:'rajin-baca', docs: docs()})}); } catch { toast('The backup was not saved.'); } }, detail: () => sheet(id, a),
    export: async () => { const one = s => s.replace(/\s+/g,' ');
      const md = '# Annotations\n\n' + allAnn().map(({d,a}) => [`## ${one(mainNote(a) || label(a))}`, ...follows(a).map(f => `- ${one(f.text)}${f.source?' (source: '+f.source+')':''}`), quoted(a) ? `\n> ${one(quoted(a))}` : '', `\n${d.title}, ${sectionOf(d,a.b)}`].filter(Boolean).join('\n')).join('\n\n');
      try { await dl.save({filename:'annotations.md', data:md}); } catch { toast('The file was not saved.'); } }
  };
  A[act]?.();
  if (['view','grid','open','overview','index','filter','term'].includes(act)) render();
});
document.addEventListener('input', e => { if (e.target.id === 'q') { S.query = e.target.value; $('#res').innerHTML = results(); } });
/* a backup is a file from outside: rebuild everything that ends up in the page */
const okId = v => typeof v === 'string' && /^[a-z0-9]{4,30}$/.test(v) ? v : uid();
const str = v => typeof v === 'string' ? v : '';
const num = v => Number.isFinite(v) ? v : 0;
function fromBackup(x){
  const box = prepare(str(x.html));
  return { id: okId(x.id), title: str(x.title) || 'Untitled', author: str(x.author), year: str(x.year), field: str(x.field), html: box.innerHTML, ...analyse(box),
    last: num(x.last), opened: num(x.opened), marks: (x.marks || []).filter(Number.isFinite),
    ann: (x.ann || []).map(a => ({ id: okId(a.id), type: a.type === 'note' ? 'note' : 'highlight', color: ['yellow','green','blue','under'].includes(a.color) ? a.color : 'yellow',
      s: num(a.s), e: num(a.e), b: num(a.b), at: num(a.at), text: str(a.text), note: str(a.note), follow: (a.follow || []).map(f => ({id: okId(f.id), text: str(f.text), source: str(f.source), at: num(f.at)})) })) };
}
$('#restore').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try { const data = JSON.parse(await f.text()); if (data.app !== 'rajin-baca') throw new Error('not a backup');
    const list = data.docs.map(fromBackup), clash = list.filter(d => mem.docs.has(d.id)).length;
    const run = async () => { for (const d of list) await save(d); render(); toast(list.length + ' documents restored.'); };
    clash ? ask(clash + ' documents already here will be replaced by the backup copy.', [], run, 'Replace') : run();
  } catch (err) { console.error(err); toast('That is not a Rajin Baca backup file.'); }
});
$('#file').addEventListener('change', async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try { await importFile(f); }
  catch (err) { console.error(err); toast('That file could not be read.'); }
});

(async () => {
  db = await openDB();
  if (db) try { for (const d of await idb('docs','readonly', s => s.getAll())) mem.docs.set(d.id, d); } catch { db = null; }
  for (const d of [...mem.docs.values()]) if (!d.blocks) try { await upgrade(d); } catch (e) { console.error(e); mem.docs.delete(d.id); }
  const hot = window.claude?.hot, start = data => { if (data?.doc && mem.docs.has(data.doc)) Object.assign(S, data); render(); };
  hot?.snapshot?.(() => ({view:S.view, doc:S.doc, at:S.at}));
  hot?.ready ? hot.ready(start) : start(hot?.data);
  if (!window.DOMPurify) toast('The app did not load fully. Check your connection and reload.');
  if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
})();
