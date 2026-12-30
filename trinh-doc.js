// Trình đọc tài liệu dùng chung cho các trang tra cứu (tai-lieu, bbkt): PDF, Excel, Word, ảnh.
// Trang dùng phải khai báo: token, byId, RECENT, getFile(f), onClose(), rồi gọi route() khi có danh sách.
'use strict';
if (parent !== window) document.documentElement.classList.add('emb'); // nhúng trong trang chính: khung tự cao theo nội dung
const $ = id => document.getElementById(id);
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const fold = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase();

document.body.insertAdjacentHTML('beforeend', `<div id="view" hidden>
  <div class="bar">
    <button class="back" id="vb" title="Quay lại (Esc)">←<span>Quay lại</span></button>
    <button id="vs" title="Mục lục, trang, tìm trong file">☰</button>
    <div class="ttl"><b id="vt"></b><span id="vd"></span></div>
    <div class="parts" id="vb2" hidden></div>
    <div class="pgbox pdfonly"><button id="pp" class="hidem" title="Trang trước">‹</button><input id="pn" inputmode="numeric" aria-label="Số trang"><span id="pc"></span><button id="px" class="hidem" title="Trang sau">›</button></div>
    <span class="sep pdfonly"></span>
    <button class="pdfonly hidem" id="zo" title="Thu nhỏ">−</button>
    <button class="pdfonly" id="zf" title="Vừa trang / vừa chiều ngang">⤢</button>
    <button class="pdfonly hidem" id="zi" title="Phóng to">+</button>
    <button class="pdfonly" id="ro" title="Xoay bản vẽ">⟳</button>
    <span class="sep"></span>
    <button id="dl" title="Tải về máy">⤓</button>
  </div>
  <div class="body">
    <div class="side" id="side" hidden>
      <div class="tabs" id="tabs"><button data-t="toc">Mục lục</button><button data-t="th">Trang</button><button data-t="fi">Tìm</button></div>
      <div class="pane" id="p-toc"></div>
      <div class="pane" id="p-th" hidden></div>
      <div class="pane" id="p-fi" hidden><form class="fbox" id="ff"><input id="fq" placeholder="Tìm chữ trong file" aria-label="Tìm chữ trong file"><button>Tìm</button></form><div class="fmsg" id="fm"></div><div id="fr"></div></div>
    </div>
    <div id="stage" tabindex="0"></div>
    <div class="hud" id="hud"></div>
  </div>
</div>`);

function script(src) {
  return new Promise((ok, no) => {
    if (document.querySelector(`script[src="${src}"]`)?.dataset.ok) return ok();
    const s = el('script'); s.src = src; s.onload = () => { s.dataset.ok = 1; ok(); }; s.onerror = () => { s.remove(); no(new Error('Không tải được bộ đọc file. Kiểm tra mạng rồi thử lại.')); };
    document.head.append(s);
  });
}


// Tô từ khóa, danh sách hiện dần
let words = [];
function hi(node, text) { // tô các từ khóa, không phân biệt dấu
  if (!words.length) { node.textContent = text; return node; }
  const map = []; let f = '';
  [...text].reduce((p, ch) => { for (const c of fold(ch)) { f += c; map.push([p, p + ch.length]); } return p + ch.length; }, 0);
  const on = new Array(text.length).fill(false);
  for (const w of words) for (let i = f.indexOf(w); i >= 0; i = f.indexOf(w, i + 1)) if (w.length > 1 || !/[a-z0-9]/.test((f[i - 1] || '') + (f[i + 1] || ''))) for (let k = i; k < i + w.length; k++) for (let z = map[k][0]; z < map[k][1]; z++) on[z] = true;
  for (let i = 0; i < text.length;) { let j = i; while (j < text.length && on[j] === on[i]) j++; const t = text.slice(i, j); node.append(on[i] ? el('mark', '', t) : t); i = j; }
  return node;
}
const size = n => n > 1048576 ? (n / 1048576).toFixed(1).replace('.', ',') + ' MB' : n ? Math.max(1, Math.round(n / 1024)) + ' KB' : '';
function open(f, page) { location.hash = '#/f/' + f.id + (page ? '/' + page : ''); }

function list(items, row, step = 30) { // hiện dần để trang nhẹ
  const box = el('div', 'list'); let at = 0;
  const more = el('button', 'more'), add = () => { more.remove(); items.slice(at, at += step).forEach(x => box.append(row(x))); if (at < items.length) { more.textContent = 'Xem thêm ' + Math.min(100, items.length - at) + ' / còn ' + (items.length - at); step = 100; box.append(more); } };
  more.onclick = add; add(); return box;
}

// ── Trình đọc ───────────────────────────────────────────────
let doc = null, job = 0, vf = null, blobUrl = '', pages = [], zoom = 1, fit = 'page', rot = 0, now = 1, hits = {}, io = null, tio = null;
const stage = $('stage');
const parentFull = on => { try { if (parent !== window) parent.postMessage({ tl: 'full', on }, location.origin); } catch {} };
function route() {
  const m = location.hash.match(/^#\/f\/([\w-]+)(?:\/(\d+))?/);
  if (!token) return;
  if (!m) return closeView();
  const f = byId[m[1]]; if (!f) return closeView();
  if (vf === f) { if (m[2]) go(+m[2]); return; }
  openView(f, +(m[2] || 1));
}
addEventListener('hashchange', route);
function closeView() {
  if ($('view').hidden) return;
  job++; $('view').hidden = true; document.documentElement.style.overflow = ''; vf = null; clean(); parentFull(false);
  onClose();
}
function clean() { io?.disconnect(); tio?.disconnect(); doc?.loadingTask?.destroy(); doc = null; pages = []; hits = {}; if (blobUrl) URL.revokeObjectURL(blobUrl); blobUrl = ''; stage.replaceChildren(); $('p-toc').replaceChildren(); $('p-th').replaceChildren(); $('fr').replaceChildren(); $('fm').textContent = ''; }
$('vb').onclick = () => { if (history.state?.tl) history.back(); else location.hash = '#/'; };
function msg(title, text, act) {
  const m = el('div', 'msg'); if (title) m.append(el('h3', '', title)); m.append(el('div', '', text));
  if (act) { const b = el('button', 'act', act[0]); b.onclick = act[1]; m.append(el('br'), b); }
  stage.replaceChildren(m); stage.style.display = 'grid';
}
function hud(t) { $('hud').textContent = t; $('hud').classList.add('show'); clearTimeout(hud.t); hud.t = setTimeout(() => $('hud').classList.remove('show'), 1400); }

async function openView(f, page) {
  const me = ++job; clean(); vf = f; rot = 0;
  history.replaceState({ tl: 1 }, '');
  $('view').hidden = false; document.documentElement.style.overflow = 'hidden'; parentFull(true); $('side').hidden = true; $('vs').classList.remove('on');
  document.querySelectorAll('.pdfonly').forEach(e => e.hidden = true); $('vs').hidden = true; $('dl').hidden = true;
  $('vt').textContent = f.title || f.name; $('vd').textContent = (f.title ? f.name + '  ·  ' : '') + f.dir.replace(/\//g, ' › ');
  $('vb2').hidden = !(f.parts?.length > 1);
  if (f.parts) $('vb2').replaceChildren(...f.parts.map((x, i) => { const b = el('button', x === f ? 'on' : '', x.ext === 'pdf' ? 'Bản ' + (i + 1) : x.ext.toUpperCase()); b.title = x.name; b.onclick = () => location.replace('#/f/' + x.id); return b; }));
  stage.style.display = 'grid'; stage.className = '';
  const w = el('div', 'msg'); w.append(el('div', 'spin'), el('div', '', 'Đang mở ' + (size(f.size) || 'tài liệu') + (f.size > 3e6 ? '. Lần đầu hơi lâu, lần sau hiện ngay.' : '…'))); stage.replaceChildren(w);
  try {
    const { pdf, bytes } = await getFile(f); if (me !== job) return;
    const rec = JSON.parse(localStorage.getItem(RECENT) || '[]').filter(x => x !== f.id); rec.unshift(f.id); localStorage.setItem(RECENT, JSON.stringify(rec.slice(0, 10)));
    blobUrl = URL.createObjectURL(new Blob([bytes], { type: pdf || f.ext === 'pdf' ? 'application/pdf' : 'application/octet-stream' })); $('dl').hidden = false;
    if (pdf || f.ext === 'pdf') await showPdf(bytes, page, me);
    else if (/^xls[xm]?$/.test(f.ext)) await showXls(bytes, me);
    else if (f.ext === 'docx') await showDocx(bytes, me);
    else if (/^(png|jpe?g|gif|bmp|webp)$/.test(f.ext)) { const i = el('img', 'pic'); i.src = blobUrl; i.alt = f.name; stage.style.display = 'grid'; stage.replaceChildren(i); }
    else if (/^(txt|csv|log|awl|scl|ini|xml|sdf|asc|seq)$/.test(f.ext)) { let t; try { t = new TextDecoder('utf-8', { fatal: true }).decode(bytes); } catch { t = new TextDecoder('windows-1252').decode(bytes); } const p = el('div', 'paper'); p.append(el('pre', '', t.slice(0, 2e6))); stage.style.display = 'block'; stage.replaceChildren(p); }
    else msg(f.name, f.ext === 'dwg' ? 'Bản vẽ AutoCAD chưa xem được trên web. Tải về rồi mở bằng AutoCAD hoặc DWG TrueView.' : 'Loại file này phải mở bằng phần mềm chuyên dụng.', ['Tải về máy', save]);
  } catch (err) {
    if (me !== job) return;
    console.error(err);
    msg('Chưa mở được tài liệu', err.message, err.big ? null : ['Thử lại', () => openView(f, page)]);
  }
}
function save() { const a = el('a'); a.href = blobUrl; a.download = vf.name + (vf.ext === 'gdoc' ? '.pdf' : ''); a.click(); }
$('dl').onclick = save;

async function showDocx(bytes, me) {
  await script('/vendor/jszip.min.js'); await script('/vendor/docx-preview.min.js');
  const box = el('div'); await docx.renderAsync(bytes, box, box, { inWrapper: true, ignoreLastRenderedPageBreak: false });
  if (me !== job) return; stage.style.display = 'block'; stage.replaceChildren(box);
  box.querySelectorAll('img').forEach(i => { const bad = () => { i.style.visibility = 'hidden'; }; i.complete && !i.naturalWidth ? bad() : i.addEventListener('error', bad); }); // ảnh WMF/EMF trình duyệt không vẽ được
  const s = box.querySelector('section'); if (s && s.offsetWidth + 28 > stage.clientWidth) box.style.zoom = (stage.clientWidth - 4) / (s.offsetWidth + 28);
}
async function showXls(bytes, me) {
  await script('/vendor/xlsx.full.min.js');
  const wb = XLSX.read(bytes, { type: 'array' }); if (me !== job) return;
  const paper = el('div', 'paper'), tabs = el('div', 'sheets'), body = el('div'); paper.append(tabs, body);
  const names = wb.SheetNames.filter((n, i) => !wb.Workbook?.Sheets?.[i]?.Hidden && wb.Sheets[n]['!ref']);
  const pick = n => {
    [...tabs.children].forEach(b => b.classList.toggle('on', b.textContent === n));
    const ws = wb.Sheets[n], R = XLSX.utils.decode_range(ws['!ref']), t = el('table'), skip = new Set(), span = {};
    const last = Math.min(R.e.r, R.s.r + 1999);
    (ws['!merges'] || []).forEach(m => { span[m.s.r + ',' + m.s.c] = m; for (let r = m.s.r; r <= Math.min(m.e.r, last); r++) for (let c = m.s.c; c <= m.e.c; c++) if (r !== m.s.r || c !== m.s.c) skip.add(r + ',' + c); });
    for (let r = R.s.r; r <= last; r++) {
      const tr = el('tr');
      for (let c = R.s.c; c <= Math.min(R.e.c, R.s.c + 60); c++) {
        const k = r + ',' + c; if (skip.has(k)) continue;
        const x = ws[XLSX.utils.encode_cell({ r, c })], td = el('td', '', x ? x.w ?? x.v ?? '' : ''), m = span[k];
        if (m) { td.rowSpan = Math.min(m.e.r, last) - m.s.r + 1; td.colSpan = m.e.c - m.s.c + 1; }
        tr.append(td);
      }
      t.append(tr);
    }
    body.replaceChildren(t); if (last < R.e.r) body.append(el('div', 'fmsg', 'Chỉ hiện 2.000 dòng đầu. Tải file về để xem đủ.'));
    stage.scrollTo(0, 0);
  };
  names.forEach(n => { const b = el('button', '', n); b.onclick = () => pick(n); tabs.append(b); });
  stage.style.display = 'block'; stage.replaceChildren(paper);
  if (names.length) pick(names[0]); else body.append(el('div', 'fmsg', 'File không có dữ liệu.'));
}

// PDF
let pdfjs;
async function showPdf(bytes, page, me) {
  if (!pdfjs) { pdfjs = await import('/vendor/pdfjs/pdf.min.js'); pdfjs.GlobalWorkerOptions.workerSrc = '/vendor/pdfjs/pdf.worker.min.js'; }
  const V = '/vendor/pdfjs/';
  const d = await pdfjs.getDocument({ data: bytes.slice(), cMapUrl: V + 'cmaps/', cMapPacked: true, standardFontDataUrl: V + 'standard_fonts/', wasmUrl: V + 'wasm/', isEvalSupported: false }).promise;
  if (me !== job) return d.loadingTask.destroy();
  doc = d;
  const v = (await d.getPage(1)).getViewport({ scale: 1 }); if (me !== job) return;
  document.querySelectorAll('.pdfonly').forEach(e => e.hidden = false); $('vs').hidden = false;
  $('pc').textContent = '/ ' + d.numPages;
  const box = el('div'); box.id = 'pages';
  pages = Array.from({ length: d.numPages }, (_, i) => { const e = el('div', 'page'); e.dataset.n = i + 1; box.append(e); return { e, w: v.width, h: v.height, n: i + 1 }; });
  stage.style.display = 'block'; stage.className = 'grab'; stage.replaceChildren(box);
  fit = stage.clientWidth < 700 || v.height > v.width ? 'width' : 'page'; setFit(true);
  io = new IntersectionObserver(es => es.forEach(e => { const p = pages[e.target.dataset.n - 1]; p.on = e.isIntersecting; p.on ? render(p) : drop(p); }), { root: stage, rootMargin: '900px 0px' });
  pages.forEach(p => io.observe(p.e));
  go(page, true);
  buildSide(me);
}
const dim = p => rot % 180 ? [p.h, p.w] : [p.w, p.h];
function layout() { pages.forEach(p => { const [w, h] = dim(p); p.e.style.width = w * zoom + 'px'; p.e.style.height = h * zoom + 'px'; }); }
function setFit(first) {
  const p = pages[now - 1] || pages[0], [w, h] = dim(p), W = stage.clientWidth - 30, H = stage.clientHeight - 30;
  setZoom(fit === 'page' ? Math.min(W / w, H / h) : W / w, first);
}
function setZoom(z, first, cx, cy) { // giữ nguyên điểm đang nhìn
  z = Math.min(8, Math.max(.1, z));
  const p = pages[now - 1], r = stage.getBoundingClientRect(); cx ??= r.width / 2; cy ??= r.height / 2;
  const a = p.e.getBoundingClientRect(), fx = (r.left + cx - a.left) / (a.width || 1), fy = (r.top + cy - a.top) / (a.height || 1);
  zoom = z; layout();
  if (!first) {
    const b = p.e.getBoundingClientRect(); stage.scrollLeft += b.left + fx * b.width - r.left - cx; stage.scrollTop += b.top + fy * b.height - r.top - cy;
    clearTimeout(setZoom.t); setZoom.t = setTimeout(() => pages.forEach(p => p.on && render(p)), 160); hud(Math.round(zoom * 100 / 1.333) + '%');
  }
}
async function render(p) {
  const key = zoom.toFixed(4) + '/' + rot; if (p.key === key) return;
  p.key = key; p.task?.cancel();
  try {
    const d = doc, pg = await d.getPage(p.n); if (d !== doc || p.key !== key || !p.on) return;
    const v1 = pg.getViewport({ scale: 1 });
    if (Math.abs(v1.width - p.w) > .5 || Math.abs(v1.height - p.h) > .5) { p.w = v1.width; p.h = v1.height; const [w, h] = dim(p); p.e.style.width = w * zoom + 'px'; p.e.style.height = h * zoom + 'px'; if (render.aim && Date.now() < render.aim.t) align(render.aim.n); }
    let s = zoom * Math.min(devicePixelRatio || 1, 2.5); const [w, h] = dim(p); s = Math.min(s, Math.sqrt(16e6 / (w * h))); // giới hạn bộ nhớ trên điện thoại
    const v = pg.getViewport({ scale: s, rotation: (pg.rotate + rot) % 360 }), c = el('canvas'); c.width = Math.floor(v.width); c.height = Math.floor(v.height);
    p.task = pg.render({ canvas: c, viewport: v }); await p.task.promise;
    if (p.key !== key) return;
    p.e.querySelector('canvas')?.remove(); p.e.prepend(c); mark(p);
  } catch (e) { if (e.name !== 'RenderingCancelledException') console.warn(e); if (p.key === key) p.key = ''; }
}
function drop(p) { p.task?.cancel(); p.key = ''; const c = p.e.querySelector('canvas'); if (c) { c.width = 0; p.e.replaceChildren(); } }
function align(n) { const p = pages[n - 1]; if (p) { stage.scrollTop += p.e.getBoundingClientRect().top - stage.getBoundingClientRect().top - 12; } }
function go(n, first) {
  if (!doc) return; n = Math.min(pages.length, Math.max(1, n || 1));
  now = n; render.aim = { n, t: Date.now() + 2500 }; align(n); showNow();
  if (!first && stage.clientWidth < 760) toggleSide(false);
}
function showNow() {
  $('pn').value = now;
  const t = vf?.toc?.find(d => now >= d.a && now <= d.b); if (t && showNow.k !== vf.id + t.a) { showNow.k = vf.id + t.a; hud(t.t); }
  document.querySelectorAll('.toc.on,.th.on').forEach(e => e.classList.remove('on'));
  const a = [...$('p-toc').children].find(e => now >= e.dataset.a && now <= e.dataset.b), b = $('p-th').firstChild?.children[now - 1];
  [a, b].forEach(e => { if (!e) return; e.classList.add('on'); if (!$('side').hidden && !e.parentElement.closest('[hidden]')) { const q = e.closest('.pane'), r = e.getBoundingClientRect(), s = q.getBoundingClientRect(); if (r.top < s.top || r.bottom > s.bottom) q.scrollTop += r.top - s.top - s.height / 2; } });
}
stage.addEventListener('scroll', () => {
  if (!doc) return; cancelAnimationFrame(stage.r);
  stage.r = requestAnimationFrame(() => {
    if (!pages.length) return;
    const y = stage.getBoundingClientRect().top + Math.min(stage.clientHeight * .4, dim(pages[now - 1])[1] * zoom * .5); let lo = 0, hi = pages.length - 1;
    while (lo < hi) { const m = (lo + hi) >> 1; pages[m].e.getBoundingClientRect().bottom < y ? lo = m + 1 : hi = m; }
    if (lo + 1 !== now) { now = lo + 1; showNow(); }
  });
});
$('pn').onchange = () => go(+$('pn').value.replace(/\D/g, '')); $('pn').onfocus = () => $('pn').select();
$('pp').onclick = () => go(now - 1); $('px').onclick = () => go(now + 1);
$('zi').onclick = () => { fit = ''; setZoom(zoom * 1.25); }; $('zo').onclick = () => { fit = ''; setZoom(zoom / 1.25); };
$('zf').onclick = () => { const n = now; fit = fit === 'page' ? 'width' : 'page'; setFit(); align(n); hud(fit === 'page' ? 'Vừa cả trang' : 'Vừa chiều ngang'); };
$('ro').onclick = () => { const n = now; rot = (rot + 90) % 360; if (fit) setFit(); else setZoom(zoom); align(n); $('p-th').replaceChildren(); if (!$('p-th').hidden) thumbs(); };
addEventListener('resize', () => { if (doc && fit) { const n = now; setFit(); align(n); } });
stage.addEventListener('wheel', e => { if (!doc || !(e.ctrlKey || e.metaKey)) return; e.preventDefault(); fit = ''; const r = stage.getBoundingClientRect(); setZoom(zoom * Math.exp(-e.deltaY * .002), false, e.clientX - r.left, e.clientY - r.top); }, { passive: false });
// Kéo chuột để di chuyển bản vẽ
stage.addEventListener('pointerdown', e => {
  if (!doc || e.pointerType !== 'mouse' || e.button || e.offsetX > stage.clientWidth && e.target === stage) return;
  const x = e.clientX, y = e.clientY, l = stage.scrollLeft, t = stage.scrollTop; stage.classList.add('grabbing');
  const mv = q => { stage.scrollLeft = l - q.clientX + x; stage.scrollTop = t - q.clientY + y; }, up = () => { removeEventListener('pointermove', mv); removeEventListener('pointerup', up); stage.classList.remove('grabbing'); };
  addEventListener('pointermove', mv); addEventListener('pointerup', up);
});
stage.addEventListener('dblclick', e => { if (!doc) return; fit = ''; const r = stage.getBoundingClientRect(); setZoom(zoom * 1.8, false, e.clientX - r.left, e.clientY - r.top); });
// Chụm hai ngón để phóng to
let pin = null;
const gap = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
stage.addEventListener('touchstart', e => { if (doc && e.touches.length === 2) { const r = stage.getBoundingClientRect(); pin = { d: gap(e.touches), z: zoom, x: (e.touches[0].clientX + e.touches[1].clientX) / 2 - r.left, y: (e.touches[0].clientY + e.touches[1].clientY) / 2 - r.top }; } }, { passive: true });
stage.addEventListener('touchmove', e => { if (pin && e.touches.length === 2) { e.preventDefault(); fit = ''; setZoom(pin.z * gap(e.touches) / pin.d, false, pin.x, pin.y); } }, { passive: false });
stage.addEventListener('touchend', () => { pin = null; });
addEventListener('keydown', e => {
  if ($('view').hidden) return;
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f' && doc) { e.preventDefault(); toggleSide(true); tab('fi'); return; }
  if (e.target.tagName === 'INPUT') return;
  if (e.key === 'Escape') $('vb').click();
  else if (!doc) return;
  else if (['PageDown', 'ArrowRight'].includes(e.key)) { e.preventDefault(); go(now + 1); }
  else if (['PageUp', 'ArrowLeft'].includes(e.key)) { e.preventDefault(); go(now - 1); }
  else if (e.key === '+' || e.key === '=') $('zi').click(); else if (e.key === '-') $('zo').click();
});

// Thanh bên
function toggleSide(on) { const n = now; $('side').hidden = !on; $('vs').classList.toggle('on', on); if (fit && doc) { setFit(); align(n); } if (on) showNow(); }
$('vs').onclick = () => toggleSide($('side').hidden);
function tab(t) { [...$('tabs').children].forEach(b => b.classList.toggle('on', b.dataset.t === t)); ['toc', 'th', 'fi'].forEach(x => $('p-' + x).hidden = x !== t); if (t === 'th') thumbs(); if (t === 'fi') $('fq').focus(); else showNow(); }
$('tabs').onclick = e => e.target.dataset.t && tab(e.target.dataset.t);
async function buildSide(me) {
  let toc = vf.toc?.map(d => ({ t: d.t, a: d.a, b: d.b }));
  if (!toc) {
    toc = [];
    try {
      const d = doc, walk = async (xs, lv) => { for (const x of xs || []) { let q = x.dest; if (typeof q === 'string') q = await d.getDestination(q); if (q?.[0]) { const n = typeof q[0] === 'number' ? q[0] : await d.getPageIndex(q[0]); toc.push({ t: '\u2003'.repeat(lv) + x.title, a: n + 1, b: n + 1 }); } if (toc.length < 800) await walk(x.items, lv + 1); } };
      await walk(await d.getOutline(), 0);
    } catch {}
    if (me !== job) return;
    if (toc.every(x => /^\s*(page|trang)?\s*\d+\s*$/i.test(x.t))) toc = []; // máy scan tự đặt "Page 1, 2…", không có ích
    toc.forEach((x, i) => { x.b = Math.max(x.a, (toc[i + 1]?.a ?? pages.length + 1) - 1); });
  }
  $('p-toc').replaceChildren(...toc.map(x => { const b = el('button', 'toc'); b.dataset.a = x.a; b.dataset.b = x.b; b.append(el('span', '', x.t), el('em', '', x.a)); b.onclick = () => go(x.a); return b; }));
  $('tabs').children[0].hidden = !toc.length;
  tab(toc.length ? 'toc' : 'th');
  if (stage.clientWidth > 1000 && pages.length > 3 && toc.length) toggleSide(true);
  showNow();
}
function thumbs() {
  if ($('p-th').firstChild || !doc) return;
  const g = el('div', 'thumbs'), [w, h] = dim(pages[0]); g.style.setProperty('--r', w / h);
  pages.forEach(p => { const b = el('button', 'th'); b.dataset.n = p.n; b.append(el('div'), String(p.n)); b.onclick = () => go(p.n); g.append(b); });
  $('p-th').append(g); tio?.disconnect();
  tio = new IntersectionObserver(es => es.forEach(async e => {
    if (!e.isIntersecting) return; tio.unobserve(e.target);
    try { const d = doc, pg = await d.getPage(+e.target.dataset.n), v0 = pg.getViewport({ scale: 1, rotation: (pg.rotate + rot) % 360 }), v = pg.getViewport({ scale: 240 / v0.width, rotation: (pg.rotate + rot) % 360 }), c = el('canvas'); c.width = v.width; c.height = v.height; await pg.render({ canvas: c, viewport: v }).promise; if (d === doc) e.target.firstChild.replaceChildren(c); } catch {}
  }), { root: $('p-th'), rootMargin: '300px' });
  [...g.children].forEach(b => tio.observe(b)); showNow();
}
// Tìm chữ trong file
$('ff').onsubmit = async e => {
  e.preventDefault(); const q = fold($('fq').value.trim()).replace(/\s+/g, ' '); if (!q || !doc) return;
  const d = doc, me = $('ff').run = {}; hits = {}; pages.forEach(mark); $('fr').replaceChildren(); let n = 0, chars = 0;
  for (let i = 1; i <= d.numPages; i++) {
    if (i % 10 === 1) $('fm').textContent = 'Đang tìm… trang ' + i + ' / ' + d.numPages + (n ? ', thấy ' + n : '');
    const tc = await (await d.getPage(i)).getTextContent(); if (d !== doc || $('ff').run !== me) return;
    let s = ''; const pos = []; // ghép các mẩu chữ, nhớ vị trí từng mẩu
    tc.items.forEach(t => { if (!t.str) { if (t.hasEOL && !s.endsWith(' ')) s += ' '; return; } pos.push([s.length, t]); s += fold(t.str) + (t.hasEOL ? ' ' : ''); });
    chars += s.length;
    for (let k = s.indexOf(q); k >= 0; k = s.indexOf(q, k + q.length)) {
      n++; pos.forEach(([a, t], j) => { if (a < k + q.length && (pos[j + 1]?.[0] ?? s.length) > k && t.str.trim()) (hits[i] ||= new Set()).add(t); });
      if (n <= 500) { const b = el('button', 'toc'); words = q.split(' '); b.append(hi(el('span'), s.slice(Math.max(0, k - 25), k + q.length + 35).trim()), el('em', '', i)); b.onclick = () => go(i); $('fr').append(b); if (n === 1) go(i, true); }
    }
    if (hits[i]) mark(pages[i - 1]);
  }
  $('fm').textContent = n ? 'Thấy ' + n + ' chỗ, ở ' + Object.keys(hits).length + ' trang' : chars < 20 * d.numPages ? 'File này là bản quét ảnh nên không tìm chữ được.' : 'Không thấy "' + $('fq').value.trim() + '" trong file.';
};
async function mark(p) {
  p.e.querySelectorAll('.hit').forEach(x => x.remove()); if (!hits[p.n] || !doc) return;
  const d = doc, pg = await d.getPage(p.n); if (d !== doc || p.e.querySelector('.hit')) return;
  const v = pg.getViewport({ scale: 1, rotation: (pg.rotate + rot) % 360 });
  hits[p.n]?.forEach(t => {
    const [a, b, c, e, x, y] = t.transform, H = Math.hypot(c, e) || t.height, u = Math.hypot(a, b) || 1, ux = a / u, uy = b / u, nx = c / (H || 1), ny = e / (H || 1);
    const P = [[0, -.2 * H], [t.width, -.2 * H], [0, H], [t.width, H]].map(([w, h]) => v.convertToViewportPoint(x + ux * w + nx * h, y + uy * w + ny * h)), X = P.map(q => q[0]), Y = P.map(q => q[1]);
    const m = el('div', 'hit'), l = Math.min(...X), tp = Math.min(...Y);
    m.style.cssText = `left:${l / v.width * 100}%;top:${tp / v.height * 100}%;width:${(Math.max(...X) - l) / v.width * 100}%;height:${(Math.max(...Y) - tp) / v.height * 100}%`; p.e.append(m);
  });
}
