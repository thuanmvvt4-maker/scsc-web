// Trang Tài liệu kỹ thuật: tra cứu và đọc bản vẽ ngay trên web.
// Dữ liệu lấy từ Apps Script (config.json → tl.api), thư mục Drive riêng tư, phải có mật khẩu.
'use strict';
if (parent !== window) document.documentElement.classList.add('emb'); // nhúng trong trang chính: khung tự cao theo nội dung
const $ = id => document.getElementById(id);
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const fold = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase();
const STORE = 'scsc-tl', INDEX = '00_TRA_CUU_DIEN.xlsx';
let API = '', token = localStorage.getItem('tl_token') || '';

// ── Gọi máy chủ ─────────────────────────────────────────────
async function call(body) {
  let r;
  try { r = await fetch(API, { method: 'POST', body: JSON.stringify({ token, ...body }) }); }
  catch { throw new Error('Không kết nối được máy chủ tài liệu. Kiểm tra mạng rồi thử lại.'); }
  let j;
  try { j = await r.json(); } catch { throw new Error('Máy chủ tài liệu chưa sẵn sàng.'); }
  if (j.auth) { showLock(); throw new Error(j.error); }
  if (j.error) throw Object.assign(new Error(j.error), { big: j.big });
  return j;
}
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));

// Tài liệu đã mở được giữ trên máy để lần sau hiện ngay; bấm "Khóa lại" thì xóa hết
async function getFile(f) {
  const key = '/_tl/' + f.id + '?' + encodeURIComponent(f.time);
  let store = null;
  try { store = await caches.open(STORE); const hit = await store.match(key); if (hit) return { pdf: hit.headers.get('x-pdf') === '1', bytes: new Uint8Array(await hit.arrayBuffer()) }; } catch {}
  const j = await call({ op: 'file', id: f.id }), bytes = unb64(j.data);
  try { await store?.put(key, new Response(bytes, { headers: { 'x-pdf': j.pdf ? '1' : '0' } })); } catch {}
  return { pdf: j.pdf, bytes };
}

// ── Khóa ────────────────────────────────────────────────────
function showLock() {
  token = ''; localStorage.removeItem('tl_token');
  $('home').hidden = true; closeView(); $('lock').hidden = false; $('pw').focus();
}
$('lf').onsubmit = async e => {
  e.preventDefault(); $('le').textContent = ''; $('lb').disabled = true; $('lb').textContent = 'Đang kiểm tra…';
  try {
    token = (await call({ op: 'login', pw: $('pw').value })).token;
    localStorage.setItem('tl_token', token); $('pw').value = ''; $('lock').hidden = true;
    await start();
  } catch (err) { $('le').textContent = err.message; }
  $('lb').disabled = false; $('lb').textContent = 'Mở tài liệu';
};
$('out').onclick = async () => { try { await caches.delete(STORE); } catch {} localStorage.removeItem('tl_recent'); history.replaceState(null, '', '#'); showLock(); };
$('fresh').onclick = () => start(true);

// ── Danh mục ────────────────────────────────────────────────
const GROUPS = [['', 'Tất cả'], ['CSU', 'CSU'], ['AB', 'MĐPĐ A-B'], ['C', 'MĐPĐ C'], ['CHS', 'CHS BC04-BC12'], ['CC', 'Cầu cảng BC01-BC03'], ['K', 'Khác']];
const GNAME = Object.fromEntries(GROUPS);
const group = p => p.startsWith('Cầu cảng/CSU') ? 'CSU' : p.startsWith('Cầu cảng') ? 'CC' : p.startsWith('CHS') ? 'CHS' : p.startsWith('MĐPĐ A-B') ? 'AB' : p.startsWith('MĐPĐ C') ? 'C' : 'K';
const FAULT_G = { 'CSU': 'CSU', 'MĐPĐ': 'AB', 'MĐPĐ Cảng': 'C', 'CHS': 'CHS' };
const KIND = { pdf: 'pdf', gdoc: 'doc', doc: 'doc', docx: 'doc', xls: 'xls', xlsx: 'xls', xlsm: 'xls', dwg: 'dwg' };
let files = [], byId = {}, byPath = {}, faults = [], drawings = [], cur = '';

function script(src) {
  return new Promise((ok, no) => {
    if (document.querySelector(`script[src="${src}"]`)?.dataset.ok) return ok();
    const s = el('script'); s.src = src; s.onload = () => { s.dataset.ok = 1; ok(); }; s.onerror = () => { s.remove(); no(new Error('Không tải được bộ đọc file. Kiểm tra mạng rồi thử lại.')); };
    document.head.append(s);
  });
}

async function start(fresh) {
  $('home').hidden = false;
  $('res').innerHTML = '<div class="none"><div class="spin"></div>Đang tải danh mục tài liệu. Lần đầu có thể mất nửa phút.</div>';
  try {
    // Danh mục giữ trên máy: hiện ngay bản đã lưu, lấy bản mới ở nền cho lần mở sau
    const getList = async () => { const d = await call({ op: 'list', fresh }); try { await (await caches.open(STORE)).put('/_tl/list', new Response(JSON.stringify(d))); } catch {} return d; };
    let d = null;
    if (!fresh) try { d = await (await (await caches.open(STORE)).match('/_tl/list'))?.json(); } catch {}
    if (d) getList().catch(() => {}); else d = await getList();
    byId = {}; byPath = {};
    files = d.files.map(([id, name, dir, size, time, gtype]) => {
      const path = (d.dirs[dir] ? d.dirs[dir] + '/' : '').normalize('NFC') + name.normalize('NFC');
      const ext = gtype ? 'gdoc' : (name.match(/\.([a-z0-9]+)$/i)?.[1] || '').toLowerCase();
      const f = { id, name: name.normalize('NFC'), path, dir: d.dirs[dir].normalize('NFC'), size, time, ext, g: group(path), title: '', kind: '' };
      byId[id] = f; byPath[path] = f; if (gtype) byPath[path + '.gdoc'] = f;
      return f;
    });
    await readIndex();
    files.forEach(f => { f.s = fold(f.title + ' ' + f.path + ' ' + f.kind + ' ' + GNAME[f.g]); });
    $('stat').textContent = files.length + ' tài liệu, danh sách lấy lúc ' + new Date(d.time).toLocaleString('vi-VN', { hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' });
    draw(); route();
  } catch (err) {
    if (!$('lock').hidden) return;
    $('res').replaceChildren(Object.assign(el('div', 'none', err.message)));
  }
}

// Link trong file Excel ghi theo đường dẫn thư mục (có chỗ mã hóa %23…)
function resolve(p) {
  if (!p) return null;
  p = String(p).replace(/&amp;/g, '&').replace(/\\/g, '/').replace(/^\.\//, '');
  // SheetJS trả link dưới dạng byte UTF-8 chưa giải mã
  if (!/[^\0-\xff]/.test(p)) try { p = new TextDecoder('utf-8', { fatal: true }).decode(Uint8Array.from(p, c => c.charCodeAt(0))); } catch {}
  let d = p; try { d = decodeURIComponent(p); } catch {}
  return byPath[p.normalize('NFC')] || byPath[d.normalize('NFC')] || null;
}
async function readIndex() {
  faults = []; drawings = [];
  const f = byPath[INDEX]; if (!f) return;
  await script('/vendor/xlsx.full.min.js');
  const wb = XLSX.read((await getFile(f)).bytes, { type: 'array' });
  const rows = name => {
    const ws = wb.Sheets[Object.keys(wb.Sheets).find(n => n.normalize('NFC') === name)]; if (!ws) return [];
    const R = XLSX.utils.decode_range(ws['!ref']), out = [];
    for (let r = 1; r <= R.e.r; r++) out.push(Array.from({ length: R.e.c + 1 }, (_, c) => {
      const x = ws[XLSX.utils.encode_cell({ r, c })];
      return { v: x && x.v != null ? String(x.w ?? x.v).trim().normalize('NFC') : '', l: x?.l?.Target || '' };
    }));
    return out;
  };
  for (const c of rows('Tất cả tài liệu')) {
    const x = resolve(c[3]?.l) || resolve(c[3]?.v); if (!x) continue;
    x.kind = c[1].v === 'Bổ sung từ OneDrive' ? '' : c[1].v;
    if (c[2].v && fold(c[2].v) !== fold(x.name.replace(/\.[^.]+$/, ''))) x.title = c[2].v;
  }
  for (const c of rows('Trang bản vẽ')) {
    const x = resolve(c[4]?.l); if (!x || !+c[1].v) continue;
    const d = { f: x, a: +c[1].v, b: +c[2].v || +c[1].v, t: c[3].v, g: FAULT_G[c[0].v] || x.g };
    d.s = fold(d.t + ' ' + GNAME[d.g]); drawings.push(d); (x.toc ||= []).push(d);
  }
  for (const c of rows('Xử lý sự cố')) {
    if (!c[1].v) continue;
    const m = { g: FAULT_G[c[0].v] || 'K', t: c[1].v, blocks: c.slice(2, 7).filter(x => x.v).map(x => ({ t: x.v, f: resolve(x.l) })), dw: resolve(c[7].l), dn: c[7].v, pages: [] };
    for (const [, a, b, note] of c[8].v.matchAll(/(\d+)(?:\s*-\s*(\d+))?(?:\s*\(([^)]*)\))?/g)) m.pages.push({ a: +a, b: +(b || a), note });
    m.s = fold([m.t, GNAME[m.g], m.dn, ...m.blocks.map(b => b.t)].join(' ')); faults.push(m);
  }
}

// ── Vẽ trang tra cứu ────────────────────────────────────────
let words = [];
function hi(node, text) { // tô các từ khóa, không phân biệt dấu
  if (!words.length) { node.textContent = text; return node; }
  const map = []; let f = '';
  [...text].reduce((p, ch) => { for (const c of fold(ch)) { f += c; map.push([p, p + ch.length]); } return p + ch.length; }, 0);
  const on = new Array(text.length).fill(false);
  for (const w of words) for (let i = f.indexOf(w); i >= 0; i = f.indexOf(w, i + 1)) for (let k = i; k < i + w.length; k++) for (let z = map[k][0]; z < map[k][1]; z++) on[z] = true;
  for (let i = 0; i < text.length;) { let j = i; while (j < text.length && on[j] === on[i]) j++; const t = text.slice(i, j); node.append(on[i] ? el('mark', '', t) : t); i = j; }
  return node;
}
const size = n => n > 1048576 ? (n / 1048576).toFixed(1).replace('.', ',') + ' MB' : n ? Math.max(1, Math.round(n / 1024)) + ' KB' : '';
function open(f, page) { location.hash = '#/f/' + f.id + (page ? '/' + page : ''); }

function fileRow(f) {
  const r = el('button', 'row'), t = el('div', 't');
  r.append(el('span', 'ic ' + (KIND[f.ext] || ''), (f.ext || 'file').slice(0, 5).toUpperCase()), t, el('span', 'sz', size(f.size)));
  t.append(hi(el('b'), f.title || f.name.replace(/\.[^.]+$/, '')), hi(el('span', 's'), (f.title ? f.name + '  ·  ' : '') + (f.dir || 'Thư mục gốc').replace(/\//g, ' › ')));
  r.onclick = () => open(f); return r;
}
function pageRow(d) {
  const r = el('button', 'row'), t = el('div', 't');
  r.append(el('span', 'ic pg', 'Tr.' + d.a), t);
  t.append(hi(el('b'), d.t), el('span', 's', GNAME[d.g] + '  ·  ' + (d.b > d.a ? 'trang ' + d.a + '–' + d.b : 'trang ' + d.a) + '  ·  ' + d.f.name));
  r.onclick = () => open(d.f, d.a); return r;
}
function faultCard(m) {
  const c = el('div', 'fault'), h = el('h3');
  h.append(el('span', 'tag', GNAME[m.g])); h.append(hi(el('span'), m.t)); c.append(h);
  if (m.blocks.length) {
    const b = el('div', 'btns');
    m.blocks.forEach(x => { const k = hi(el(x.f ? 'button' : 'span', 'b'), x.t); if (x.f) k.onclick = () => open(x.f); b.append(k); });
    c.append(el('div', 'lb', 'Khối PLC'), b);
  }
  if (m.dw) {
    const b = el('div', 'btns');
    if (!m.pages.length) { const k = el('button', 'b pg', m.dn.replace(/\.pdf$/i, '')); k.onclick = () => open(m.dw); b.append(k); }
    m.pages.forEach(p => { const k = el('button', 'b pg', p.b > p.a ? p.a + '–' + p.b : p.a); if (p.note) k.append(' ', el('i', '', p.note)); k.onclick = () => open(m.dw, p.a); b.append(k); });
    c.append(el('div', 'lb', m.pages.length ? 'Trang bản vẽ điện' : 'Bản vẽ điện'), b);
  }
  return c;
}
function section(title, n, node) { const h = el('h2', '', title); if (n != null) h.append(el('small', '', n)); $('res').append(h, node); }
function list(items, row, step = 30) { // hiện dần để trang nhẹ
  const box = el('div', 'list'); let at = 0;
  const more = el('button', 'more'), add = () => { more.remove(); items.slice(at, at += step).forEach(x => box.append(row(x))); if (at < items.length) { more.textContent = 'Xem thêm ' + Math.min(100, items.length - at) + ' / còn ' + (items.length - at); step = 100; box.append(more); } };
  more.onclick = add; add(); return box;
}
const inG = x => !cur || x.g === cur;

function draw() {
  $('chips').replaceChildren(...GROUPS.filter(([g]) => !g || files.some(f => f.g === g)).map(([g, n]) => {
    const b = el('button', 'chip' + (g === cur ? ' on' : ''), n); b.append(el('small', '', g ? files.filter(f => f.g === g).length : files.length));
    b.setAttribute('aria-pressed', g === cur); b.onclick = () => { cur = g; draw(); }; return b;
  }));
  $('res').replaceChildren();
  words = fold($('q').value).split(/\s+/).filter(Boolean);
  if (words.length) {
    const ok = x => inG(x) && words.every(w => x.s.includes(w));
    const A = faults.filter(ok), B = drawings.filter(ok), full = words.join(' ');
    const rank = f => { const n = fold(f.name.replace(/\.[^.]+$/, '')), t = fold(f.title); return n === full ? 0 : n.startsWith(full) || t.startsWith(full) ? 1 : (n + ' ' + t).includes(full) ? 2 : 3; };
    const C = files.filter(ok).map(f => [rank(f), f]).sort((a, b) => a[0] - b[0]).map(x => x[1]);
    if (A.length) { const g = el('div', 'grid'); g.append(...A.map(faultCard)); section('Xử lý sự cố', A.length, g); }
    if (B.length) section('Trang bản vẽ', B.length, list(B, pageRow, 8));
    if (C.length) section('Tài liệu', C.length, list(C, fileRow));
    if (!A.length && !B.length && !C.length) $('res').append(el('div', 'none', 'Không thấy tài liệu nào khớp với "' + $('q').value.trim() + '"' + (cur ? ' trong ' + GNAME[cur] : '') + '. Thử ít từ hơn.'));
    return;
  }
  const rec = JSON.parse(localStorage.getItem('tl_recent') || '[]').map(id => byId[id]).filter(f => f && inG(f)).slice(0, 5);
  if (rec.length) section('Vừa mở', null, list(rec, fileRow));
  const A = faults.filter(inG);
  if (A.length) {
    const g = el('div', 'grid'), n = cur ? 99 : 6; g.append(...A.slice(0, n).map(faultCard)); section('Xử lý sự cố', A.length, g);
    if (A.length > n) { const b = el('button', 'more', 'Xem đủ ' + A.length + ' tình huống'); b.style.borderTop = 0; b.onclick = () => { g.append(...A.slice(n).map(faultCard)); b.remove(); }; $('res').append(b); }
  }
  // Gom theo thư mục: máy › thư mục con
  const G = new Map();
  files.filter(inG).forEach(f => {
    const root = { CSU: 2, CC: f.dir.split('/')[1] ? 2 : 1 }[f.g] || 1, sub = (f.dir.split('/')[root] || '').replace(/^\d+[_. ]*/, '');
    const k = f.g === 'K' ? (f.dir.split('/')[0] || 'Mục lục chung').replace(/^00_BO_SUNG_ONEDRIVE_CHUA_PHAN_CUM$/, 'Chưa phân cụm') : GNAME[f.g] + ' › ' + (sub || 'Tài liệu chung');
    if (!G.has(k)) G.set(k, []); G.get(k).push(f);
  });
  const box = el('div'); section('Theo thư mục', null, box);
  const order = GROUPS.map(g => g[0]);
  [...G].sort((a, b) => order.indexOf(a[1][0].g) - order.indexOf(b[1][0].g) || a[0].localeCompare(b[0], 'vi')).forEach(([k, v]) => {
    const d = el('details'), s = el('summary', '', cur && cur !== 'K' ? k.split(' › ')[1] : k); s.append(el('small', '', v.length + ' file')); d.append(s);
    d.ontoggle = () => { if (d.open && d.children.length < 2) d.append(list(v.sort((a, b) => a.path.localeCompare(b.path, 'vi', { numeric: true })), fileRow)); };
    box.append(d);
  });
}
let qT; $('q').oninput = () => { clearTimeout(qT); qT = setTimeout(draw, 120); };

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
  if (files.length && !$('home').hidden) { const y = scrollY; draw(); scrollTo(0, y); }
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
  stage.style.display = 'grid'; stage.className = '';
  const w = el('div', 'msg'); w.append(el('div', 'spin'), el('div', '', 'Đang mở ' + (size(f.size) || 'tài liệu') + (f.size > 3e6 ? '. Lần đầu hơi lâu, lần sau hiện ngay.' : '…'))); stage.replaceChildren(w);
  try {
    const { pdf, bytes } = await getFile(f); if (me !== job) return;
    const rec = JSON.parse(localStorage.getItem('tl_recent') || '[]').filter(x => x !== f.id); rec.unshift(f.id); localStorage.setItem('tl_recent', JSON.stringify(rec.slice(0, 10)));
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

// ── Khởi động ───────────────────────────────────────────────
(async () => {
  try { API = (await (await fetch('/config.json?_=' + Date.now())).json()).tl?.api || ''; } catch {}
  if (token && API) start(); else { showLock(); if (!API) $('le').textContent = 'Kho tài liệu chưa được kết nối.'; }
})();
