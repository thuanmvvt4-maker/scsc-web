// Trang Tài liệu kỹ thuật: tra cứu và đọc bản vẽ ngay trên web.
// Dữ liệu lấy từ Apps Script (config.json → tl.api), thư mục Drive riêng tư, phải có mật khẩu.
'use strict';
const STORE = 'scsc-tl', INDEX = '00_TRA_CUU_DIEN.xlsx', RECENT = 'tl_recent';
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

function onClose() { if (files.length && !$('home').hidden) { const y = scrollY; draw(); scrollTo(0, y); } }

// ── Khởi động ───────────────────────────────────────────────
(async () => {
  try { API = (await (await fetch('/config.json?_=' + Date.now())).json()).tl?.api || ''; } catch {}
  if (token && API) start(); else { showLock(); if (!API) $('le').textContent = 'Kho tài liệu chưa được kết nối.'; }
})();
