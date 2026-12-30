// Trang Scan BBKT: tìm và đọc biên bản kiểm tra ngay trên web.
// bbkt.html = BBKT điện (OneDrive của PXSCĐ), bbkt.html?kho=co = BBKT cơ (SharePoint). Dữ liệu qua /api/bbkt, chỉ xem.
'use strict';
const CO = new URLSearchParams(location.search).get('kho') === 'co', K = CO ? 'bbktco_' : 'bbkt_';
const STORE = CO ? 'scsc-bbktco' : 'scsc-bbkt', RECENT = K + 'recent', token = 'x', NAME = CO ? 'BBKT cơ' : 'BBKT điện', PART = 4000000;
const DEPTS = [['NL', 'Nhiên liệu'], ['VH', 'Vận hành'], ['H', 'Hóa'], ['', 'Tất cả']], DNAME = Object.fromEntries(DEPTS);
const CODE = { NL: 'NL-VT4', VH: 'VH-VT4', H: 'PXH-VT4' };
let docs = [], byId = {}, loadedAt = '', dept = localStorage.getItem(K + 'dept') ?? 'NL';

async function api(q) {
  let r, j;
  try { r = await fetch('/api/bbkt' + (CO ? '?kho=co' + q.replace('?', '&') : q)); } catch { throw new Error('Không có mạng. Kiểm tra kết nối rồi thử lại.'); }
  try { j = await r.json(); } catch { throw new Error('Máy chủ chưa trả lời. Đợi một lát rồi thử lại.'); }
  if (j.error) throw new Error('Chưa đọc được thư mục biên bản: ' + j.error);
  return j;
}
// BBKT cơ: tải từng phần 4 MB qua máy chủ của web rồi ghép lại
async function parts(f) {
  const n = Math.max(1, Math.ceil(f.size / PART)), out = new Uint8Array(f.size); let i = 0;
  const work = async () => {
    while (i < n) {
      const p = i++; let r;
      try { r = await fetch('/api/bbkt?kho=co&id=' + f.id + '&p=' + p + '&v=' + f.size); } catch { throw new Error('Tải file bị ngắt. Thử lại.'); }
      if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || 'Không tải được file (mã ' + r.status + ').');
      if (+r.headers.get('X-Size') !== f.size) throw new Error('File vừa được thay trên SharePoint. Bấm "Cập nhật danh sách" rồi mở lại.');
      out.set(new Uint8Array(await r.arrayBuffer()), p * PART);
    }
  };
  await Promise.all([work(), work(), work()]); return out;
}
async function direct(f) {
  const { url } = await api('?id=' + f.id); let r;
  try { r = await fetch(url); } catch { throw new Error('Tải file từ OneDrive bị ngắt. Thử lại.'); }
  if (!r.ok) throw new Error('OneDrive không trả về file (mã ' + r.status + ').');
  return new Uint8Array(await r.arrayBuffer());
}
// File đã mở được giữ trên máy, tối đa 60 file gần nhất
async function getFile(f) {
  const key = '/_bbkt/' + f.id + '?' + f.size; let store = null;
  try { store = await caches.open(STORE); const hit = await store.match(key); if (hit) return { pdf: f.ext === 'pdf', bytes: new Uint8Array(await hit.arrayBuffer()) }; } catch {}
  const bytes = await (CO ? parts(f) : direct(f));
  try {
    if (bytes.length < 3e7) await store?.put(key, new Response(bytes));
    const old = (await store.keys()).filter(k => k.url.includes('/_bbkt/')); for (const k of old.slice(0, Math.max(0, old.length - 60))) await store.delete(k);
  } catch {}
  return { pdf: f.ext === 'pdf', bytes };
}

// ── Danh sách ───────────────────────────────────────────────
const state = s => !s ? '' : /^da ky/.test(fold(s)) ? 's' : /huy/.test(fold(s)) ? 'x' : 'w';
function take(d) {
  loadedAt = d.time; byId = {};
  docs = d.docs.map(x => {
    x.d ||= ''; x.y ||= 0; x.m ||= 0;
    x.no = x.n ? (x.m && x.y < 2022 ? [x.n, String(x.m).padStart(2, '0'), x.y].join('/') : x.n + '/' + x.y + (CODE[x.d] ? '/' + CODE[x.d] : '')) : '';
    x.k0 = state(x.s);
    x.files = x.f.map(([id, name, size, di]) => {
      const ext = (name.match(/\.([a-z0-9]+)$/i)?.[1] || '').toLowerCase();
      return byId[id] = { id, name, size, ext, dir: NAME + '/' + d.dirs[di], doc: x };
    }).sort((a, b) => (b.ext === 'pdf') - (a.ext === 'pdf'));
    x.title = x.t || (x.no ? '' : x.files[0].name.replace(/\.[^.]+$/, ''));
    x.files.forEach(f => { f.parts = x.files; f.title = (x.no ? 'BBKT ' + x.no : '') + (x.no && x.title ? ' · ' : '') + x.title; });
    x.q = fold([x.title, x.no, x.n && x.n + '-' + x.y, x.p, x.g, x.day, x.k, DNAME[x.d], ...x.files.map(f => f.name + ' ' + f.dir.split('/').slice(3).join(' '))].filter(Boolean).join(' '));
    return x;
  });
  const N = x => parseInt(x.n) || 0;
  docs.sort((a, b) => b.y - a.y || (a.y < 2022 ? b.m - a.m : 0) || !!b.n - !!a.n || N(b) - N(a));
  const yr = $('yr'), keep = yr.value || localStorage.getItem(K + 'year') || '';
  yr.replaceChildren(new Option('Mọi năm', ''), ...[...new Set(docs.map(x => x.y))].map(y => new Option('Năm ' + y, y)));
  yr.value = [...yr.options].some(o => o.value === keep) ? keep : '';
  $('stat').textContent = docs.length.toLocaleString('vi-VN') + ' biên bản, danh sách lấy lúc ' + new Date(d.time).toLocaleString('vi-VN', { hour: '2-digit', minute: '2-digit', day: '2-digit', month: '2-digit' }) + (d.warn ? '. ' + d.warn : '');
}
async function start(fresh) {
  const store = await caches.open(STORE).catch(() => null);
  const load = async () => { const d = await api(fresh ? '?moi=' + Date.now() : ''); try { await store?.put('/_list', new Response(JSON.stringify(d))); } catch {} return d; };
  const right = d => d && (d.kho || 'dien') === (CO ? 'co' : 'dien') ? d : null; // tránh hiện nhầm kho
  let old = null;
  if (!fresh) try { old = right(await (await store.match('/_list'))?.json()); } catch {}
  if (old) { take(old); draw(); route(); } // hiện ngay bản đã lưu, lấy bản mới ở nền
  else $('res').innerHTML = '<div class="none"><div class="spin"></div>Đang đọc danh sách biên bản. Lần đầu có thể mất nửa phút.</div>';
  try {
    const d = right(await load()); if (!d) throw new Error('Máy chủ đang cập nhật. Đợi một phút rồi thử lại.');
    if (d.time === loadedAt) return;
    if (!$('view').hidden) return; // đang đọc dở thì để lần mở sau
    take(d); draw(); if (!old) route();
  } catch (err) {
    if (old) return;
    const n = el('div', 'none', err.message), b = el('button', 'more', 'Thử lại'); b.style.borderTop = 0; b.onclick = () => start(); $('res').replaceChildren(n, b);
  }
}
$('fresh').onclick = async () => { $('fresh').disabled = true; $('fresh').textContent = 'Đang cập nhật…'; $('sum').textContent = ''; await start(true); $('fresh').disabled = false; $('fresh').textContent = 'Cập nhật danh sách'; };

function row(x) {
  const r = el(x.files.length ? 'button' : 'div', 'bb' + (x.files.length ? '' : ' off')), no = el('div', 'no' + (x.n ? '' : ' f')), t = el('div');
  no.append(hi(el('b'), x.n || (x.files[0]?.ext || '').toUpperCase()), el('span', '', x.m && x.y < 2022 ? 'T' + x.m + '/' + x.y : x.y || ''));
  const h = el('h3', x.title ? '' : 'nt'); x.title ? hi(h, x.title) : h.append('Biên bản kiểm tra số ', hi(el('span'), x.no)); t.append(h);
  const m = el('div', 'meta'), add = (a, b) => { const s = el('span', '', a); if (b) s.append(' ', hi(el('b'), b)); m.append(s); };
  if (!dept && x.d) add(DNAME[x.d]);
  if (x.day) add('Ngày', x.day);
  if (/^S?[1-9]/i.test(x.u || '')) add('Tổ máy', x.u.replace(/^S/i, ''));
  if (x.p) add('PMIS', x.p);
  if (x.g) add('Tổ', x.g);
  if (x.files.length > 1) add(x.files.length + ' bản scan');
  if (x.k) add('Ghi chú:', x.k);
  if (!x.files.length) add('Có trong sổ, chưa có bản scan');
  if (m.firstChild) t.append(m);
  r.append(no, t); if (x.k0) r.append(el('span', 'st ' + x.k0, x.k0 === 's' ? 'Đã ký' : x.k0 === 'x' ? 'Đã hủy' : x.s.replace(/ BBKT$/, '')));
  if (x.files.length) r.onclick = () => open(x.files[0]);
  return r;
}
function draw() {
  const raw = $('q').value.trim(), y = $('yr').value, st = $('st').value;
  words = fold(raw).split(/\s+/).filter(Boolean);
  const num = raw.match(/^0*(\d{1,4})(?:\s*[\/.-]\s*(\d{4}))?$/); // gõ số biên bản: chỉ khớp đúng số
  const hit = x => (!y || x.y === +y) && (!st || (st === 'n' ? !x.files.length : x.k0 === st)) &&
    (!words.length || (num ? (x.n ? parseInt(x.n) === +num[1] : new RegExp('(^|\\D)' + num[1] + '(\\D|$)').test(x.title)) && (!num[2] || x.y === +num[2]) : words.every(w => w.length > 1 ? x.q.includes(w) : (' ' + x.q + ' ').search('[^a-z0-9]' + w.replace(/\W/, '\\$&') + '[^a-z0-9]') >= 0)));
  if (num) words = [num[1]];
  const all = docs.filter(hit), A = all.filter(x => !dept || x.d === dept);
  $('chips').replaceChildren(...DEPTS.map(([g, n]) => {
    const b = el('button', 'chip' + (g === dept ? ' on' : ''), n); b.append(el('small', '', (g ? all.filter(x => x.d === g).length : all.length).toLocaleString('vi-VN')));
    b.setAttribute('aria-pressed', g === dept); b.onclick = () => { dept = g; localStorage.setItem(K + 'dept', g); draw(); }; return b;
  }));
  $('yr').classList.toggle('on', !!y); $('st').classList.toggle('on', !!st);
  const S = $('sum'); S.replaceChildren();
  const wait = A.filter(x => x.k0 === 'w').length;
  if (raw || y || st) { S.append(A.length.toLocaleString('vi-VN') + ' biên bản khớp. '); const c = el('button', '', 'Bỏ lọc'); c.onclick = () => { $('q').value = $('yr').value = $('st').value = ''; localStorage.removeItem(K + 'year'); draw(); }; S.append(c); }
  else if (wait) { S.append('Còn ' + wait + ' biên bản chưa ký xong. '); const c = el('button', '', 'Xem các biên bản này'); c.onclick = () => { $('st').value = 'w'; draw(); }; S.append(c); }
  $('res').replaceChildren();
  if (!A.length) {
    const n = el('div', 'none', raw ? 'Không thấy biên bản nào khớp với "' + raw + '"' + (dept ? ' ở ' + DNAME[dept] : '') + '.' : 'Không có biên bản nào.');
    $('res').append(n);
    if (dept && all.length) { const b = el('button', 'more', 'Có ' + all.length + ' biên bản ở phân xưởng khác. Xem tất cả'); b.style.borderTop = 0; b.onclick = () => { dept = ''; draw(); }; $('res').append(b); }
    return;
  }
  if (!raw && !y && !st) {
    const rec = [...new Set(JSON.parse(localStorage.getItem(RECENT) || '[]').map(id => byId[id]?.doc))].filter(x => x && (!dept || x.d === dept)).slice(0, 3);
    if (rec.length) { $('res').append(el('h2', '', 'Vừa mở'), list(rec, row)); }
  }
  const G = new Map(); A.forEach(x => { if (!G.has(x.y)) G.set(x.y, []); G.get(x.y).push(x); });
  const few = A.length <= 60;
  [...G].forEach(([k, v], i) => {
    const h = el('h2', '', k ? 'Năm ' + k : 'Chưa rõ năm'); h.append(el('small', '', v.length.toLocaleString('vi-VN') + ' biên bản'));
    $('res').append(h, list(v, row, few ? 60 : i ? 8 : 30));
  });
}
function onClose() {} // giữ nguyên danh sách và vị trí đang xem
let qT; $('q').oninput = () => { clearTimeout(qT); qT = setTimeout(draw, 150); };
$('yr').onchange = () => { localStorage.setItem(K + 'year', $('yr').value); draw(); }; $('st').onchange = draw;
document.title = 'Scan ' + NAME; $('st').hidden = CO; // BBKT cơ không có sổ theo dõi ký
if (CO) $('q').placeholder = 'Tìm thiết bị, nội dung, số biên bản (vd 1601/2026)…';
start();
