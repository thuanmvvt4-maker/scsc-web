// Đọc các thư mục biên bản kiểm tra chia sẻ trên OneDrive/SharePoint (link ai cũng xem được) để web hiện ngay trong trang.
// ── BBKT điện: OneDrive của PXSCĐ
//   GET /api/bbkt        → danh sách biên bản, ghép nội dung từ sổ "QUẢN LÝ DANH MỤC BBKT NĂM …xlsx"
//   GET /api/bbkt?id=…   → link tải tạm thời của một file (trình duyệt tải thẳng từ OneDrive)
// ── BBKT cơ: SharePoint EVNGENCO3
//   GET /api/bbkt?kho=co             → danh sách biên bản, nội dung lấy từ tên file
//   GET /api/bbkt?kho=co&id=…&p=0…   → nội dung file, mỗi phần PART byte (SharePoint không cho web khác tải thẳng,
//                                      Vercel giới hạn mỗi lần trả 4,5 MB); header X-Size là dung lượng cả file
const LINK = 'https://1drv.ms/f/c/6091196ad18ed3e0/IgDg047RahmRIIBgw5QBAAAAATpSDOf__PMjhCjprEiEf4E?e=xFdL75';
const DRIVE = '6091196AD18ED3E0', API = 'https://my.microsoftpersonalcontent.com/_api/v2.0/';
const APP = '5cbed6ac-a083-4e14-b191-b4ba07653de2'; // mã ứng dụng khách vãng lai của chính trang OneDrive

let session = null; // giữ lại giữa các lần gọi khi máy chủ còn ấm
async function open() {
  if (session && session.exp > Date.now() + 6e4) return session;
  const r = await fetch('https://api-badgerp.svc.ms/v1.0/token', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ appId: APP }), signal: AbortSignal.timeout(15000) });
  const j = await r.json(), headers = { authorization: 'Badger ' + j.token, prefer: 'autoredeem' };
  // Phải mở link chia sẻ trước thì mã khách mới đọc được file bên trong
  const s = await fetch(API + 'shares/u!' + Buffer.from(LINK).toString('base64url') + '/driveitem?$select=id', { headers, signal: AbortSignal.timeout(20000) });
  if (!s.ok) throw new Error('Link OneDrive không mở được (mã ' + s.status + ')');
  return session = { headers, root: (await s.json()).id, exp: Math.min(Date.parse(j.expiryTimeUtc) || 0, Date.now() + 36e5) };
}
async function get(url) {
  for (let k = 0; ; k++) {
    try {
      const r = await fetch(url, { headers: (await open()).headers, signal: AbortSignal.timeout(20000) });
      if (r.ok) return await r.json();
      if (r.status === 401 || r.status === 403) session = null;
      throw Object.assign(new Error('OneDrive báo lỗi ' + r.status), { status: r.status });
    } catch (e) { if (k >= 2 || e.status === 404) throw e; await new Promise(ok => setTimeout(ok, 400 * (k + 1))); }
  }
}
const item = id => API + 'drives/' + DRIVE + '/items/' + DRIVE + '!' + id;

// ── SharePoint (BBKT cơ) ────────────────────────────────────
const CO = 'https://evngenco3pm-my.sharepoint.com/:f:/g/personal/ypn_eps_genco3_vn/IgC9US-QHwKVS5r1pejXjHVyAf6UlXvGGj_hDrG_NHnRtG8?e=tvCvsL';
const SITE = 'https://evngenco3pm-my.sharepoint.com/personal/ypn_eps_genco3_vn', PART = 4000000;
let guest = null; // cookie khách của link chia sẻ
async function openCo() {
  if (guest && guest.exp > Date.now()) return guest;
  const r = await fetch(CO, { redirect: 'manual', headers: { 'user-agent': 'Mozilla/5.0' }, signal: AbortSignal.timeout(15000) });
  const cookie = r.headers.getSetCookie().map(c => c.split(';')[0]).find(c => c.startsWith('FedAuth=')), to = r.headers.get('location');
  const root = to && new URL(to, CO).searchParams.get('id');
  if (!cookie || !root) throw new Error('Link SharePoint không còn mở được, có thể đã tắt chia sẻ');
  return guest = { cookie, root, exp: Date.now() + 18e5 };
}
async function sp(path, headers = {}) {
  for (let k = 0; ; k++) {
    try {
      const r = await fetch(SITE + path, { redirect: 'manual', headers: { cookie: (await openCo()).cookie, ...headers }, signal: AbortSignal.timeout(25000) });
      if (r.ok) return r;
      if (r.status !== 404) guest = null;
      throw Object.assign(new Error('SharePoint báo lỗi ' + r.status), { status: r.status });
    } catch (e) { if (k >= 2 || e.status === 404) throw e; await new Promise(ok => setTimeout(ok, 400 * (k + 1))); }
  }
}
async function walkCo() {
  const files = [], { root } = await openCo(); let level = [root];
  while (level.length) {
    const next = [];
    for (let i = 0; i < level.length; i += 6) await Promise.all(level.slice(i, i + 6).map(async p => {
      const q = "/_api/web/GetFolderByServerRelativePath(decodedurl='" + encodeURIComponent(p.replace(/'/g, "''")) + "')?$select=Name&$expand=Folders,Files&$select=Folders/ServerRelativeUrl,Files/Name,Files/UniqueId,Files/Length";
      const x = await (await sp(q, { accept: 'application/json;odata=nometadata' })).json();
      x.Folders.forEach(y => next.push(y.ServerRelativeUrl));
      x.Files.forEach(y => files.push({ id: y.UniqueId, name: y.Name.normalize('NFC'), dir: p.slice(root.length + 1).normalize('NFC'), size: +y.Length }));
    }));
    level = next;
  }
  return files;
}
async function part(id, p) {
  const r = await sp('/_layouts/15/download.aspx?UniqueId=' + id, { range: 'bytes=' + p * PART + '-' + ((p + 1) * PART - 1) });
  const size = +(r.headers.get('content-range') || '').split('/')[1];
  if (r.status !== 206 || !size) throw new Error('SharePoint không trả về file');
  return { size, body: Buffer.from(await r.arrayBuffer()) };
}

async function walk() {
  const files = [], root = (await open()).root, queue = [[root.split('!')[1], '']];
  let busy = 0;
  await new Promise((done, fail) => {
    const pump = () => {
      if (!queue.length && !busy) return done();
      while (busy < 8 && queue.length) {
        const [id, dir] = queue.shift(); busy++;
        (async () => {
          let u = item(id) + '/children?$top=1000&$select=id,name,size,folder,lastModifiedDateTime';
          while (u) {
            const r = await get(u);
            for (const x of r.value) {
              const i = x.id.split('!')[1], n = x.name.normalize('NFC');
              if (x.folder) queue.push([i, (dir ? dir + '/' : '') + n]); else files.push({ id: i, name: n, dir, size: x.size });
            }
            u = r['@odata.nextLink'];
          }
        })().then(() => { busy--; pump(); }, fail);
      }
    };
    pump();
  });
  return files;
}

// ── Tên file → số, tháng, năm, phân xưởng, nội dung ─────────
const fold = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[đĐ]/g, 'd').toLowerCase();
const DEPT = { pxvh: 'VH', pxnl: 'NL', pxh: 'H' };
function parseName(f) {
  const P = f.dir.split('/'), folderYear = +(P[0].match(/\d{4}/) || 0);
  const o = { d: DEPT[fold(P[1] || '')] || DEPT[fold(P[2] || '')] || '', y: folderYear, m: +(f.dir.match(/th[aá]ng\s*(\d{1,2})/i)?.[1] || 0), n: '', t: '' };
  let s = f.name.replace(/(\.(pdf|docx?|xlsx?|rar))+$/i, '').replace(/^(\d+)\.?\(\d+\)/, '$1').replace(/^(\d+(?:-\s*SCL(?:\s*S\d)?)?)[.\-]\s*(?=(?:PXH|VH|NL)[-. ]VT4)/i, '$1.' + folderYear + '.').trim();
  const m = s.match(/^[\s(]*(?:bbkt\s*)?(\d{1,4})\s*(-\s*SCL(?:\s*S\d)?)?\s*[-._]+\s*(20\d{3}|\d{4}|20\d|\d{1,2})(?:\s*[-._]\s*(\d{4}|\d{2}))?(?!\d)\)?/i);
  if (m) {
    const a = +m[3], b = m[4] ? +m[4] % 100 : -1;
    if (m[3].length === 3 || m[3].length === 5 || a > 2100) o.n = m[1]; // gõ nhầm năm: 206, 20225, 2925
    else if (m[3].length === 4) { if (a > 2015 && a < 2100) { o.n = m[1]; o.y = a; } }
    else if (b >= 15 && a >= 1 && a <= 12) { o.n = m[1]; o.m = a; o.y = 2000 + b; }
    else if (a === folderYear % 100 && folderYear > 2020) { o.n = m[1]; }
    else if (a >= 1 && a <= 12 && folderYear < 2022) { o.n = m[1]; o.m = a; }
    if (o.n) {
      if (m[2]) o.n += '-SCL';
      s = m[4] && m[3].length > 2 ? s.slice(m[0].lastIndexOf(m[4])) : s.slice(m[0].length);
    }
  }
  if (folderYear && (o.y > folderYear + 1 || o.y < folderYear - 1 || o.y > new Date().getFullYear())) o.y = folderYear; // tên file gõ nhầm năm
  if (o.n) o.n = o.n.replace(/^0+(?=\d)/, '');
  s = s.replace(/^[\s\-_.)]*(?:(?:VT4|VT|VH|NL|PXH|PXNL|PXVH|VPXH|H)(?![\p{L}\d])[\s\-_.]*)+/iu, '').replace(/[\s_.]+$/, '');
  s = s.replace(/\s*\(\d{1,2}\)$/, '').replace(/^[\s\-_.)]+/, '').replace(/^B{2,3}KT[\s\-_.:]*/i, '').trim();
  if (/\p{L}{2,}.*\s.*\p{L}{2,}|\p{L}{5,}/u.test(s)) o.t = s[0].toUpperCase() + s.slice(1);
  return o;
}

// ── Sổ danh mục hằng năm ────────────────────────────────────
async function book(f) {
  const u = (await get(item(f.id)))['@content.downloadUrl'];
  const r = await fetch(u, { signal: AbortSignal.timeout(20000) }); if (!r.ok) throw new Error('Không tải được ' + f.name);
  const XLSX = require('../vendor/xlsx.full.min.js'), wb = XLSX.read(Buffer.from(await r.arrayBuffer()), { type: 'buffer' }), out = [], year = parseInt(f.dir) || new Date().getFullYear();
  for (const [sheet, d] of [['PXVH', 'VH'], ['PXNL', 'NL'], ['PXH', 'H']]) {
    const ws = wb.Sheets[sheet]; if (!ws) continue;
    const last = XLSX.utils.decode_range(ws['!ref']).e.r;
    const raw = (r, c) => ws[XLSX.utils.encode_cell({ r, c })], txt = (r, c) => c < 0 ? '' : String(raw(r, c)?.v ?? '').normalize('NFC').replace(/\s+/g, ' ').trim();
    let head = 0; while (head < 6 && !/^số bbkt$/i.test(txt(head, 1))) head++;
    if (head === 6) continue;
    const H = Array.from({ length: 14 }, (_, c) => fold(txt(head, c))), col = re => H.findIndex(h => re.test(h));
    const C = { t: col(/^noi dung/), u: col(/^to may/), p: col(/^ma pmis/), g: col(/^to cong tac/), s: col(/^tinh trang/), k: col(/^ghi chu/) };
    const day = (r, c) => {
      const x = raw(r, c); if (!x) return '';
      if (x.t === 'n' && x.v > 40000) { const q = XLSX.SSF.parse_date_code(x.v); return [q.d, q.m, q.y].map(v => String(v).padStart(2, '0')).join('/'); }
      return String(x.v).match(/\d{1,2}\/\d{1,2}\/\d{4}/)?.[0] || '';
    };
    for (let r = head + 1; r <= last; r++) {
      const m = txt(r, 1).match(/^(\d+)\s*(-\s*SCL)?[^/]*\/\s*(\d{4})/i), t = txt(r, C.t); if (!m || !t) continue;
      const pm = t.match(/^GVTA4[.\d]*\s*:?\s*/i)?.[0] || '';
      out.push({ n: m[1].replace(/^0+(?=\d)/, '') + (m[2] ? '-SCL' : ''), y: Math.abs(+m[3] - year) > 1 || +m[3] > new Date().getFullYear() ? year : +m[3], d, t: t.slice(pm.length) || t, day: day(r, 2), u: txt(r, C.u), p: (txt(r, C.p) + ' ' + pm).match(/GVTA4\.\d+/)?.[0] || '', g: txt(r, C.g), s: txt(r, C.s), k: txt(r, C.k) });
    }
  }
  return out;
}

async function build(kho) {
  const files = await (kho === 'co' ? walkCo() : walk()), docs = new Map(), dirs = [];
  const books = files.filter(f => /^qu[^/]*danh m[^/]*bbkt.*\.xlsx$/i.test(fold(f.name)));
  let warn = '';
  const rows = (await Promise.all(books.map(b => book(b).catch(e => { console.error(e); warn = 'Chưa đọc được sổ danh mục, một số biên bản chỉ hiện số.'; return []; })))).flat();
  for (const f of files) {
    if (books.includes(f) || !f.dir) continue;
    const o = parseName(f); let k = o.n ? [o.d, o.y, o.y < 2022 ? o.m : 0, o.n].join('|') : 'f' + f.id;
    // Trùng số nhưng tên khác hẳn nhau là hai biên bản khác nhau
    const same = docs.get(k); if (same && same.t && o.t && fold(same.t) !== fold(o.t)) k += '|' + fold(o.t);
    let x = docs.get(k); if (!x) docs.set(k, x = { ...o, f: [] });
    x.t ||= o.t; let i = dirs.indexOf(f.dir); if (i < 0) i = dirs.push(f.dir) - 1;
    x.f.push([f.id, f.name, f.size, i]);
  }
  for (const r of rows) {
    const k = [r.d, r.y, 0, r.n].join('|'), hit = [...(docs.has(k) ? [docs.get(k)] : [])];
    if (hit.length) { for (const x of hit) if (!x.s) Object.assign(x, { ...r, f: x.f }); }
    else docs.set(k + '|so', { ...r, m: 0, f: [] }); // có trong sổ, chưa có bản scan
  }
  const list = [...docs.values()];
  list.forEach(x => { x.f.sort((a, b) => a[1].localeCompare(b[1], 'vi', { numeric: true })); for (const k in x) if (x[k] === '' || x[k] === 0) delete x[k]; });
  return { kho: kho === 'co' ? 'co' : 'dien', time: new Date().toISOString(), warn, dirs, docs: list };
}

module.exports = async (req, res) => {
  const send = (code, cache, body) => { res.statusCode = code; res.setHeader('Content-Type', 'application/json; charset=utf-8'); res.setHeader('Cache-Control', cache); res.end(JSON.stringify(body)); };
  try {
    const q = new URL(req.url, 'http://x').searchParams, id = q.get('id'), kho = q.get('kho');
    if (id != null && kho === 'co') {
      const p = +(q.get('p') || 0);
      if (!/^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(id) || !Number.isInteger(p) || p < 0 || p > 50) return send(400, 'no-store', { error: 'Mã file không hợp lệ' });
      const r = await part(id, p);
      res.statusCode = 200; res.setHeader('Content-Type', 'application/octet-stream'); res.setHeader('X-Size', String(r.size)); res.setHeader('X-Content-Type-Options', 'nosniff');
      res.setHeader('Cache-Control', 'public, max-age=0, s-maxage=86400'); return res.end(r.body);
    }
    if (id != null) {
      if (!/^s?[0-9a-f]{1,40}$/i.test(id)) return send(400, 'no-store', { error: 'Mã file không hợp lệ' });
      const url = (await get(item(id)))['@content.downloadUrl'];
      return url ? send(200, 'no-store', { url }) : send(404, 'no-store', { error: 'Không thấy file này' });
    }
    const d = await build(kho);
    send(200, d.warn ? 'no-store' : 'public, max-age=0, s-maxage=900, stale-while-revalidate=86400', d);
  } catch (e) { console.error(e); send(e.status === 404 ? 404 : 502, 'no-store', { error: e.message }); }
};
module.exports.config = { maxDuration: 60 };
