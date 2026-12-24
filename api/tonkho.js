// Đọc sheet "Tồn kho" từ file Excel chia sẻ trên OneDrive (chỉ xem) và trả về JSON.
// OneDrive không cho trình duyệt đọc trực tiếp từ web khác nên phải đọc ở phía máy chủ.
// Không dùng thư viện ngoài: file .xlsx là file zip chứa XML.
const zlib = require('zlib');

const LINK = 'https://1drv.ms/x/c/ed48c1c4743ef8ef/IQCrSKlb0d28RIq2NcOs7xxQAd0JTbzrm8-iBNW2aJgj2aQ?e=fM12UA&download=1';
const SHEET = 'Tồn kho';
const COLS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K']; // TT … Nơi để

// Tải file, tự theo chuyển hướng và giữ cookie (OneDrive cần cookie giữa các bước)
async function download(url) {
  const jar = {};
  for (let i = 0; i < 8; i++) {
    const r = await fetch(url, {
      redirect: 'manual',
      signal: AbortSignal.timeout(25000),
      headers: {
        'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)',
        Cookie: Object.entries(jar).map(([k, v]) => k + '=' + v).join('; ')
      }
    });
    for (const c of r.headers.getSetCookie()) {
      const m = c.match(/^([^=]+)=([^;]*)/);
      if (m) jar[m[1]] = m[2];
    }
    if (r.status >= 300 && r.status < 400) {
      const next = new URL(r.headers.get('location'), url);
      if (next.protocol !== 'https:' || !/(^|\.)(1drv\.ms|live\.com)$/.test(next.hostname)) throw new Error('OneDrive chuyển hướng lạ: ' + next.hostname);
      url = next.href;
      continue;
    }
    const buf = Buffer.from(await r.arrayBuffer());
    if (!r.ok || buf.readUInt32LE(0) !== 0x04034b50) throw new Error('OneDrive không trả về file Excel (mã ' + r.status + ')');
    return buf;
  }
  throw new Error('OneDrive chuyển hướng quá nhiều lần');
}

function openZip(buf) {
  let p = buf.length - 22;
  while (p >= 0 && buf.readUInt32LE(p) !== 0x06054b50) p--;
  if (p < 0) throw new Error('File Excel bị hỏng');
  const files = {}, n = buf.readUInt16LE(p + 10);
  let o = buf.readUInt32LE(p + 16);
  for (let i = 0; i < n; i++) {
    const nl = buf.readUInt16LE(o + 28);
    files[buf.toString('utf8', o + 46, o + 46 + nl)] = { method: buf.readUInt16LE(o + 10), size: buf.readUInt32LE(o + 20), at: buf.readUInt32LE(o + 42) };
    o += 46 + nl + buf.readUInt16LE(o + 30) + buf.readUInt16LE(o + 32);
  }
  return name => {
    const f = files[name];
    if (!f) return '';
    const s = f.at + 30 + buf.readUInt16LE(f.at + 26) + buf.readUInt16LE(f.at + 28), d = buf.subarray(s, s + f.size);
    return (f.method ? zlib.inflateRawSync(d) : d).toString('utf8');
  };
}

const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
const unesc = s => s.replace(/&(#x?[\da-f]+|\w+);/gi, (m, e) =>
  e[0] === '#' ? String.fromCodePoint(/^#x/i.test(e) ? parseInt(e.slice(2), 16) : +e.slice(1)) : ENT[e] ?? m);
const texts = x => unesc([...x.replace(/<rPh[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?: [^>]*)?>([\s\S]*?)<\/t>/g)].map(m => m[1]).join(''));

function parse(buf) {
  const read = openZip(buf);
  const sheet = [...read('xl/workbook.xml').matchAll(/<sheet [^>]*>/g)].map(m => m[0])
    .find(t => unesc(t.match(/ name="([^"]*)"/)[1]).normalize('NFC').trim() === SHEET);
  if (!sheet) throw new Error('Không thấy sheet "' + SHEET + '"');
  const rid = sheet.match(/ r:id="([^"]*)"/)[1];
  const rel = [...read('xl/_rels/workbook.xml.rels').matchAll(/<Relationship [^>]*>/g)].map(m => m[0]).find(t => t.includes(` Id="${rid}"`));
  const target = rel.match(/ Target="([^"]*)"/)[1];
  const xml = read(target[0] === '/' ? target.slice(1) : 'xl/' + target);
  const ss = [...read('xl/sharedStrings.xml').matchAll(/<si>([\s\S]*?)<\/si>|<si\/>/g)].map(m => texts(m[1] || ''));
  const rows = [];
  for (const [, body] of xml.matchAll(/<row [^>]*?(?<!\/)>([\s\S]*?)<\/row>/g)) {
    const row = COLS.map(() => '');
    for (const [, attr, inner] of body.matchAll(/<c ([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const i = COLS.indexOf(attr.match(/r="([A-Z]+)/)[1]);
      if (i < 0 || !inner) continue;
      const t = attr.match(/ t="(\w+)"/)?.[1], v = inner.match(/<v(?: [^>]*)?>([\s\S]*?)<\/v>/)?.[1];
      row[i] = t === 's' ? ss[+v] : t === 'inlineStr' ? texts(inner) : v == null ? '' :
        t ? unesc(v) : String(Math.round(+v * 100) / 100).replace('.', ',');
      row[i] = row[i].trim();
    }
    if (/^[1-9]\d*$/.test(row[4]) && (row[1] || row[2])) rows.push(row); // dòng công thức trống có kho = 0
  }
  if (!rows.length) throw new Error('Sheet "' + SHEET + '" không có dữ liệu');
  return { modified: read('docProps/core.xml').match(/<dcterms:modified[^>]*>([^<]*)</)?.[1] || '', rows };
}

module.exports = async (req, res) => {
  try {
    const data = parse(await download(LINK).catch(() => download(LINK))) /* rớt mạng thì thử lại một lần */;
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Cache-Control', 'public, max-age=0, s-maxage=300, stale-while-revalidate=300'); // số liệu trễ tối đa khoảng 10 phút
    res.statusCode = 200;
    res.end(JSON.stringify(data));
  } catch (e) {
    console.error(e);
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    res.setHeader('Cache-Control', 'no-store');
    res.statusCode = 502;
    res.end(JSON.stringify({ error: e.message }));
  }
};
module.exports.config = { maxDuration: 60 };
