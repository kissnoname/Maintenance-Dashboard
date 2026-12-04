// Maintenance Dashboard - ไม่ต้องติดตั้งแพ็กเกจเพิ่ม (ใช้ Node.js 18+ อย่างเดียว)
// รัน:  node server.js     (ตั้งรหัสผ่านได้: ACCESS_PASSWORD=xxxx node server.js)
const zlib = require('zlib');
const http = require('http'), fs = require('fs'), path = require('path');
const PORT = process.env.PORT || 3000, PASS = process.env.ACCESS_PASSWORD || '';
const DIR = path.join(__dirname, 'data'), FILE = path.join(DIR, 'data.json');
fs.mkdirSync(DIR, { recursive: true });
const has = fs.existsSync(FILE);
let db = has ? JSON.parse(fs.readFileSync(FILE)) : { seq: 0, requests: [], breakdowns: [], plans: [] };
if (has) fs.copyFileSync(FILE, path.join(DIR, `backup-${new Date().toISOString().slice(0, 10)}.json`)); // backup รายวัน
for (const k of ['employees', 'lines', 'machines', 'tools', 'dies', 'bdhist', 'kpimanual', 'training', 'kaizen', 'po', 'forklifts', 'checksheets', 'cslogs', 'cscfg', 'leave', 'ot', 'diepm']) db[k] = db[k] || [];
// ---- log ไฟล์ data/server.log (ไว้ตรวจสอบเมื่อเว็บล่ม/ช้า) ----
const LOGF = path.join(DIR, 'server.log');
const log = (...a) => { try { const t = new Date().toLocaleString('sv-SE'); if (fs.existsSync(LOGF) && fs.statSync(LOGF).size > 1e6) fs.renameSync(LOGF, LOGF + '.old'); fs.appendFileSync(LOGF, t + ' ' + a.join(' ') + '\n'); } catch {} };
process.on('uncaughtException', e => log('UNCAUGHT', e && e.stack || e));      // กันโปรแกรมดับเองจาก error ที่ไม่ได้ดักไว้
process.on('unhandledRejection', e => log('UNHANDLED', e && e.stack || e));
log('START pid', process.pid, 'node', process.version);
// เขียนไฟล์แบบปลอดภัย: เขียน .tmp แล้ว rename; ถ้า Windows ล็อกไฟล์ (Antivirus/Indexer) จะลองใหม่ ไม่ให้โปรแกรมดับ
const save = () => {
  const body = JSON.stringify(db);
  for (let i = 0; i < 3; i++) {
    try { fs.writeFileSync(FILE + '.tmp', body); fs.renameSync(FILE + '.tmp', FILE); return true; }
    catch (e) { log('SAVE retry', i, e.code || e.message); }
  }
  try { fs.writeFileSync(FILE, body); return true; } catch (e) { log('SAVE FAILED', e.code || e.message); return false; }
};
// อนุญาตเฉพาะเครือข่ายภายใน (LAN) เท่านั้น
const priv = ip => { ip = (ip || '').replace('::ffff:', ''); return ip === '::1' || /^(127\.|10\.|192\.168\.|172\.(1[6-9]|2\d|3[01])\.)/.test(ip); };

// ---- อ่านไฟล์ .xlsx รายงาน PBUYORD (ไม่ใช้แพ็กเกจเสริม: zip + XML ด้วย zlib ในตัว Node) ----
function unzip(buf, test) {
  let e = buf.length - 22; while (e >= 0 && buf.readUInt32LE(e) !== 0x06054b50) e--;
  if (e < 0) return null;
  const n = buf.readUInt16LE(e + 10); let p = buf.readUInt32LE(e + 16);
  for (let i = 0; i < n; i++) {
    const m = buf.readUInt16LE(p + 10), cs = buf.readUInt32LE(p + 20), nl = buf.readUInt16LE(p + 28), xl = buf.readUInt16LE(p + 30), cl = buf.readUInt16LE(p + 32), off = buf.readUInt32LE(p + 42);
    if (test(buf.toString('utf8', p + 46, p + 46 + nl))) {
      const lh = off + 30 + buf.readUInt16LE(off + 26) + buf.readUInt16LE(off + 28), d = buf.slice(lh, lh + cs);
      return m === 8 ? zlib.inflateRawSync(d) : d;
    }
    p += 46 + nl + xl + cl;
  }
  return null;
}
const unesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#(\d+);/g, (_, d) => String.fromCharCode(+d)).replace(/&amp;/g, '&');
const tx = b => unesc([...b.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => x[1]).join(''));
function readSheet(buf, sn) {
  const ss = [], sx = unzip(buf, n => n === 'xl/sharedStrings.xml');
  if (sx) for (const m of sx.toString('utf8').matchAll(/<si>([\s\S]*?)<\/si>/g)) ss.push(tx(m[1]));
  const sh = unzip(buf, n => sn ? n === 'xl/worksheets/sheet' + sn + '.xml' : /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
  if (!sh) return [];
  const rows = [];
  for (const rm of sh.toString('utf8').matchAll(/<row\b[^>]*?(?<!\/)>([\s\S]*?)<\/row>/g)) {
    const row = [];
    for (const cm of rm[1].matchAll(/<c r="([A-Z]+)\d+"([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      const col = cm[1].split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1, t = (/ t="(\w+)"/.exec(cm[2]) || [])[1], body = cm[3] || '', v = (/<v>([\s\S]*?)<\/v>/.exec(body) || [])[1];
      row[col] = t === 's' ? ss[+v] : t === 'inlineStr' ? tx(body) : t === 'str' ? unesc(v || '') : v === undefined ? undefined : (isNaN(+v) ? unesc(v) : +v);
    }
    rows.push(row);
  }
  return rows;
}
const xd = n => new Date(Math.round((n - 25569) * 864e5)).toISOString().slice(0, 10);
const r2 = x => Math.round((+x || 0) * 100) / 100;
const str = x => (x == null ? '' : String(x)).replace(/_x[0-9A-Fa-f]{4}_/g, '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').trim(), isNum = x => x !== '' && x != null && !isNaN(+x);
function parsePO(rows) {
  const pos = []; let cur = null;
  for (const r of rows) {
    if (!r || str(r[0]) === 'ลำดับ') continue; // หัวตารางที่ซ้ำตามหน้า
    if (isNum(r[0]) && isNum(r[3]) && /^\d{2}\/\d{6,}/.test(str(r[2]))) {
      cur = { no: str(r[2]), ab: str(r[1]), date: xd(+r[3]), supplierCode: str(r[4]), supplier: str(r[5]), dept: str(r[6]), deptName: str(r[7]), gross: r2(r[8]), discount: parseFloat(str(r[9])) || 0, net: r2(r[10]), vat: r2(r[11]), total: r2(r[12]), pr: str(r[13]), items: [] };
      pos.push(cur);
    } else if (cur && isNum(r[1]) && str(r[3])) {
      cur.items.push({ line: +r[1], code: str(r[3]), name: str(r[4]), remark: str(r[5]), price: +r[6] || 0, qty: +r[8] || 0, unit: str(r[9]), reqDate: isNum(r[14]) ? xd(+r[14]) : '' });
    }
  }
  return pos;
}

// ---- CSV ของ ERP: ข้อความอยู่ใน "..." แต่เครื่องหมาย " ที่เป็นเนื้อหา (เช่น 2") ไม่ได้ถูก escape จึงใช้ตัวอ่านแบบทนทาน ----
function csvParse(t) {
  const R = [], n = t.length; let r = [], i = 0;
  const eol = k => k >= n || t[k] === '\n' || t[k] === '\r';
  while (i < n) {
    let f = '';
    if (t[i] === '"') {
      i++;
      while (i < n) {
        const c = t[i];
        if (c !== '"') { f += c; i++; continue; }
        const a = t[i + 1];
        if (a === '"') { if (t[i + 2] === ',' || eol(i + 2)) { f += '"'; i += 2; break; } f += '"'; i += 2; continue; }
        if (a === ',' || eol(i + 1)) { i++; break; }
        f += '"'; i++;
      }
    } else { while (i < n && t[i] !== ',' && t[i] !== '\n' && t[i] !== '\r') f += t[i++]; }
    r.push(f);
    if (t[i] === ',') { i++; continue; }
    if (t[i] === '\r') i++;
    if (t[i] === '\n') i++;
    R.push(r); r = [];
  }
  if (r.length) R.push(r);
  return R;
}
const decodeText = buf => { try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); } catch { return new TextDecoder('windows-874').decode(buf); } };
const dmy = s => { const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(str(s)); return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : ''; };
function parsePOcsv(text) {
  const R = csvParse(text.replace(/^\uFEFF/, '')), ix = {};
  R[0].forEach((h, i) => { ix[h.trim().toLowerCase()] = i; });
  for (const need of ['refno', 'date', 'totamt', 'run', 'prodcode']) if (!(need in ix)) throw new Error('ไม่พบคอลัมน์ ' + need + ' (ไม่ใช่ไฟล์ PBUYORD)');
  const g = (r, n) => r[ix[n]], pos = [], by = new Map(); let bad = 0;
  for (const r of R.slice(1)) {
    if (r.length !== R[0].length) { if (r.length > 3) bad++; continue; }
    const no = str(g(r, 'refno')); if (!/^\d{2}\/\d{6,}/.test(no)) continue;
    let p = by.get(no);
    if (!p) {
      const gross = r2(g(r, 'amt')), da = +g(r, 'discamt') || 0;
      p = { no, ab: str(g(r, 'ab')), date: dmy(g(r, 'date')), supplierCode: str(g(r, 'coorcode')), supplier: str(g(r, 'coorname')), dept: str(g(r, 'sectcode2')), deptName: str(g(r, 'sectname')), gross, discount: gross ? Math.round(da / gross * 1e4) / 100 : 0, net: r2(g(r, 'amtbfvat')), vat: r2(g(r, 'vat')), total: r2(g(r, 'totamt')), pr: str(g(r, 'refpr')), items: [] };
      by.set(no, p); pos.push(p);
    }
    if ((+g(r, 'run') || 0) > 0 && str(g(r, 'prodcode'))) p.items.push({ line: +g(r, 'run'), code: str(g(r, 'prodcode')), name: str(g(r, 'prodname')), remark: str(g(r, 'remark')), price: +g(r, 'prodprice') || 0, qty: +g(r, 'qty') || 0, unit: str(g(r, 'unit')), reqDate: dmy(g(r, 'duedate2')) });
  }
  pos.bad = bad;
  return pos;
}
const parseAny = buf => (buf[0] === 0x50 && buf[1] === 0x4b) ? { kind: 'xlsx', pos: parsePO(readSheet(buf)) } : { kind: 'csv', pos: parsePOcsv(decodeText(buf)) };
function mergePO(pos, apply) {
  const idx = new Map(db.po.map(p => [p.no, p])), seen = new Set(), out = { parsed: pos.length, added: 0, changed: 0, unchanged: 0, skipped: [], diffs: [], missing: 0 };
  for (const p of pos) {
    seen.add(p.no); const o = idx.get(p.no);
    if (!o) { out.added++; if (apply) { p.id = ++db.seq; db.po.push(p); idx.set(p.no, p); } continue; }
    if (!p.items.length && !p.total && (o.items || []).length) { out.skipped.push(p.no); continue; } // ในไฟล์ว่างกว่าข้อมูลเดิม: ไม่ทับ
    // CSV ตัดข้อความยาว (ชื่อผู้จำหน่าย/สินค้า): ถ้าฝั่งหนึ่งเป็นส่วนต้นของอีกฝั่ง ให้ใช้ข้อความที่ยาวกว่า
    const longer = (a, b) => (a && b && (a.startsWith(b) || b.startsWith(a))) ? (a.length >= b.length ? a : b) : b;
    p.supplier = longer(o.supplier, p.supplier);
    p.items.forEach(i => { const q = (o.items || []).find(x => x.line === i.line && x.code === i.code); if (q) { i.name = longer(q.name, i.name); i.remark = longer(q.remark, i.remark); } });
    const d = ['ab', 'date', 'supplier', 'gross', 'net', 'vat', 'total', 'pr'].filter(k => ['gross', 'net', 'vat', 'total'].includes(k) ? r2(o[k]) !== r2(p[k]) : String(o[k]) !== String(p[k]));
    if ((o.items || []).length !== p.items.length) d.push('items');
    if (d.length) { out.changed++; if (out.diffs.length < 10) out.diffs.push({ no: p.no, fields: d.map(k => k === 'items' ? 'รายการสินค้า ' + (o.items || []).length + '→' + p.items.length : k + ' ' + o[k] + '→' + p[k]) }); } else out.unchanged++;
    if (apply) {
      p.items.forEach(i => { const q = (o.items || []).find(x => x.line === i.line && x.code === i.code); if (q) { if (q.purpose) i.purpose = q.purpose; if (q.expCat) i.expCat = q.expCat; if (q.actType) i.actType = q.actType; if (q.costCenter) i.costCenter = q.costCenter; if (q.costCenterOther) i.costCenterOther = q.costCenterOther; if (q.isDie) i.isDie = q.isDie; if (q.die) i.die = q.die; if (q.comment) i.comment = q.comment; if (q.hasMach) i.hasMach = q.hasMach; if (q.machine) i.machine = q.machine; if (q.hasFork) i.hasFork = q.hasFork; if (q.forklift) i.forklift = q.forklift; if (q.fkType) i.fkType = q.fkType; } });
      Object.assign(o, p);
    }
  }
  out.missing = db.po.filter(x => !seen.has(x.no)).length;
  return out;
}

// ===== Andon: สถานะเครื่องจักรจาก Tower Lamp (ESP32) =====
// R=แดง(หยุด) Y=เหลือง(ทำงาน) G=เขียว(พร้อม) O=ไม่มีไฟ(ไม่ใช้งาน) X=ออฟไลน์ (บอร์ดไม่ส่งข้อมูลเกิน OFFLINE_MS)
db.mstate = db.mstate || {}; db.mev = db.mev || [];
{ const lim = Date.now() - 400 * 864e5, n0 = db.mev.length; db.mev = db.mev.filter(e => e[2] >= lim); if (db.mev.length !== n0) log('PRUNE mev', n0, '->', db.mev.length); }   // เก็บประวัติสถานะเครื่อง 400 วัน
const OFFLINE_MS = +process.env.ANDON_OFFLINE_MS || 120000;
let andonDirty = false, andonTmr = null;
const saveSoon = () => { andonDirty = true; if (!andonTmr) andonTmr = setTimeout(() => { andonTmr = null; if (andonDirty) { andonDirty = false; save(); } }, 20000); };   // heartbeat ทุกครั้งไม่ต้องเขียนไฟล์ทันที (รวบเขียนทุก 20 วินาที)
setInterval(() => { if (andonDirty) { andonDirty = false; save(); } }, 60000); // heartbeat ไม่เขียนไฟล์ทุกครั้ง
function andonIn(m, s, ago, now) {
  m = String(m || '').trim().slice(0, 40);
  if (!m || !/^[RYGO]$/.test(s)) return false;
  const t = Math.min(now, Math.max(now - 864e5, now - (+ago || 0))); let c = db.mstate[m];
  if (!c) { db.mstate[m] = { m, s, since: t, seen: now }; db.mev.push([m, s, t]); saveSoon(); return true; }
  if (t - c.seen > OFFLINE_MS) { db.mev.push([m, 'X', c.seen]); db.mev.push([m, s, t]); c.s = s; c.since = t; } // ช่วงที่เงียบไป = ออฟไลน์ ไม่นับเวลา
  else if (c.s !== s && t >= c.since) { db.mev.push([m, s, t]); c.s = s; c.since = t; }
  c.seen = Math.max(c.seen, now); saveSoon(); return true;
}
// ===== เวลากะ (Availability) แก้ได้ใน data.json > shiftcfg : วันทำงาน/ช่วงเวลาปกติ (พักเที่ยงอยู่นอกช่วง จึงไม่นับ)
// OT = เวลาที่ Machine ON (ไฟสีใดก็ได้ติด) นอกเวลาปกติ: วันทำงานหลัง 17:00 (หรือก่อน 08:00) และวันหยุดทั้งวัน
db.shiftcfg = db.shiftcfg || { days: [1, 2, 3, 4, 5], win: [['08:00', '12:00'], ['13:00', '17:00']], lunch: ['12:00', '13:00'] };
const hm = x => { const [h, m] = String(x).split(':'); return (+h * 60 + (+m || 0)) * 60000; };
function planWins(from, now) { // [เวลาปกติ[], เวลา OT[]]
  const cf = db.shiftcfg, W = cf.win.map(([a, b]) => [hm(a), hm(b)]).sort((x, y) => x[0] - y[0]), L = hm(cf.lunch[0]), L1 = hm(cf.lunch[1]), D = 864e5, pl = [], ot = [], d = new Date(from); d.setHours(0, 0, 0, 0);
  const first = W[0][0], last = W[W.length - 1][1];
  for (let t = d.getTime(), n = 0; t <= now && n < 800; n++) {
    const dd = new Date(t), nx = new Date(t); nx.setDate(nx.getDate() + 1); nx.setHours(0, 0, 0, 0); const e = nx.getTime();
    if (cf.days.includes(dd.getDay())) { for (const [a, b] of W) if (t + a < now) pl.push([t + a, Math.min(t + b, now)]); ot.push([t, t + first], [t + last, e]); }
    else ot.push([t, e]);
    t = e;
  }
  return [pl, ot];
}
const _av = {};
function andonView(range, now) {   // เก็บผลไว้ 2 วินาที: เปิดหลายหน้าจอพร้อมกันก็คำนวณครั้งเดียว
  const c = _av[range];
  if (c && now - c.at < 2000) return c.v;
  const t0 = Date.now(), v = andonView0(range, now); _av[range] = { at: now, v };
  if (Date.now() - t0 > 300) log('SLOW andonView', range, Date.now() - t0, 'ms events', db.mev.length);
  return v;
}
function andonView0(range, now) {
  const d = new Date(now); d.setHours(0, 0, 0, 0);
  const from = range === 'all' ? 0 : range === '30d' ? now - 30 * 864e5 : range === '7d' ? now - 7 * 864e5 : d.getTime(), since24 = now - 864e5;
  const evs = {}; for (const [m, s, t] of db.mev) (evs[m] = evs[m] || []).push([s, t]);
  const machines = [], sums = {}, tl = {}, ss = [], av = {}, [wins, otw] = planWins(range === 'all' ? Math.min(now, (db.mev[0] || [0, 0, now])[2]) : from, now);
  for (const m of Object.keys(db.mstate).sort()) {
    const c = db.mstate[m], online = now - c.seen <= OFFLINE_MS, e = evs[m] || [], sum = { R: 0, Y: 0, G: 0, O: 0, X: 0 }, segs = [];
    const A = { P: 0, R: 0, Y: 0, G: 0, O: 0, X: 0, OTon: 0, OTrun: 0 }, a0 = Math.max(from, e.length ? e[0][1] : now);
    const add = (s, a, b) => {
      const xa = Math.max(a, a0), xb = Math.min(b, now); if (xb > xa) for (const [w0, w1] of wins) { const o = Math.min(xb, w1) - Math.max(xa, w0); if (o > 0) A[s] += o; }
      if ('RYG'.includes(s) && xb > xa) for (const [w0, w1] of otw) { const o = Math.min(xb, w1) - Math.max(xa, w0); if (o > 0) { A.OTon += o; if (s === 'Y') A.OTrun += o; } }
      const x = Math.max(a, from), y = Math.min(b, now); if (y > x) sum[s] += y - x;
      const x2 = Math.max(a, since24), y2 = Math.min(b, now); if (y2 > x2) segs.push([s, x2, y2]);
    };
    const lastEnd = online ? now : c.seen;
    for (let i = 0; i < e.length; i++) add(e[i][0], e[i][1], i + 1 < e.length ? e[i + 1][1] : lastEnd);
    if (!online) add('X', c.seen, now);
    // รอบเดินเครื่อง: Start = มีไฟสีใดสีหนึ่งติด (หลังดับ/ออฟไลน์), Stop = ไฟดับหมด (O) หรือบอร์ดขาดการเชื่อมต่อ (ใช้เวลาล่าสุดที่เห็น)
    const cnt = { R: 0, Y: 0, G: 0 }; let on = false, st = 0, starts = 0, lastStart = null, lastStop = null;
    const push = (a, b) => { lastStart = a; lastStop = b; if ((b == null ? now : b) >= from) { ss.push([m, a, b]); if (a >= from) starts++; } };
    for (const [s, t] of e) {
      if ('RYG'.includes(s)) { if (t >= from) cnt[s]++; if (!on) { on = true; st = t; } }
      else if (on) { on = false; push(st, t); }
    }
    if (on) { if (online) push(st, null); else push(st, c.seen); }
    for (const [w0, w1] of wins) { const o = Math.min(now, w1) - Math.max(a0, w0); if (o > 0) A.P += o; }
    av[m] = A;
    machines.push({ m, s: online ? c.s : 'X', raw: c.s, since: c.since, seen: c.seen, online, ip: c.ip || '', rssi: c.rssi == null ? null : c.rssi, starts, cnt, lastStart, lastStop, running: on && online }); sums[m] = sum; tl[m] = segs;
  }
  ss.sort((a, b) => b[1] - a[1]);
  return { now, range, machines, sums, tl, av, shift: db.shiftcfg, ss: ss.slice(0, 300) };
}
const csvq = v => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
const csvT = t => { if (t == null) return ''; const d = new Date(t), p = n => String(n).padStart(2, '0'); return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes()) + ':' + p(d.getSeconds()); };
const csvM = ms => (ms / 60000).toFixed(1);
function andonCsv(kind, range, now) {
  const v = andonView(range, now), rows = [];
  if (kind === 'sessions') {
    rows.push(['Machine', 'Start machine', 'Stop machine', 'Run time (min)', 'Note']);
    for (const [m, a, b] of v.ss.slice().reverse()) rows.push([m, csvT(a), csvT(b), csvM((b == null ? now : b) - a), b == null ? 'กำลังเดินเครื่อง' : '']);
  } else if (kind === 'events') {
    const from = range === 'all' ? 0 : range === '30d' ? now - 30 * 864e5 : range === '7d' ? now - 7 * 864e5 : new Date(new Date(now).setHours(0, 0, 0, 0)).getTime();
    rows.push(['Machine', 'Time', 'State']);
    const N = { R: 'Red', Y: 'Yellow', G: 'Green', O: 'Off', X: 'Offline' };
    for (const [m, s, t] of db.mev) if (t >= from) rows.push([m, csvT(t), N[s] || s]);
  } else {
    rows.push(['Machine', 'Name', 'Status now', 'Starts (count)', 'Red count', 'Yellow count', 'Green count', 'Last Start', 'Last Stop', 'Red (min)', 'Yellow (min)', 'Green (min)', 'Total 3 colours (min)', 'Running % (yellow)', 'Stopped % (red)', 'Planned time (min)', 'Run in plan (min)', 'Red in plan (min)', 'Green idle in plan (min)', 'No power/Offline in plan (min)', 'Availability %', 'OT machine-on (min)', 'OT run (min)']);
    const nm = {}; for (const x of db.machines || []) nm[x.no] = x.name || '';
    for (const x of v.machines) {
      const q = v.sums[x.m], T = q.R + q.Y + q.G;
      rows.push([x.m, nm[x.m] || '', x.s, x.starts, x.cnt.R, x.cnt.Y, x.cnt.G, csvT(x.lastStart), x.running ? 'running' : csvT(x.lastStop), csvM(q.R), csvM(q.Y), csvM(q.G), csvM(T), T ? (q.Y / T * 100).toFixed(1) : '', T ? (q.R / T * 100).toFixed(1) : '', csvM(v.av[x.m].P), csvM(v.av[x.m].Y), csvM(v.av[x.m].R), csvM(v.av[x.m].G), csvM(v.av[x.m].O + v.av[x.m].X), v.av[x.m].P ? (v.av[x.m].Y / v.av[x.m].P * 100).toFixed(1) : '', csvM(v.av[x.m].OTon), csvM(v.av[x.m].OTrun)]);
    }
  }
  return '\ufeff' + rows.map(r => r.map(csvq).join(',')).join('\r\n');
}

const handle = (req, res) => {
  { // บันทึกการทำ PM DIE: POST /api/dies/<id>/pm  (Timestamp ใส่โดย server, รอบ PM นับใหม่จาก Shot ณ เวลาที่ทำ PM)
    const m = req.method === 'POST' && /^\/api\/dies\/(\d+)\/pm$/.exec(req.url.split('?')[0]);
    if (m) {
      let b = ''; req.on('data', d => { b += d; if (b.length > 1e5) req.destroy(); }).on('end', () => {
        try {
          const j = JSON.parse(b || '{}'), die = db.dies.find(x => x.id == m[1]);
          if (!die) { res.writeHead(404, { 'Content-Type': 'application/json' }); return res.end('{"error":"ไม่พบ DIE"}'); }
          const by = String(j.by || '').trim().slice(0, 80);
          if (!by) { res.writeHead(400, { 'Content-Type': 'application/json' }); return res.end('{"error":"กรุณาระบุผู้ทำ PM"}'); }
          const sh = j.shots === '' || j.shots == null || !isFinite(+j.shots) ? (+die.shots || 0) : Math.max(0, Math.round(+j.shots));
          const rec = { id: ++db.seq, dieId: die.id, dieNo: die.dieNo, at: new Date().toISOString(), shots: sh, prevBase: +die.pmBase || 0, by, byId: String(j.byId || '').slice(0, 30), note: String(j.note || '').slice(0, 1000), photos: (Array.isArray(j.photos) ? j.photos : []).filter(u => typeof u === 'string' && u.startsWith('/uploads/')).slice(0, 2) };
          db.diepm.push(rec); die.shots = sh; die.pmBase = sh; die.lastPmAt = rec.at; die.updatedAt = rec.at; save();
          res.writeHead(200, { 'Content-Type': 'application/json' }); res.end(JSON.stringify(rec));
        } catch { res.writeHead(400); res.end('{}'); }
      });
      return;
    }
  }
  if (req.url === '/api/ping') { res.writeHead(200, { 'Content-Type': 'application/json' }); return res.end(JSON.stringify({ ok: true, up: Math.round(process.uptime()), mb: Math.round(process.memoryUsage().rss / 1048576), lag: maxLag })); }
  if (!priv(req.socket.remoteAddress)) { res.writeHead(403); return res.end('Internal network only'); }
  if (PASS) {
    const a = (req.headers.authorization || '').split(' ')[1] || '';
    if (Buffer.from(a, 'base64').toString().split(':').slice(1).join(':') !== PASS) {
      res.writeHead(401, { 'WWW-Authenticate': 'Basic realm="Maintenance"' }); return res.end('Login required');
    }
  }
  const u = req.url.split('?')[0].split('/').filter(Boolean);
  if (u[0] === 'uploads' && /^[\w.-]+$/.test(u[1] || '')) { // รูปที่อัปโหลด เก็บที่ data/uploads
    const fp = path.join(DIR, 'uploads', u[1]);
    if (!fs.existsSync(fp)) { res.writeHead(404); return res.end(); }
    const ct = { pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg' }[path.extname(u[1]).slice(1).toLowerCase()] || 'application/octet-stream';
    res.writeHead(200, { 'Content-Type': ct, 'Cache-Control': 'max-age=86400' });
    return fs.createReadStream(fp).pipe(res);
  }
  if (u[0] !== 'api') {
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    return res.end(fs.readFileSync(path.join(__dirname, 'public', 'index.html')));
  }
  const col = u[1], id = u[2];
  const send = (c, o) => { res.writeHead(c, { 'Content-Type': 'application/json' }); res.end(JSON.stringify(o)); };
  if (req.method === 'POST' && col === 'cs-import') { // นำเข้า Check Sheet จาก Excel (.xlsx/.xlsm): 1 Sheet = 1 เครื่อง
    const ch = [];
    req.on('data', d => ch.push(d)).on('end', () => {
      try {
        const buf = Buffer.concat(ch), out = [];
        for (let n = 1; n <= 60; n++) {
          const rows = readSheet(buf, n); if (!rows.length) continue;
          let no = '', nm = '', ln = '', on = false; const items = [];
          for (const r of rows) {
            const t = (r || []).map(x => str(x)), j = t.join('|'), mn = /Machine No\s*:\s*([^\s|]+)/.exec(j);
            if (mn && !no) { no = mn[1]; nm = (/Machine Name\s*:\s*([^|]+)/.exec(j) || [])[1] || ''; ln = (/Line\s*:\s*([^|]+)/.exec(j) || [])[1] || ''; on = true; continue; }
            if (!on) continue;
            if (/^Remark/i.test(t.find(x => x) || '')) break;
            if (t[1] && t[2] && t[3] && (isNum(r[0]) || !t[0]) && !/^(Check|หัวข้อ|Standard)/i.test(t[1])) items.push({ c: t[1], s: t[2], m: t[3], f: t[4] || '1 ครั้ง/วัน' });
          }
          if (no && items.length) out.push({ no, name: nm.trim(), line: ln.trim() || 'Cleanroom', items });
        }
        send(200, { sheets: out });
      } catch { send(400, {}); }
    });
    return;
  }
  if (req.method === 'POST' && col === 'po-import') { // นำเข้า/เปรียบเทียบ PO จากไฟล์ PBUYORD (.xlsx หรือ .csv) ?dry=1 = เปรียบเทียบอย่างเดียว
    const dry = new URL(req.url, 'http://x').searchParams.get('dry') === '1', ch = []; let n = 0;
    req.on('data', d => { n += d.length; if (n > 40e6) return req.destroy(); ch.push(d); }).on('end', () => {
      try {
        const { kind, pos } = parseAny(Buffer.concat(ch));
        if (!pos.length) return send(200, { error: 'ไม่พบข้อมูล PO ในไฟล์', parsed: 0 });
        if (!dry && fs.existsSync(FILE)) fs.copyFileSync(FILE, path.join(DIR, 'backup-before-po-import-' + Date.now() + '.json'));
        const out = mergePO(pos, !dry); out.kind = kind; out.bad = pos.bad || 0; out.dry = dry;
        if (!dry) { save(); out.total = db.po.length; }
        send(200, out);
      } catch (e) { send(200, { error: 'อ่านไฟล์ไม่สำเร็จ: ' + e.message, parsed: 0 }); }
    });
    return;
  }
  if (col === 'andon') { // ESP32 ส่งสถานะ (POST) / หน้าเว็บอ่านสรุป (GET)
    if (req.method === 'GET' && u[2] === 'export') {
      const q = new URL(req.url, 'http://x').searchParams, kind = ['summary', 'sessions', 'events'].includes(q.get('kind')) ? q.get('kind') : 'summary', rg = q.get('range') || 'day';
      res.writeHead(200, { 'Content-Type': 'text/csv; charset=utf-8', 'Content-Disposition': 'attachment; filename="machine-' + kind + '-' + rg + '-' + csvT(Date.now()).slice(0, 10) + '.csv"' });
      return res.end(andonCsv(kind, rg, Date.now()));
    }
    if (req.method === 'GET') { const q = new URL(req.url, 'http://x').searchParams; return send(200, andonView(q.get('range') || 'day', Date.now())); }
    if (req.method === 'POST') {
      let b = ''; req.on('data', d => { b += d; if (b.length > 1e5) req.destroy(); }).on('end', () => {
        try {
          const j = JSON.parse(b || '{}'), a = Array.isArray(j) ? j : [j], now = Date.now(); let n = 0;
          a.forEach(x => {
            if (andonIn(x.m, String(x.s || '').toUpperCase(), x.ago, now)) {
              n++; const c = db.mstate[String(x.m).trim().slice(0, 40)];
              if (c) { if (x.ip) c.ip = String(x.ip).slice(0, 45); if (x.rssi != null && isFinite(+x.rssi)) c.rssi = Math.round(+x.rssi); }
            }
          });
          send(200, { ok: true, n, t: now });
        } catch { send(400, { ok: false }); }
      });
      return;
    }
  }
  if (req.method === 'POST' && col === 'hr-import') { // นำเข้า Leave / Over time (JSON ที่แปลงจาก CSV ฝั่งเว็บ) ?dry=1 = เปรียบเทียบอย่างเดียว
    const dry = new URL(req.url, 'http://x').searchParams.get('dry') === '1', ch = []; let n = 0;
    req.on('data', d => { n += d.length; if (n > 20e6) return req.destroy(); ch.push(d); }).on('end', () => {
      try {
        const { kind, rows } = JSON.parse(Buffer.concat(ch).toString('utf8')), c = kind === 'ot' ? 'ot' : 'leave';
        const cmp = c === 'ot' ? ['status', 'date', 'from', 'to', 'hours', 'ot1', 'ot15', 'ot2', 'ot3'] : ['status', 'type', 'date', 'from', 'to', 'days'];
        const idx = new Map(db[c].map(r => [r.reqId, r])), seen = new Set(), out = { parsed: rows.length, added: 0, changed: 0, unchanged: 0, missing: 0, diffs: [], dry };
        if (!dry && fs.existsSync(FILE)) fs.copyFileSync(FILE, path.join(DIR, 'backup-before-hr-import-' + Date.now() + '.json'));
        for (const r of rows) {
          if (!r.reqId) continue; seen.add(r.reqId); const o = idx.get(r.reqId);
          if (!o) { out.added++; if (!dry) { r.id = ++db.seq; db[c].push(r); idx.set(r.reqId, r); } continue; }
          const d = cmp.filter(k => String(o[k]) !== String(r[k]));
          if (d.length) { out.changed++; if (out.diffs.length < 8) out.diffs.push({ no: r.reqId, fields: d.map(k => k + ' ' + o[k] + '→' + r[k]) }); } else out.unchanged++;
          if (!dry) Object.assign(o, r);
        }
        out.missing = db[c].filter(x => !seen.has(x.reqId)).length;
        if (!dry) { save(); out.total = db[c].length; }
        send(200, out);
      } catch (e) { send(200, { error: 'อ่านข้อมูลไม่สำเร็จ: ' + e.message, parsed: 0 }); }
    });
    return;
  }
  if (req.method === 'POST' && col === 'upload-file') { // แนบเอกสารหลายชนิด (ไม่เกิน 15 MB)
    const ext = (new URL(req.url, 'http://x').searchParams.get('ext') || '').toLowerCase();
    if (!['pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx', 'csv', 'txt', 'png', 'jpg', 'jpeg', 'zip'].includes(ext)) return send(400, {});
    const ch = []; let n = 0;
    req.on('data', d => { n += d.length; if (n > 15e6) return req.destroy(); ch.push(d); }).on('end', () => {
      fs.mkdirSync(path.join(DIR, 'uploads'), { recursive: true });
      const name = Date.now() + '-' + Math.random().toString(36).slice(2, 8) + '.' + ext;
      fs.writeFileSync(path.join(DIR, 'uploads', name), Buffer.concat(ch)); send(200, { url: '/uploads/' + name });
    });
    return;
  }
  if (req.method === 'POST' && col === 'upload') {
    let b = '';
    req.on('data', d => { b += d; if (b.length > 4e6) req.destroy(); }).on('end', () => {
      try {
        const m = /^data:image\/jpeg;base64,(.+)$/.exec(JSON.parse(b).data);
        if (!m) return send(400, {});
        fs.mkdirSync(path.join(DIR, 'uploads'), { recursive: true });
        const name = Date.now() + '-' + Math.random().toString(36).slice(2, 8) + '.jpg';
        fs.writeFileSync(path.join(DIR, 'uploads', name), Buffer.from(m[1], 'base64'));
        send(200, { url: '/uploads/' + name });
      } catch { send(400, {}); }
    });
    return;
  }
  if (req.method === 'GET' && !col) return send(200, Object.fromEntries(Object.entries(db).filter(([k]) => k !== 'seq' && k !== 'mev')));
  if (!Array.isArray(db[col])) return send(404, {});
  if (req.method === 'DELETE') { db[col] = db[col].filter(x => x.id != id); save(); return send(200, {}); }
  let b = '';
  req.on('data', d => b += d).on('end', () => {
    try {
      const o = JSON.parse(b || '{}');
      if (req.method === 'POST' && (id === 'bulk' || id === 'replace') && Array.isArray(o)) {
        if (id === 'replace') { if (fs.existsSync(FILE)) fs.copyFileSync(FILE, path.join(DIR, 'backup-before-import-' + Date.now() + '.json')); db[col] = []; } // นำเข้า CSV จำนวนมาก
        o.forEach(x => { x.id = ++db.seq; db[col].push(x); }); save(); return send(200, { added: o.length });
      }
      if (req.method === 'POST') {
        o.id = ++db.seq;
        if (col === 'requests') { // เลขที่เอกสาร ME-YYYYMMDD001 และ Time Stamp อัตโนมัติ
          o.createdAt = new Date().toISOString();
          const pre = 'ME-' + new Date(Date.now() - new Date().getTimezoneOffset() * 6e4).toISOString().slice(0, 10).replace(/-/g, '');
          const mx = Math.max(0, ...db.requests.filter(r => (r.no || '').startsWith(pre)).map(r => +r.no.slice(-3)));
          o.no = pre + String(mx + 1).padStart(3, '0');
        }
        if (col === 'dies') { // DIE No. อัตโนมัติ: Pressing = YB-001.., Cleanroom = KH-001..
          o.createdAt = new Date().toISOString();
          o.updatedAt = o.createdAt;
          const pre = o.line === 'Cleanroom' ? 'KH-' : 'YB-';
          const mx = Math.max(0, ...db.dies.filter(r => (r.dieNo || '').startsWith(pre)).map(r => +r.dieNo.slice(3)));
          o.dieNo = pre + String(mx + 1).padStart(3, '0');
        }
        db[col].push(o);
      }
      else {
        const i = db[col].findIndex(x => x.id == id); if (i < 0) return send(404, {});
        const old = db[col][i]; db[col][i] = { ...old, ...o, id: old.id };
        if (col === 'dies') { // Register date แก้ไขได้ (ต้องเป็นวันที่ที่ถูกต้อง) · แก้ไขข้อมูลใดๆ รวมถึง Shot Record → Last Updated เปลี่ยนเสมอ
          const cd = o.createdAt && !isNaN(new Date(o.createdAt)) ? new Date(o.createdAt).toISOString() : old.createdAt, nn = v => v == null || v === '' || !isFinite(+v) ? null : Math.max(0, Math.round(+v));
          Object.assign(db[col][i], { line: old.line, dieNo: old.dieNo, createdAt: cd, updatedAt: new Date().toISOString() });
          if ('rev' in o) db[col][i].rev = nn(o.rev) || 0;
          for (const f of ['pmBase', 'shots', 'limitShot']) if (f in o && (o[f] === '' || o[f] == null || isFinite(+o[f]))) db[col][i][f] = nn(o[f]); // ค่าที่ไม่ใช่ตัวเลขไม่ทับค่าเดิม
        }
      }
      save(); send(200, o);
    } catch { send(400, {}); }
  });
};
let maxLag = 0, lastTick = Date.now();
setInterval(() => { const now = Date.now(), lag = now - lastTick - 1000; lastTick = now; if (lag > maxLag) maxLag = lag; if (lag > 1500) log('LAG event loop blocked', lag, 'ms'); }, 1000).unref();
setInterval(() => { log('ALIVE up', Math.round(process.uptime() / 60), 'min rss', Math.round(process.memoryUsage().rss / 1048576), 'MB maxLag', maxLag, 'ms events', db.mev.length); maxLag = 0; }, 600000).unref();
const srv = http.createServer((req, res) => {
  const t0 = Date.now();
  res.on('finish', () => { const d = Date.now() - t0; if (d > 1000) log('SLOW', req.method, req.url.slice(0, 80), d, 'ms'); });
  try { handle(req, res); } catch (e) { log('HANDLER ERROR', req.method, req.url.slice(0, 80), e && e.stack || e); try { if (!res.headersSent) res.writeHead(500); res.end(); } catch {} }
});
srv.keepAliveTimeout = 5000; srv.headersTimeout = 20000; srv.requestTimeout = 60000;
srv.on('clientError', (e, sock) => { try { sock.destroy(); } catch {} });
srv.listen(PORT, '0.0.0.0', () => console.log('Maintenance Dashboard พร้อมใช้งานที่ http://<IP-เครื่องนี้>:' + PORT));
