(function(){
'use strict';
var __x = (function(){// Reads .xlsx files (no dependencies) and pulls wine details + tasting notes
// out of tasting-note spreadsheets with varying layouts.
// Used by the app (Add spreadsheets) and by build-db.mjs on the desktop.

// ---------- zip ----------
async function inflateRaw(bytes) {
  const ds = new DecompressionStream('deflate-raw');
  const stream = new Blob([bytes]).stream().pipeThrough(ds);
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

async function unzip(buf, wanted) {
  const u8 = new Uint8Array(buf);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 70000); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Not an .xlsx file');
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true);
  const out = {};
  const dec = new TextDecoder();
  for (let n = 0; n < count; n++) {
    if (dv.getUint32(p, true) !== 0x02014b50) break;
    const method = dv.getUint16(p + 10, true);
    const csize = dv.getUint32(p + 20, true);
    const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
    const loc = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
    p += 46 + nlen + xlen + clen;
    if (wanted && !wanted(name)) continue;
    const lnl = dv.getUint16(loc + 26, true), lxl = dv.getUint16(loc + 28, true);
    const start = loc + 30 + lnl + lxl;
    const data = u8.subarray(start, start + csize);
    const raw = method === 0 ? data : await inflateRaw(data);
    out[name] = dec.decode(raw);
  }
  return out;
}

// ---------- xml helpers ----------
const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
function unesc(s) {
  return s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (m, e) => {
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return ENT[e.toLowerCase()] ?? m;
  });
}
function textOf(xml) {
  // concatenates <t> runs, ignoring phonetic runs
  let s = '';
  xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').replace(/<t\b[^>]*>([\s\S]*?)<\/t>|<t\b[^>]*\/>/g, (m, t) => { if (t) s += t; return ''; });
  return unesc(s);
}
function colIndex(ref) {
  let n = 0;
  for (const ch of ref) { const c = ch.charCodeAt(0); if (c < 65 || c > 90) break; n = n * 26 + (c - 64); }
  return n - 1;
}

// Returns [{name, rows: [[value,...],...]}]
async function readXlsx(buf, maxRows = 30000) {
  const files = await unzip(buf, n => n === 'xl/workbook.xml' || n === 'xl/_rels/workbook.xml.rels' || n === 'xl/sharedStrings.xml' || /^xl\/worksheets\/[^/]+\.xml$/.test(n));
  const wb = files['xl/workbook.xml'] || '';
  const rels = files['xl/_rels/workbook.xml.rels'] || '';
  const relMap = {};
  rels.replace(/<Relationship\b([^>]*)\/?>/g, (m, a) => {
    const id = /Id="([^"]+)"/.exec(a), t = /Target="([^"]+)"/.exec(a);
    if (id && t) relMap[id[1]] = t[1].replace(/^\/?(xl\/)?/, 'xl/');
    return '';
  });
  const shared = [];
  (files['xl/sharedStrings.xml'] || '').replace(/<si>([\s\S]*?)<\/si>|<si\/>/g, (m, x) => { shared.push(x ? textOf(x) : ''); return ''; });
  const sheets = [];
  wb.replace(/<sheet\b([^>]*)\/?>/g, (m, a) => {
    const nm = /name="([^"]*)"/.exec(a), rid = /r:id="([^"]+)"/.exec(a) || /\bid="([^"]+)"/.exec(a);
    if (nm && rid && relMap[rid[1]]) sheets.push({ name: unesc(nm[1]), path: relMap[rid[1]] });
    return '';
  });
  const result = [];
  for (const sh of sheets) {
    const xml = files[sh.path];
    if (!xml) continue;
    const rows = [];
    const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
    let rm, seqRow = 0;
    while ((rm = rowRe.exec(xml)) && rows.length < maxRows) {
      const rAttr = /\br="(\d+)"/.exec(rm[1]);
      const ri = rAttr ? parseInt(rAttr[1], 10) - 1 : seqRow;
      seqRow = ri + 1;
      if (!rm[2]) continue;
      const row = [];
      const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
      let cm, seqCol = 0;
      while ((cm = cellRe.exec(rm[2]))) {
        const a = cm[1];
        const r = /\br="([A-Z]+)\d+"/.exec(a);
        const ci = r ? colIndex(r[1]) : seqCol;
        seqCol = ci + 1;
        if (ci > 40) continue;
        const body = cm[2] || '';
        const t = (/\bt="(\w+)"/.exec(a) || [])[1];
        let v = null;
        if (t === 'inlineStr') v = textOf(body);
        else {
          const vm = /<v>([\s\S]*?)<\/v>/.exec(body);
          if (vm) {
            if (t === 's') v = shared[parseInt(vm[1], 10)] ?? null;
            else if (t === 'str') v = unesc(vm[1]);
            else if (t === 'b') v = vm[1] === '1';
            else if (t === 'e') v = null;
            else { const f = parseFloat(vm[1]); v = isNaN(f) ? unesc(vm[1]) : f; }
          }
        }
        if (typeof v === 'string') { v = v.replace(/ /g, ' ').trim(); if (!v) v = null; }
        if (v !== null) row[ci] = v;
      }
      rows[ri] = row;
    }
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    result.push({ name: sh.name, rows });
  }
  return result;
}

// ---------- layout detection ----------
const norm = s => String(s).toLowerCase().replace(/\s+/g, ' ').trim();
const HEAD = [
  ['producer', /^(winery|prod\.?|producer|producent|producent wina|producer of the wine|name of (the )?winery|weingut( \| (winery|estate))?|weingut \| ?estate|cellar|ch[aâ]teau|winnica|wystawca)$/],
  ['subregion', /^(subregion|village|ort|gemeinde|ort \| (town|village))$/],
  ['appellation', /^(aoc|doc|dac|appellation|apelacja|wine region|region|region \| region|doc\/docg)$/],
  ['site', /^(ried - name of site|name of site|site|lage|lage \| site|vdp\.grosse lage.*|erste lage|cru)$/],
  ['wine', /^(wine|name|wino|nazwa|nazwa wina|name of wine|name of label\/wine|cuv[ée]e|brand name)$/],
  ['variety', /^(variety|grape|grapes|rebsorte.*|szczep\(?y\)?|grape variety.*)$/],
  ['year', /^(year|vintage|jahrgang.*|rok|rocznik)$/],
  ['abv', /^(alc\.?|abv|alc\.? ?vol\.? ?%|alkohol|alc % vol\. on label|%)$/],
  ['vinif', /^(vinif|winemaking|tech|det|details|notes|extra)$/],
  ['note', /^(tn|tn…+`?|note|notka|tasting notes?|comments - .*)$/],
  ['score', /^(score|\/100|points|rating.*|wb)$/],
  ['rs', /^(rs|residual sugar)$/],
];
function detectHeader(rows) {
  for (let r = 0; r < Math.min(4, rows.length); r++) {
    const map = {};
    (rows[r] || []).forEach((v, c) => {
      if (typeof v !== 'string') return;
      const n = norm(v).replace(/\s*\n\s*/g, ' ');
      for (const [k, re] of HEAD) if (re.test(n) && map[k] === undefined) { map[k] = c; break; }
    });
    const key = ['producer', 'year', 'note', 'score', 'wine', 'appellation'].filter(k => map[k] !== undefined).length;
    if (map.producer !== undefined && key >= 3) return { row: r, map };
  }
  return null;
}

const YEAR_RE = /^\[?\(?((19[3-9]\d|20[0-3]\d)|NV|nv|N\.V\.)\)?\??\]?$/;
const SCORE_RE = /^(\d{2}(\.\d)?)([-–\/](\d{2}))?\s*[+?!]*$/;
function isScore(v) {
  if (typeof v === 'number') return v >= 70 && v <= 100;
  if (typeof v !== 'string') return false;
  const m = SCORE_RE.exec(v.trim());
  return !!m && +m[1] >= 70 && +m[1] <= 100;
}
function isYear(v) { return (typeof v === 'number' && Number.isInteger(v) && v >= 1930 && v <= 2039) || (typeof v === 'string' && YEAR_RE.test(v.trim())); }

function detectByContent(rows) {
  const data = rows.filter(r => r.filter(v => v !== undefined && v !== null).length >= 3);
  if (data.length < 3) return null;
  const ncol = Math.min(30, Math.max(...data.map(r => r.length)));
  const st = [];
  for (let c = 0; c < ncol; c++) {
    let ne = 0, years = 0, scores = 0, len = 0, strs = 0, nums = 0;
    const distinct = new Set(), dy = new Set();
    for (const r of data) {
      const v = r[c];
      if (v === undefined || v === null) continue;
      ne++; distinct.add(v);
      if (isYear(v)) { years++; dy.add(v); }
      if (isScore(v)) scores++;
      if (typeof v === 'string') { strs++; len += v.length; } else nums++;
    }
    st.push({ c, ne, years, scores, avg: strs ? len / strs : 0, strs, nums, distinct: distinct.size, dyears: dy.size });
  }
  const yc = st.filter(s => s.ne >= 3 && s.years / s.ne > 0.4 && s.dyears >= 2).sort((a, b) => b.dyears - a.dyears || b.years - a.years)[0];
  if (!yc) return null;
  const right = st.filter(s => s.c > yc.c);
  const sc = right.filter(s => s.ne >= 3 && s.scores / s.ne > 0.5).sort((a, b) => b.scores - a.scores)[0];
  const nc = right.filter(s => s.avg > 35 && s.strs >= 3 && (!sc || s.c < sc.c)).sort((a, b) => b.avg - a.avg)[0];
  if (!nc && !sc) return null;
  const ac = right.filter(s => s.c < (nc ? nc.c : 99)).find(s => {
    let ok = 0;
    for (const r of data) { const v = r[s.c]; if (v == null) continue; const f = abvVal(v); if (f) ok++; }
    return s.ne >= 3 && ok / s.ne > 0.6;
  });
  const vc = nc ? right.filter(s => s.c < nc.c && s.c !== (ac && ac.c) && s.avg > 12 && s.strs >= 3).sort((a, b) => b.avg - a.avg)[0] : null;
  const label = s => s && s.ne > 15 && s.distinct / s.ne < 0.06; // session / event column
  const numeric = s => s && s.nums > s.strs;
  let p = yc.c - 3, a = yc.c - 2, w = yc.c - 1;
  if (p < 0 || label(st[p]) || numeric(st[p]) || !st[p].ne) { p = yc.c - 2; a = -1; }
  if (p < 0) return null;
  return { map: { producer: p, appellation: a >= 0 ? a : undefined, wine: w, year: yc.c, abv: ac && ac.c, vinif: vc && vc.c, note: nc && nc.c, score: sc && sc.c }, row: -1 };
}

function abvVal(v) {
  if (typeof v === 'number') { if (v >= 0.04 && v <= 0.25) return v; if (v >= 4 && v <= 25) return v / 100; return null; }
  if (typeof v !== 'string') return null;
  const m = /^(\d{1,2}(?:[.,]\d{1,2})?)\s*%*$/.exec(v.trim());
  if (!m) return null;
  const f = parseFloat(m[1].replace(',', '.'));
  return f >= 4 && f <= 25 ? f / 100 : null;
}
function str(v, max) {
  if (v === undefined || v === null || typeof v === 'boolean') return '';
  let s = typeof v === 'number' ? String(v) : String(v);
  s = s.replace(/\s+/g, ' ').trim();
  if (!s || s.startsWith('=') || /^x{3,}$/i.test(s) || s.length > max) return '';
  return s;
}
function yearVal(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number') return Number.isInteger(v) && v >= 1900 && v <= 2040 ? String(v) : '';
  const s = String(v).trim();
  const m = YEAR_RE.exec(s);
  return m ? (m[2] || 'NV') : '';
}

// Extracts records from one sheet
function extractSheet(rows) {
  let det = detectHeader(rows);
  if (det && (det.map.note === undefined || det.map.score === undefined)) {
    // header rows often leave the note and score columns unnamed
    const c = detectByContent(rows.slice(det.row + 1));
    if (c) {
      const used = new Set(Object.values(det.map));
      for (const k of ['note', 'score', 'abv', 'vinif']) {
        if (det.map[k] === undefined && c.map[k] !== undefined && !used.has(c.map[k])) { det.map[k] = c.map[k]; used.add(c.map[k]); }
      }
    }
  }
  det = det || detectByContent(rows);
  if (!det) return [];
  const m = det.map;
  const g = (r, k) => (m[k] === undefined || m[k] < 0 ? undefined : r[m[k]]);
  const out = [];
  for (let i = det.row + 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || !r.length) continue;
    const p = str(g(r, 'producer'), 80);
    if (!p || /^[\d\s.,\/#-]+$/.test(p) || p.length < 2) continue;
    let a = str(g(r, 'appellation'), 80);
    const sub = str(g(r, 'subregion'), 60);
    if (m.appellation !== undefined && m.subregion !== undefined && sub && !a) a = sub;
    let w = str(g(r, 'wine'), 150);
    const site = str(g(r, 'site'), 80), variety = str(g(r, 'variety'), 80);
    if (site) w = [site, w].filter(Boolean).join(' ');
    if (variety && (site || !w)) w = [w, variety].filter(Boolean).join(' ');
    const note = str(g(r, 'note'), 4000);
    const y = yearVal(g(r, 'year'));
    if (!w && !note && !y && !a) continue;
    const sc = g(r, 'score');
    out.push({
      p, a, w, y,
      abv: abvVal(g(r, 'abv')) || null,
      v: str(g(r, 'vinif'), 1500),
      t: note,
      s: isScore(sc) ? String(sc).trim() : '',
    });
  }
  return out;
}

const SKIP_SHEET = /^(plan|planning|katalog|wynik|scores to share|lista|kontakt)/i;
async function extractWorkbook(buf) {
  const sheets = await readXlsx(buf);
  const recs = [];
  for (const s of sheets) {
    if (SKIP_SHEET.test(s.name.trim())) continue;
    recs.push(...extractSheet(s.rows));
  }
  return recs;
}

// ---------- database merge ----------
const fold = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '')
  .replace(/[łŁ]/g, 'l').replace(/ß/g, 'ss').replace(/[øØ]/g, 'o').replace(/[æÆ]/g, 'ae').replace(/œ/g, 'oe')
  .replace(/[’‘`´]/g, "'").toLowerCase().replace(/\s+/g, ' ').trim();

// db = {wines: [{p,a,w,abv,h:[{f,y,s,t,v}]}], files: []}
function mergeRecords(db, recs, source, opts = {}) {
  const maxNote = opts.maxNote || 900;
  const idx = db._idx || (db._idx = new Map(db.wines.map((e, i) => [fold(e.p) + '|' + fold(e.a) + '|' + fold(e.w), i])));
  let added = 0;
  for (const r of recs) {
    const k = fold(r.p) + '|' + fold(r.a) + '|' + fold(r.w);
    let i = idx.get(k);
    if (i === undefined) { i = db.wines.length; db.wines.push({ p: r.p, a: r.a, w: r.w, h: [] }); idx.set(k, i); added++; }
    const e = db.wines[i];
    if (r.abv) e.abv = r.abv;
    if (r.t || r.s) {
      const h = { f: source };
      if (r.y) h.y = r.y;
      if (r.s) h.s = r.s;
      if (r.t) h.t = r.t.length > maxNote ? r.t.slice(0, maxNote) + '…' : r.t;
      if (r.v) h.v = r.v.length > 400 ? r.v.slice(0, 400) + '…' : r.v;
      if (r.abv) h.abv = r.abv;
      const dup = e.h.some(x => x.t === h.t && x.y === h.y);
      if (!dup) e.h.push(h);
    }
  }
  if (!db.files.includes(source)) db.files.push(source);
  return added;
}
function cleanDb(db) { const { _idx, ...rest } = db; return rest; }

return {extractWorkbook, mergeRecords, cleanDb, fold};})();
var __w = (function(){// Minimal .xlsx writer for the tasting sheet layout (Arial 10, date column Arial 6 d-mmm, ABV 0.0%).
const enc = new TextEncoder();
const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function crc32(u8) { let c = 0xffffffff; for (let i = 0; i < u8.length; i++) c = CRC[(c ^ u8[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }

function zip(files) {
  const d = new Date();
  const dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
  const dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  const parts = [], central = [];
  let offset = 0;
  for (const f of files) {
    const name = enc.encode(f.name), data = enc.encode(f.data), crc = crc32(data);
    const h = new DataView(new ArrayBuffer(30));
    h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 0, true);
    h.setUint16(10, dosTime, true); h.setUint16(12, dosDate, true); h.setUint32(14, crc, true);
    h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
    parts.push(new Uint8Array(h.buffer), name, data);
    const c = new DataView(new ArrayBuffer(46));
    c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true);
    c.setUint16(12, dosTime, true); c.setUint16(14, dosDate, true); c.setUint32(16, crc, true);
    c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, name.length, true);
    c.setUint32(42, offset, true);
    central.push(new Uint8Array(c.buffer), name);
    offset += 30 + name.length + data.length;
  }
  const csize = central.reduce((n, p) => n + p.length, 0);
  const e = new DataView(new ArrayBuffer(22));
  e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
  e.setUint32(12, csize, true); e.setUint32(16, offset, true);
  return new Blob([...parts, ...central, new Uint8Array(e.buffer)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
function colName(i) { let s = ''; i++; while (i) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
function excelSerial(iso) { const [y, m, d] = iso.split('-').map(Number); return (Date.UTC(y, m - 1, d) - Date.UTC(1899, 11, 30)) / 86400000; }

// styles: 0 = Arial 10 General, 1 = Arial 6 d-mmm (date), 2 = Arial 10 0.0%, 3 = Arial 6 text (A1 header)
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="2"><numFmt numFmtId="164" formatCode="d\\-mmm"/><numFmt numFmtId="165" formatCode="0.0%"/></numFmts>
<fonts count="2"><font><sz val="10"/><name val="Arial"/><family val="2"/></font><font><sz val="6"/><name val="Arial"/><family val="2"/></font></fonts>
<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="4">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/>
<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

// columns: [{header, width, type: 'date'|'pct'|'auto'|'text'}]; rows: arrays of values (null = blank row)
function buildXlsx(columns, rows, sheetName = 'Arkusz1') {
  const cell = (ref, v, type, header) => {
    if (v === null || v === undefined || v === '') return '';
    if (header) return `<c r="${ref}" s="${ref === 'A1' ? 3 : 0}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
    if (type === 'date' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return `<c r="${ref}" s="1"><v>${excelSerial(v)}</v></c>`;
    if (type === 'pct' && typeof v === 'number') return `<c r="${ref}" s="2"><v>${v}</v></c>`;
    if (typeof v === 'number' && isFinite(v)) return `<c r="${ref}"><v>${v}</v></c>`;
    return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
  };
  let sheetRows = '';
  const all = [columns.map(c => c.header), ...rows];
  all.forEach((r, i) => {
    if (!r) return;
    const cells = r.map((v, c) => cell(colName(c) + (i + 1), v, columns[c] && columns[c].type, i === 0)).join('');
    if (cells) sheetRows += `<row r="${i + 1}">${cells}</row>`;
  });
  const cols = columns.map((c, i) => `<col min="${i + 1}" max="${i + 1}" width="${c.width || 10}" customWidth="1"/>`).join('');
  const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="12"/><cols>${cols}</cols><sheetData>${sheetRows}</sheetData></worksheet>`;
  return zip([
    { name: '[Content_Types].xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>` },
    { name: '_rels/.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>` },
    { name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${esc(sheetName)}" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>` },
    { name: 'xl/styles.xml', data: STYLES },
    { name: 'xl/worksheets/sheet1.xml', data: sheet },
  ]);
}

return {buildXlsx};})();
const {extractWorkbook, mergeRecords, cleanDb, fold} = __x; const {buildXlsx} = __w;



const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const todayISO = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; };
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);
const FIELDS = ['producer', 'appellation', 'wine', 'year', 'abv', 'score', 'note', 'vinif', 'rs', 'ta', 'ph', 'bottled', 'disg', 'extra1', 'extra2', 'extra3'];
const DRAFT = 'wn-draft:';
let addingApp = false; // user chose to type a new appellation: stop suggesting until they leave the field
// localStorage can be unavailable (private mode, some file:// contexts); never let that stop saving to IndexedDB
const LS = (() => { try { const t = '__t'; localStorage.setItem(t, t); localStorage.removeItem(t); return localStorage; } catch (e) { const m = new Map(); return { getItem: k => m.has(k) ? m.get(k) : null, setItem: (k, v) => m.set(k, String(v)), removeItem: k => m.delete(k), key: i => [...m.keys()][i], get length() { return m.size; } }; } })();

// ---------------- storage ----------------
let dbp;
function idb() {
  if (dbp) return dbp;
  dbp = new Promise((res, rej) => {
    const r = indexedDB.open('wine-notes', 1);
    r.onupgradeneeded = () => {
      const d = r.result;
      if (!d.objectStoreNames.contains('notes')) d.createObjectStore('notes', { keyPath: 'id' });
      if (!d.objectStoreNames.contains('kv')) d.createObjectStore('kv');
    };
    r.onsuccess = () => { const d = r.result; d.onversionchange = () => d.close(); res(d); };
    r.onerror = () => rej(r.error);
  });
  return dbp;
}
async function tx(store, mode, fn) {
  const d = await idb();
  return new Promise((res, rej) => {
    const t = d.transaction(store, mode);
    const s = t.objectStore(store);
    let out;
    const r = fn(s);
    if (r) r.onsuccess = () => { out = r.result; };
    t.oncomplete = () => res(out);
    t.onerror = () => rej(t.error);
    t.onabort = () => rej(t.error || new Error('aborted'));
  });
}
const getAllNotes = () => tx('notes', 'readonly', s => s.getAll());
const putNote = n => tx('notes', 'readwrite', s => s.put(n));
const delNote = id => tx('notes', 'readwrite', s => s.delete(id));
const kvGet = k => tx('kv', 'readonly', s => s.get(k));
const kvSet = (k, v) => tx('kv', 'readwrite', s => s.put(v, k));

let notes = [];          // all notes (including deleted)
let settings = { techMode: 'merge' };
let meta = { lastBackup: 0 };
let current = null;      // note being edited
let storageBroken = false;
let refProblem = '';      // set when the wine database could not be read or stored
let missingNotes = 0;     // notes the app knew about but did not find at start
const COUNT_KEY = 'wn-count', SHADOW = 'wn-shadow', SHADOW_URL = 'shadow-notes.json';

// Every change is written synchronously to localStorage first, then to IndexedDB.
const pending = new Map();
let persistAsked = false;
let flushTimer = null;
function persist(n, immediate) {
  n.updated = Date.now();
  try { LS.setItem(DRAFT + n.id, JSON.stringify(n)); } catch (e) { /* quota: IDB still gets it */ }
  pending.set(n.id, n);
  if (!persistAsked && navigator.storage && navigator.storage.persist) { persistAsked = true; navigator.storage.persist().catch(() => { }); }
  setStatus('saving');
  clearTimeout(flushTimer);
  if (immediate) return flush();
  flushTimer = setTimeout(flush, 250);
}
async function flush() {
  clearTimeout(flushTimer);
  const batch = [...pending.values()];
  pending.clear();
  if (!batch.length) return;
  try {
    await tx('notes', 'readwrite', s => { batch.forEach(n => s.put(structuredClone(n))); });
    batch.forEach(n => {
      const raw = LS.getItem(DRAFT + n.id);
      if (raw && JSON.parse(raw).updated === n.updated) LS.removeItem(DRAFT + n.id);
    });
    storageBroken = false;
    if (!pending.size) setStatus('saved');
    rememberCount();
    scheduleShadow();
  } catch (e) {
    storageBroken = true;
    setStatus('error');
    console.error(e);
  }
}
// Safety net 1: remember how many notes exist, so a start with fewer can be flagged.
function rememberCount() { if (missingNotes) return; try { LS.setItem(COUNT_KEY, String(notes.filter(n => !isEmpty(n)).length)); } catch (e) { } }
// Safety net 2: a full copy of all notes in a second, separate browser store (Cache Storage),
// refreshed a few seconds after each change. Used to refill IndexedDB if it comes back short.
let shadowTimer = null;
function scheduleShadow() { clearTimeout(shadowTimer); shadowTimer = setTimeout(writeShadow, 3000); }
async function writeShadow() {
  try {
    if (!('caches' in window)) return;
    const c = await caches.open(SHADOW);
    await c.put(SHADOW_URL, new Response(JSON.stringify({ saved: Date.now(), notes }), { headers: { 'Content-Type': 'application/json' } }));
  } catch (e) { console.error(e); }
}
async function readShadow() {
  try {
    if (!('caches' in window)) return [];
    const r = await (await caches.open(SHADOW)).match(SHADOW_URL);
    return r ? ((await r.json()).notes || []) : [];
  } catch (e) { return []; }
}
function setStatus(s) {
  const el = $('#status');
  if (!el) return;
  el.className = 'status' + (s === 'saved' ? ' ok' : s === 'error' ? ' bad' : '');
  el.textContent = s === 'saving' ? 'Saving…' : s === 'error' ? 'NOT SAVED to storage' : 'Saved ✓';
}
const saveNow = () => { try { syncFromDom(true); } catch (e) { } flush(); };
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') saveNow(); });
window.addEventListener('pagehide', saveNow);
window.addEventListener('blur', saveNow);
window.addEventListener('beforeunload', saveNow);
window.addEventListener('online', saveNow);
window.addEventListener('offline', saveNow);

async function loadAll() {
  try {
    notes = (await getAllNotes()) || [];
    settings = { ...settings, ...((await kvGet('settings')) || {}) };
    meta = { ...meta, ...((await kvGet('meta')) || {}) };
  } catch (e) { storageBroken = true; notes = []; }
  const known = +(LS.getItem(COUNT_KEY) || 0);
  // recover anything that reached localStorage but not IndexedDB
  const byId = new Map(notes.map(n => [n.id, n]));
  const recovered = [];
  for (let i = 0; i < LS.length; i++) {
    const k = LS.key(i);
    if (!k || !k.startsWith(DRAFT)) continue;
    try {
      const d = JSON.parse(LS.getItem(k));
      const have = byId.get(d.id);
      if (!have || (d.updated || 0) > (have.updated || 0)) { byId.set(d.id, d); recovered.push(d); }
    } catch (e) { /* ignore broken entry */ }
  }
  for (const d of await readShadow()) {
    const have = byId.get(d.id);
    if (!have || (d.updated || 0) > (have.updated || 0)) { byId.set(d.id, d); recovered.push(d); }
  }
  notes = [...byId.values()];
  for (const n of recovered) { pending.set(n.id, n); }
  if (recovered.length) await flush();
  const have = notes.filter(n => !isEmpty(n)).length;
  missingNotes = known > have ? known - have : 0;
  if (missingNotes) LS.setItem(COUNT_KEY, String(known)); // keep the warning until a restore
}
const saveSettings = () => kvSet('settings', settings);
const saveMeta = () => kvSet('meta', meta);

// ---------------- reference database ----------------
let REF = null;           // {built, files, wines:[{p,a,w,abv,h}]}
let producers = [];       // [{name, f, n, ents:[]}]
let pMap = new Map();
let apps = new Map();     // fold -> {name, n}
function indexRef() {
  pMap = new Map(); apps = new Map();
  const add = (p, a, w, i, own) => {
    const fp = fold(p); if (!fp) return;
    let e = pMap.get(fp);
    if (!e) { e = { name: p, f: fp, n: 0, ents: [] }; pMap.set(fp, e); }
    e.n++;
    const fw = fold(w), fa = fold(a);
    let ent = e.ents.find(x => x.fw === fw && x.fa === fa);
    if (!ent) { ent = { w, a, fw, fa, i: [], own: 0 }; e.ents.push(ent); }
    if (i !== null) ent.i.push(i); else ent.own++;
    if (fa) { const x = apps.get(fa); if (x) x.n++; else apps.set(fa, { name: a, n: 1 }); }
  };
  if (REF) REF.wines.forEach((e, i) => add(e.p, e.a, e.w, i));
  for (const n of notes) if (!n.deleted && n.producer) add(n.producer.trim(), (n.appellation || '').trim(), (n.wine || '').trim(), null);
  producers = [...pMap.values()];
}
async function storeRef() {
  try { await kvSet('refdb', REF); refProblem = ''; }
  catch (e) { console.error(e); refProblem = 'store'; }
}
async function loadRef() {
  try { REF = (await kvGet('refdb')) || null; } catch (e) { REF = null; refProblem = 'read'; }
  indexRef();
}

// ---------------- autocomplete ----------------
function tokens(q) { return fold(q).split(' ').filter(Boolean); }
function rank(f, q, toks) {
  if (f === q) return 5;
  if (f.startsWith(q)) return 4;
  if (!toks.every(t => f.includes(t))) return 0;
  return toks.every(t => f.split(/[\s\-'.,/]+/).some(w => w.startsWith(t))) ? 3 : 1;
}
function suggest(field) {
  const q = fold($('#' + field).value);
  const toks = tokens(q);
  const P = pMap.get(fold(current.producer));
  const out = [];
  if (field === 'producer') {
    if (q.length < 1) return [];
    const list = producers.map(p => ({ p, r: rank(p.f, q, toks) })).filter(x => x.r).sort((a, b) => b.r - a.r || b.p.n - a.p.n).slice(0, 8);
    for (const { p } of list) out.push({ label: p.name, sub: `${p.ents.length} wine${p.ents.length === 1 ? '' : 's'}`, set: { producer: p.name } });
    if (toks.length >= 2 && out.length < 8) {
      // "producer wine" style search across winery + wine
      for (const p of producers) {
        for (const e of p.ents) {
          const f = p.f + ' ' + e.fw + ' ' + e.fa;
          if (toks.every(t => f.includes(t)) && !toks.every(t => p.f.includes(t))) out.push({ label: `${p.name} · ${e.w || '(no name)'}`, sub: e.a, set: { producer: p.name, wine: e.w, appellation: e.a } });
          if (out.length >= 10) break;
        }
        if (out.length >= 10) break;
      }
    }
  } else if (field === 'wine') {
    if (P) {
      const fa = fold(current.appellation);
      const byApp = fa && P.ents.some(e => e.fa === fa && e.w) ? P.ents.filter(e => e.fa === fa) : P.ents;
      const ents = byApp.filter(e => !toks.length || toks.every(t => e.fw.includes(t))).sort((a, b) => (b.i.length + b.own) - (a.i.length + a.own));
      for (const e of ents.slice(0, 12)) if (e.w) out.push({ label: e.w, sub: [e.a, `${e.i.length + e.own}×`].filter(Boolean).join(' · '), set: { wine: e.w, appellation: e.a || current.appellation } });
    } else if (q.length >= 2) {
      for (const p of producers) {
        for (const e of p.ents) if (e.w && toks.every(t => (e.fw + ' ' + p.f).includes(t))) { out.push({ label: e.w, sub: `${p.name}${e.a ? ' · ' + e.a : ''}`, set: { producer: p.name, wine: e.w, appellation: e.a } }); if (out.length >= 8) break; }
        if (out.length >= 8) break;
      }
    }
  } else if (field === 'appellation') {
    if (addingApp) return [];
    const seen = new Set();
    // this winery's appellations from the database (all of them when the field is empty)
    if (P) {
      const counts = new Map();
      for (const e of P.ents) if (e.a) { const c = counts.get(e.fa); if (c) c.n += e.i.length + e.own; else counts.set(e.fa, { a: e.a, n: e.i.length + e.own }); }
      for (const [fa, c] of [...counts.entries()].sort((x, y) => y[1].n - x[1].n)) if (!toks.length || toks.every(t => fa.includes(t))) { seen.add(fa); out.push({ label: c.a, sub: 'this winery', set: { appellation: c.a } }); }
    }
    if (q.length >= 2) {
      const list = [...apps.entries()].map(([f, x]) => ({ f, x, r: rank(f, q, toks) })).filter(o => o.r && !seen.has(o.f)).sort((a, b) => b.r - a.r || b.x.n - a.x.n).slice(0, P ? 5 : 8);
      for (const o of list) out.push({ label: o.x.name, sub: `other wineries · ${o.x.n}×`, set: { appellation: o.x.name } });
    }
    const typed = $('#appellation').value.trim();
    if (P || out.length) {
      if (typed && !out.some(o => fold(o.label) === q)) out.push({ label: `+ Add “${typed}”`, sub: 'new appellation', set: { appellation: typed }, add: 1 });
      else if (!typed) out.push({ label: '+ Add a new appellation', sub: 'type it in', addMode: 1 });
    }
    return out.slice(0, 14);
  }
  // hide a single suggestion identical to what is typed
  if (out.length === 1 && fold(out[0].label) === q) return [];
  return out.slice(0, 10);
}
function showSugg(field) {
  const box = $('#' + field).nextElementSibling;
  const list = current ? suggest(field) : [];
  if (!list.length) { box.classList.add('hidden'); box.innerHTML = ''; return; }
  box.innerHTML = list.map((s, i) => `<button type="button" data-i="${i}">${esc(s.label)}${s.sub ? `<small>${esc(s.sub)}</small>` : ''}</button>`).join('');
  box.classList.remove('hidden');
  box._list = list;
}
function hideSugg(field) { const box = $('#' + field).nextElementSibling; box.classList.add('hidden'); }
for (const f of ['producer', 'appellation', 'wine']) {
  const inp = $('#' + f), box = inp.nextElementSibling;
  inp.addEventListener('focus', () => showSugg(f));
  inp.addEventListener('input', () => showSugg(f));
  inp.addEventListener('blur', () => { if (f === 'appellation') addingApp = false; setTimeout(() => hideSugg(f), 150); });
  box.addEventListener('pointerdown', e => e.preventDefault());
  box.addEventListener('click', e => {
    const b = e.target.closest('button'); if (!b) return;
    const s = box._list[+b.dataset.i];
    if (s.addMode) { addingApp = true; hideSugg(f); inp.focus(); return; }
    for (const [k, v] of Object.entries(s.set)) { current[k] = v || ''; $('#' + k).value = v || ''; }
    persist(current);
    hideSugg(f);
    updateHistory();
    if (f === 'producer' && !s.set.wine) { $('#appellation').focus(); }
    else if (s.set.wine) { $('#year').focus(); }
    else if (f === 'appellation') { $('#wine').focus(); }
    else inp.blur();
  });
}

// ---------------- history of earlier notes ----------------
// "Tasted before": only notes on exactly this wine and vintage. Winery names match regardless of word order
// ("Smith John" = "John Smith"); a wine without a name (e.g. Producer + Appellation) matches on appellation.
const wordKey = s => fold(s).split(/[\s,.\-'/]+/).filter(Boolean).sort().join(' ');
const cleanYear = y => fold(y).replace(/[\[\]?()\s]/g, '').replace(/^n\.?v\.?$/, 'nv');
function updateHistory() {
  const box = $('#hist-box');
  if (!current) return;
  const pk = wordKey(current.producer), fw = fold(current.wine), fa = fold(current.appellation), yr = cleanYear(current.year);
  if (!pk || !yr || (!fw && !fa)) { box.classList.add('hidden'); return; }
  const sameWine = (w, a) => fw ? fold(w) === fw : (!fold(w) && fold(a) === fa);
  const items = [];
  for (const P of producers) {
    if (wordKey(P.name) !== pk) continue;
    for (const e of P.ents) if (sameWine(e.w, e.a)) for (const i of e.i) for (const h of REF.wines[i].h) if (cleanYear(h.y) === yr) items.push({ w: e.w || e.a, ...h, o: i });
  }
  items.sort((x, y) => x.o - y.o);
  const own = notes.filter(n => !n.deleted && n.id !== current.id && wordKey(n.producer) === pk && sameWine(n.wine, n.appellation) && cleanYear(n.year) === yr && n.note)
    .sort((x, y) => x.date.localeCompare(y.date) || x.created - y.created);
  for (const n of own) items.push({ w: n.wine || n.appellation, f: 'This app, ' + n.date, y: n.year, s: n.score, t: n.note, v: n.vinif });
  box.classList.remove('hidden');
  if (!items.length) { $('#hist-sum').textContent = 'none for this vintage'; $('#hist').innerHTML = ''; box.open = false; return; }
  $('#hist-sum').textContent = items.length > 3 ? `3 most recent of ${items.length}` : `${items.length} note${items.length === 1 ? '' : 's'}`;
  items.reverse();
  $('#hist').innerHTML = items.slice(0, 3).map(h => `<div class="h"><div class="meta">${esc([h.w, h.y, h.s && h.s + ' pts', h.f].filter(Boolean).join(' · '))}</div>${esc(h.t || '')}${h.v ? `<div class="v">${esc(h.v)}</div>` : ''}</div>`).join('');
  box.open = true;
}
let histT; function updateHistorySoon() { clearTimeout(histT); histT = setTimeout(updateHistory, 400); }

// ---------------- views ----------------
// A new app version takes over in the background; reload into it at a safe moment (never mid-note).
let reloadWhenSafe = false;
async function reloadIfSafe() {
  if (!reloadWhenSafe || !$('#list-view') || $('#list-view').classList.contains('hidden')) return;
  reloadWhenSafe = false;
  try { syncFromDom(true); } catch (e) { }
  await flush();
  location.reload();
}
function show(view) {
  for (const v of ['list', 'edit', 'data', 'import']) $('#' + v + '-view').classList.toggle('hidden', v !== view);
  document.body.classList.remove('focus');
  window.scrollTo(0, 0);
  if (view === 'list') setTimeout(reloadIfSafe, 300);
}
function isEmpty(n) { return !FIELDS.some(f => String(n[f] || '').trim()); }
const live = () => notes.filter(n => !n.deleted);
const unexported = () => live().filter(n => !isEmpty(n) && (!n.exported || n.updated > n.exported));

function fmtDay(iso) {
  const d = new Date(iso + 'T12:00:00');
  return d.toLocaleDateString('en-GB', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric' });
}
function renderList() {
  const q = fold($('#search').value);
  let list = live().filter(n => !isEmpty(n));
  if (q) { const t = tokens(q); list = list.filter(n => { const f = fold(FIELDS.map(k => n[k] || '').join(' ')); return t.every(x => f.includes(x)); }); }
  list.sort((a, b) => b.date.localeCompare(a.date) || b.created - a.created);
  const el = $('#list');
  if (!list.length) { el.innerHTML = `<div class="empty">${q ? 'No matching notes.' : 'No notes yet. Tap “New wine” to start.'}</div>`; }
  else {
    let html = '', day = '';
    for (const n of list) {
      if (n.date !== day) { day = n.date; const c = list.filter(x => x.date === day).length; html += `<div class="day"><span>${esc(fmtDay(day))}</span><span>${c}</span></div>`; }
      const dirty = !n.exported || n.updated > n.exported;
      html += `<button class="item" data-id="${n.id}"><div class="t"><span>${dirty ? '<i class="dot" title="Not exported yet"></i>' : ''}${esc(n.producer || '(no winery)')}${n.wine ? ' · ' + esc(n.wine) : ''}</span><span>${esc(n.year || '')}</span><span>${esc(n.score || '')}</span></div><div class="s">${esc(n.note || n.appellation || '')}</div></button>`;
    }
    el.innerHTML = html;
  }
  renderBanners();
}
function renderBanners() {
  const b = [];
  if (missingNotes) b.push(`<div class="banner bad">${missingNotes} note${missingNotes === 1 ? ' is' : 's are'} missing compared with last time. Restore your latest backup: restoring only adds notes, it never removes any. <button class="btn soft small" id="quick-restore">Restore from backup</button></div>`);
  else if (!live().some(n => !isEmpty(n))) b.push(`<div class="banner">No notes here yet. If you used this app before, on this phone or another, or removed it from the Home Screen, restore your latest backup now. <button class="btn soft small" id="quick-restore">Restore from backup</button></div>`);
  if (refProblem === 'store') b.push(`<div class="banner bad">The wine database works for now, but the phone would not store it, so it will be gone next time you open the app. Free some space on the phone, then load wine-db.json again.</div>`);
  if (refProblem === 'read') b.push(`<div class="banner bad">The wine database could not be read from storage. Load wine-db.json again in ⋯ → Wine database.</div>`);
  if (storageBroken) b.push(`<div class="banner bad">The browser refused to save to its database. Your typing is still kept in a second local store, but please save a backup file now (⋯ menu).</div>`);
  const standalone = window.navigator.standalone || matchMedia('(display-mode: standalone)').matches;
  if (!standalone && /iPhone|iPad/.test(navigator.userAgent)) b.push(`<div class="banner">Add this app to your Home Screen (Share button, then “Add to Home Screen”). Safari can clear data of websites you have not opened for a week, but not of Home Screen apps.</div>`);
  // Remind once a day, not during a session: only when changes from an earlier day are not in a backup yet.
  // a note exported to Excel since its last change counts as saved too
  const changed = live().filter(n => !isEmpty(n) && n.updated > Math.max(meta.lastBackup || 0, n.exported || 0));
  const nb = changed.length;
  const sod = new Date(); sod.setHours(0, 0, 0, 0);
  const oldest = nb ? Math.min(...changed.map(n => n.updated)) : 0;
  const ageDays = oldest ? (Date.now() - oldest) / 864e5 : 0;
  if (nb && oldest < sod.getTime()) b.push(`<div class="banner${ageDays > 3 ? ' bad' : ''}">${nb} note${nb === 1 ? '' : 's'} not in a backup or export yet${meta.lastBackup ? ' (last one ' + new Date(meta.lastBackup).toLocaleDateString('en-GB') + ')' : ''}. One file holds all your notes. <button class="btn soft small" id="quick-backup">Back up now</button></div>`);
  if (!REF && !refProblem) b.push(`<div class="banner">No wine database loaded yet, so there is nothing to autocomplete from. Load <b>wine-db.json</b> in ⋯ → Wine database.</div>`);
  $('#banners').innerHTML = b.join('');
  const qb = $('#quick-backup'); if (qb) qb.onclick = saveBackup;
  const qr = $('#quick-restore'); if (qr) qr.onclick = () => { jsonPurpose = 'backup'; $('#file-json').click(); };
}

function autoGrow(el) { if (el.id === 'note') { el.style.height = 'auto'; el.style.height = Math.max(el.scrollHeight + 2, 0) + 'px'; return; } el.style.height = 'auto'; el.style.height = el.scrollHeight + 2 + 'px'; }
function techSummary() {
  const n = current;
  const t = [n.rs && 'RS ' + n.rs, n.ta && 'acid ' + n.ta, n.ph && 'pH ' + n.ph, n.bottled && 'bottled', n.disg && 'disg.'].filter(Boolean);
  $('#tech-sum').textContent = t.join(', ');
  $('#extra-sum').textContent = [n.extra1 && 'J', n.extra2 && 'K', n.extra3 && 'L'].filter(Boolean).join(' ');
}
function wordCount() { const w = (current.note || '').trim().split(/\s+/).filter(Boolean).length; $('#words').textContent = w ? `${w} words` : ''; }

function openNote(n, focusField) {
  current = n;
  closeDrawer();
  for (const f of FIELDS) $('#' + f).value = n[f] || '';
  $('#date').value = n.date;
  $('#tech-box').open = !!(n.rs || n.ta || n.ph || n.bottled || n.disg);
  $('#extra-box').open = !!(n.extra1 || n.extra2 || n.extra3);
  show('edit');
  setStatus('saved');
  techSummary(); wordCount(); updateHistory(); renderSession();
  requestAnimationFrame(() => { document.querySelectorAll('#editor textarea').forEach(autoGrow); if (focusField) $('#' + focusField).focus(); });
}
function newNote(base = {}) {
  const n = { id: uid(), created: Date.now(), updated: Date.now(), date: base.date || todayISO() };
  for (const f of FIELDS) n[f] = base[f] || '';
  notes.push(n);
  return n;
}
// Safety net: copy whatever is on screen into the note, even if the browser never fired an input event
// (iOS autocorrect, dictation, paste via menu, autofill). Runs on a timer, on blur and before any switch.
function syncFromDom(immediate) {
  if (!current) return false;
  let changed = false;
  for (const f of FIELDS) { const v = $('#' + f).value; if ((current[f] || '') !== v) { current[f] = v; changed = true; } }
  const d = $('#date').value; if (d && d !== current.date) { current.date = d; changed = true; }
  if (changed) persist(current, immediate);
  return changed;
}
setInterval(() => syncFromDom(), 1500);
async function leaveEditor() {
  if (!current) return;
  syncFromDom(true);
  const n = current;
  if (isEmpty(n)) { notes = notes.filter(x => x !== n); pending.delete(n.id); LS.removeItem(DRAFT + n.id); try { await delNote(n.id); } catch (e) { } scheduleShadow(); }
  else await flush();
  current = null;
  indexRef();
}

for (const f of FIELDS) {
  const el = $('#' + f);
  el.addEventListener('input', () => {
    current[f] = el.value;
    persist(current);
    if (el.tagName === 'TEXTAREA') autoGrow(el);
    if (f === 'note') wordCount();
    if (['producer', 'wine', 'year', 'score', 'appellation'].includes(f)) renderSessionSoon();
    if (['producer', 'wine', 'year', 'appellation'].includes(f)) updateHistorySoon();
    if (['vinif', 'rs', 'ta', 'ph', 'bottled', 'disg', 'extra1', 'extra2', 'extra3'].includes(f)) techSummary();
  });
  el.addEventListener('change', () => syncFromDom(true));
  el.addEventListener('blur', () => { syncFromDom(true); flush(); if (['producer', 'wine', 'year', 'appellation'].includes(f)) updateHistory(); });
}
$('#date').addEventListener('change', () => { if ($('#date').value) { current.date = $('#date').value; persist(current, true); renderSession(); } });
$('#back').onclick = async () => { await leaveEditor(); renderList(); show('list'); };
$('#new-note').onclick = () => openNote(newNote(), 'producer');
$('#list').addEventListener('click', e => { const b = e.target.closest('.item'); if (b) openNote(notes.find(n => n.id === b.dataset.id)); });
$('#search').addEventListener('input', renderList);
$('#next-same').onclick = async () => { syncFromDom(true); const b = { date: current.date, producer: current.producer, appellation: current.appellation }; await leaveEditor(); openNote(newNote(b), 'wine'); };
$('#next-new').onclick = async () => { const b = { date: current.date }; await leaveEditor(); openNote(newNote(b), 'producer'); };
$('#delete').onclick = async () => {
  if (isEmpty(current)) { await leaveEditor(); renderList(); show('list'); return; }
  current.deleted = Date.now(); persist(current, true); await flush();
  current = null; indexRef(); renderList(); show('list'); toast('Moved to Deleted notes (⋯ menu). You can restore it there.');
};
// ---------------- session list (wines tasted the same day) ----------------
function sessionNotes() {
  if (!current) return [];
  return notes.filter(n => !n.deleted && n.date === current.date && (n === current || !isEmpty(n))).sort((a, b) => a.created - b.created);
}
function renderSession() {
  if (!current || !$('#sess-list')) return;
  const list = sessionNotes();
  const idx = list.indexOf(current);
  $('#sess-count').textContent = list.length;
  $('#sess-date').textContent = fmtDay(current.date);
  $('#prev-wine').disabled = idx <= 0; $('#prev-wine').style.opacity = idx <= 0 ? .35 : 1;
  $('#next-wine').disabled = idx >= list.length - 1; $('#next-wine').style.opacity = idx >= list.length - 1 ? .35 : 1;
  $('#sess-list').innerHTML = list.map((n, i) => `<button class="sess${n === current ? ' on' : ''}" data-id="${n.id}"><div class="t"><span class="n">${i + 1}</span>${esc(n.producer || '(new wine)')}${n.wine ? ' · ' + esc(n.wine) : ''}${n.year ? ' ' + esc(n.year) : ''}</div><div class="s">${esc([n.score, n.appellation, (n.note || '').slice(0, 80)].filter(Boolean).join(' · '))}</div></button>`).join('');
  const on = $('#sess-list .on'); if (on && on.scrollIntoViewIfNeeded) on.scrollIntoViewIfNeeded(false);
}
let sessT; function renderSessionSoon() { clearTimeout(sessT); sessT = setTimeout(renderSession, 300); }
async function switchTo(n) {
  if (!n || n === current) { closeDrawer(); return; }
  await leaveEditor();
  openNote(n);
}
function closeDrawer() { const d = $('#sess-side'), sc = $('#scrim'); if (d) d.classList.remove('open'); if (sc) sc.classList.add('hidden'); }
if ($('#sess-list')) {
$('#sess-list').addEventListener('click', e => { const b = e.target.closest('.sess'); if (b) switchTo(notes.find(n => n.id === b.dataset.id)); });
  $('#sess-btn').onclick = () => { renderSession(); $('#sess-side').classList.add('open'); $('#scrim').classList.remove('hidden'); };
  $('#scrim').onclick = closeDrawer;
  $('#prev-wine').onclick = () => { const l = sessionNotes(); switchTo(l[l.indexOf(current) - 1]); };
  $('#next-wine').onclick = () => { const l = sessionNotes(); switchTo(l[l.indexOf(current) + 1]); };
}

// focus mode: the note fills the screen above the keyboard
function setVVH() { if (window.visualViewport) document.documentElement.style.setProperty('--vvh', window.visualViewport.height + 'px'); }
window.visualViewport && window.visualViewport.addEventListener('resize', setVVH); setVVH();
$('#focus-btn').onclick = () => {
  const on = document.body.classList.toggle('focus');
  $('#focus-btn').textContent = on ? 'Done' : 'Focus';
  const n = $('#note');
  if (on) { window.scrollTo(0, 0); n.focus(); } else { autoGrow(n); }
};

let toastT;
function toast(msg) {
  let t = document.querySelector('.toast'); if (!t) { t = document.createElement('div'); t.className = 'toast'; document.body.appendChild(t); }
  t.textContent = msg; t.hidden = false; clearTimeout(toastT); toastT = setTimeout(() => t.remove(), 3500);
}

// ---------------- export ----------------
function abvNum(s) {
  if (!s) return null;
  const f = parseFloat(String(s).replace(',', '.').replace('%', ''));
  if (isNaN(f)) return String(s);
  return f > 1 ? Math.round(f * 10) / 1000 : f;
}
function techParts(n) {
  return [n.rs && `RS${n.rs.trim()}`, n.ta && `TA ${n.ta.trim()}`, n.ph && `pH ${n.ph.trim()}`, n.bottled && `Bottled ${n.bottled.trim()}`, n.disg && `Disg ${n.disg.trim()}`].filter(Boolean);
}
function vinifText(n, merge) {
  const parts = [(n.vinif || '').trim(), ...(merge ? techParts(n) : [])].filter(Boolean);
  return parts.map((p, i) => (i < parts.length - 1 && !/[.!?]$/.test(p) ? p + '.' : p)).join(' ');
}
const numOrText = s => { const t = String(s || '').trim(); return /^\d+$/.test(t) ? Number(t) : t; };
function exportRows(list) {
  const merge = settings.techMode !== 'cols';
  const cols = [
    { header: 'No.', width: 6.16, type: 'date' }, { header: 'Winery', width: 19.66 }, { header: 'AOC', width: 20 }, { header: 'Wine', width: 19 },
    { header: 'Year', width: 6.83 }, { header: 'Alc', width: 7.16, type: 'pct' }, { header: 'Vinif', width: 7 }, { header: '', width: 21.83 },
    { header: '', width: 7.5 }, { header: '', width: 10.66 }, { header: '', width: 10.83 }, { header: '', width: 10 },
  ];
  if (!merge) cols.push({ header: 'RS', width: 6 }, { header: 'TA', width: 6 }, { header: 'pH', width: 6 }, { header: 'Bottled', width: 10 }, { header: 'Disg', width: 10 });
  const sorted = [...list].sort((a, b) => a.date.localeCompare(b.date) || a.created - b.created);
  const rows = [];
  let day = null;
  for (const n of sorted) {
    if (day && n.date !== day) rows.push(null); // blank row between tasting days, as in the main sheet
    day = n.date;
    const r = [n.date, n.producer.trim(), n.appellation.trim(), n.wine.trim(), numOrText(n.year), abvNum(n.abv), vinifText(n, merge), (n.note || '').trim(), numOrText(n.score),
      numOrText(n.extra1), (n.extra2 || '').trim(), (n.extra3 || '').trim()];
    if (!merge) r.push(n.rs || '', n.ta || '', n.ph || '', n.bottled || '', n.disg || '');
    rows.push(r);
  }
  return buildXlsx(cols, rows);
}
async function deliver(blob, name) {
  const file = new File([blob], name, { type: blob.type });
  if (navigator.canShare && navigator.canShare({ files: [file] })) {
    try { await navigator.share({ files: [file], title: name }); return true; }
    catch (e) { if (e.name === 'AbortError') return false; }
  }
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000);
  return true;
}
async function doExport(kind) {
  await flush();
  let list = live().filter(n => !isEmpty(n));
  if (kind === 'new') list = unexported();
  if (kind === 'today') list = list.filter(n => n.date === todayISO());
  if (!list.length) { toast('Nothing to export.'); return; }
  const blob = exportRows(list);
  const name = `Tasting notes ${todayISO()}${kind === 'all' ? ' (all)' : ''}.xlsx`;
  if (await deliver(blob, name)) {
    const t = Date.now();
    for (const n of list) { n.exported = t; n.updated = Math.min(n.updated, t); pending.set(n.id, n); }
    await flush();
    renderData(); toast(`Exported ${list.length} note${list.length === 1 ? '' : 's'}.`);
  }
}
$('#exp-new').onclick = () => doExport('new');
$('#exp-today').onclick = () => doExport('today');
$('#exp-all').onclick = () => doExport('all');
document.querySelectorAll('input[name=techmode]').forEach(r => r.onchange = () => { settings.techMode = r.value; saveSettings(); });

// ---------------- backup ----------------
async function saveBackup() {
  await flush();
  const data = { app: 'wine-notes', version: 1, saved: new Date().toISOString(), settings, notes };
  const text = JSON.stringify(data, null, 1);
  // check the file reads back with every note before handing it over
  try { if (JSON.parse(text).notes.length !== notes.length) throw new Error('count'); }
  catch (e) { toast('Backup check failed, nothing was saved. Try again.'); return; }
  const blob = new Blob([text], { type: 'application/json' });
  if (await deliver(blob, `Tasting notes backup ${todayISO()}.json`)) { meta.lastBackup = Date.now(); await saveMeta(); renderBanners(); renderData(); toast(`Backup saved: ${live().filter(n => !isEmpty(n)).length} notes.`); }
}
$('#bk-save').onclick = saveBackup;
let jsonPurpose = null;
$('#bk-restore').onclick = () => { jsonPurpose = 'backup'; $('#file-json').click(); };
$('#db-load').onclick = () => { jsonPurpose = 'db'; $('#file-json').click(); };
$('#file-json').onchange = async e => {
  const f = e.target.files[0]; e.target.value = '';
  if (!f) return;
  let data;
  try { data = JSON.parse(await f.text()); } catch (err) { toast('That file is not valid JSON.'); return; }
  if (jsonPurpose === 'backup') {
    if (!Array.isArray(data.notes)) { toast('That is not a tasting-notes backup.'); return; }
    const byId = new Map(notes.map(n => [n.id, n]));
    let added = 0, updated = 0;
    for (const n of data.notes) {
      const have = byId.get(n.id);
      if (!have) { byId.set(n.id, n); pending.set(n.id, n); added++; }
      else if ((n.updated || 0) > (have.updated || 0)) { Object.assign(have, n); pending.set(n.id, have); updated++; }
    }
    notes = [...byId.values()];
    await flush(); indexRef(); renderData();
    missingNotes = 0; rememberCount(); renderBanners();
    toast(`Restored: ${added} new, ${updated} updated. Nothing was removed.`);
  } else {
    if (!Array.isArray(data.wines)) { toast('That is not a wine database file.'); return; }
    REF = { built: data.built, files: data.files || [], wines: data.wines };
    indexRef();
    await storeRef();
    renderData(); renderBanners();
    toast(refProblem ? 'Loaded for now, but the phone would not store it. See the red note.' : `Loaded ${REF.wines.length.toLocaleString('en')} wines.`);
  }
};
$('#db-add').onclick = () => $('#file-xlsx').click();
$('#file-xlsx').onchange = async e => {
  const files = [...e.target.files]; e.target.value = '';
  if (!files.length) return;
  const db = REF ? { ...REF, files: [...REF.files], wines: REF.wines } : { built: new Date().toISOString(), files: [], wines: [] };
  let total = 0, added = 0; const failed = [];
  for (const f of files) {
    toast(`Reading ${f.name}…`);
    try { const recs = await extractWorkbook(await f.arrayBuffer()); total += recs.length; added += mergeRecords(db, recs, f.name.replace(/\.xlsx$/i, '')); }
    catch (err) { failed.push(f.name); }
  }
  REF = cleanDb(db);
  indexRef(); await storeRef(); renderData(); renderBanners();
  toast(`Read ${total} rows, ${added} new wines.${failed.length ? ' Could not read: ' + failed.join(', ') : ''}`);
};

// ---------------- data view ----------------
async function renderData() {
  const L = live().filter(n => !isEmpty(n));
  $('#exp-info').textContent = `${L.length} notes in the app, ${unexported().length} not exported yet.`;
  document.querySelectorAll('input[name=techmode]').forEach(r => r.checked = r.value === (settings.techMode || 'merge'));
  $('#bk-info').textContent = meta.lastBackup ? `Last backup ${new Date(meta.lastBackup).toLocaleString('en-GB')}. Save it to Dropbox or iCloud from the share sheet.` : 'No backup saved yet. The file holds every note, including deleted ones, and can be restored on any device.';
  $('#db-info').textContent = REF ? `${REF.wines.length.toLocaleString('en')} wines from ${REF.files.length} spreadsheets${REF.built ? ', built ' + new Date(REF.built).toLocaleDateString('en-GB') : ''}. Wines you add in the app are suggested too.` : 'No database loaded.';
  const tr = notes.filter(n => n.deleted);
  $('#trash').innerHTML = tr.length ? tr.map(n => `<div class="row" style="align-items:center;margin-bottom:6px"><span style="flex:1">${esc(n.producer || '(no winery)')} · ${esc(n.wine || '')} <small style="color:var(--muted)">${esc(n.date)}</small></span><button class="btn soft small" data-restore="${n.id}">Restore</button></div>`).join('') : '<p>None.</p>';
  let st = '';
  try {
    const persisted = navigator.storage && navigator.storage.persisted ? await navigator.storage.persisted() : false;
    const est = navigator.storage && navigator.storage.estimate ? await navigator.storage.estimate() : null;
    st = `Persistent storage: ${persisted ? 'yes' : 'not granted (install to Home Screen)'}. ${est ? 'Using ' + (est.usage / 1048576).toFixed(1) + ' MB.' : ''}`;
  } catch (e) { }
  $('#st-info').textContent = st + (storageBroken ? ' Database writes are failing right now.' : '');
}
$('#trash').addEventListener('click', async e => {
  const id = e.target.dataset.restore; if (!id) return;
  const n = notes.find(x => x.id === id); delete n.deleted; persist(n, true); await flush(); indexRef(); renderData(); toast('Restored.');
});
$('#go-data').onclick = () => { renderData(); show('data'); };
$('#data-back').onclick = () => { renderList(); show('list'); };

// ---------------- import a tasting list (text from iOS Live Text / Scan Text, or typed) ----------------
const NOISE = /^(punkte|points?|score|masterclass|notes?|\|+|[-–—_.\s|]*)$/i;
const COLOURS = /\s+(blanc|rouge|ros[ée]|white|red|bianco|rosso|weiss|rot)$/i;
function parseList(text) {
  const lines = text.replace(/\r/g, '').split('\n').map(l => l.replace(/\s+/g, ' ').replace(/\s*\|?\s*punkte\s*$/i, '').trim()).filter(Boolean);
  const items = []; let section = '';
  for (const l of lines) {
    if (NOISE.test(l)) continue;
    const m = /^(?:(\d{1,3})\s*[.)]?\s+)?((?:19|20)\d{2}|NV|N\.V\.)\s+(.{2,})$/i.exec(l) || /^(\d{1,3})\s*[.)]?\s+()(.{3,})$/.exec(l);
    if (m) { items.push({ no: m[1] ? +m[1] : null, year: (m[2] || '').toUpperCase().replace(/\./g, ''), name: m[3].trim(), extra: [], section }); continue; }
    if (l === l.toUpperCase() && /[A-ZÀ-Ý]{3}/.test(l) && l.length < 40) { section = l; continue; }
    if (items.length) items[items.length - 1].extra.push(l);
  }
  // keep printed order by number when numbers were read (Live Text may read two columns out of order)
  if (items.every(i => i.no !== null)) items.sort((a, b) => a.no - b.no);
  const keyed = new Map(producers.map(p => [wordKey(p.name), p]));
  const findP = words => {
    for (let k = words.length; k >= 1; k--) {
      const cand = words.slice(0, k).join(' ');
      const P = pMap.get(fold(cand)) || keyed.get(wordKey(cand));
      if (P) return { P, rest: words.slice(k).join(' ') };
    }
    return null;
  };
  return items.map(it => {
    const name = it.name.replace(/\s+[-–—]\s+/g, ' – ');
    const words = name.replace(/ – /g, ' ').split(' ');
    let producer = '', wine = '', appellation = '';
    const hit = findP(words);
    if (hit) { producer = hit.P.name; wine = hit.rest; }
    else if (name.includes(' – ')) { [producer, wine] = name.split(' – ', 2); }
    else { const c = COLOURS.exec(name); producer = c ? name.slice(0, c.index) : name; wine = c ? c[1] : ''; }
    wine = wine.replace(/^[-–—\s]+/, '').trim();
    if (hit) {
      const fw = fold(wine);
      const e = hit.P.ents.find(x => x.fw === fw && x.a) || hit.P.ents.filter(x => x.a).sort((a, b) => (b.i.length + b.own) - (a.i.length + a.own))[0];
      if (e) appellation = e.a;
    }
    const ex = it.extra.join(' ');
    if (!appellation && / [-–—] /.test(ex)) appellation = ex.split(/ [-–—] /).pop().trim();
    return { no: it.no, year: it.year, producer: producer.trim(), wine, appellation, extra: ex, known: !!hit, use: true };
  });
}
let imported = [];
function renderImport() {
  const el = $('#imp-result');
  if (!imported.length) { el.innerHTML = '<div class="card"><p>No wines found. Each wine needs to be on its own line, ideally with its vintage, e.g. "3 2020 Producer Name Wine Name".</p></div>'; return; }
  el.innerHTML = `<div class="card"><h2>${imported.length} wines</h2><p>Untick anything that isn't a wine. You can correct details later in each note. <span style="color:var(--ok)">●</span> winery found in your database.</p>` +
    imported.map((w, i) => `<label class="radio" style="border-top:1px solid var(--line);padding:8px 0"><input type="checkbox" data-i="${i}" ${w.use ? 'checked' : ''}><span><b>${w.no ?? i + 1}.</b> ${w.known ? '<span style="color:var(--ok)">●</span> ' : ''}${esc(w.producer)}${w.wine ? ' · ' + esc(w.wine) : ''} ${esc(w.year)}<br><small style="color:var(--muted)">${esc(w.appellation || 'AOC not known')}${w.extra ? ' · ' + esc(w.extra) : ''}</small></span></label>`).join('') +
    `<div class="row" style="margin-top:10px"><button class="btn primary" id="imp-add">Add to session</button></div></div>`;
  el.querySelectorAll('input[type=checkbox]').forEach(c => c.onchange = () => { imported[+c.dataset.i].use = c.checked; });
  $('#imp-add').onclick = addImported;
}
async function addImported() {
  const list = imported.filter(w => w.use);
  if (!list.length) { toast('Nothing ticked.'); return; }
  const date = $('#imp-date').value || todayISO();
  const t0 = Date.now(); let first = null;
  list.forEach((w, i) => {
    const n = newNote({ date, producer: w.producer, appellation: w.appellation, wine: w.wine, year: w.year });
    n.created = t0 + i; // keeps the printed order in the session list
    persist(n); if (!first) first = n;
  });
  await flush(); indexRef();
  $('#imp-text').value = ''; imported = []; $('#imp-result').innerHTML = '';
  toast(`Added ${list.length} wines.`);
  openNote(first, 'note');
}
$('#go-import').onclick = () => { $('#imp-date').value = todayISO(); $('#imp-result').innerHTML = ''; show('import'); };
$('#import-back').onclick = () => { renderList(); show('list'); };
$('#imp-preview').onclick = () => { imported = parseList($('#imp-text').value); renderImport(); };

// ---------------- start ----------------
(async function start() {
  await loadAll();
  await loadRef();
  renderList();
  if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => { });
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    const hadController = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (hadController) { reloadWhenSafe = true; reloadIfSafe(); } });
    navigator.serviceWorker.register('sw.js').then(r => {
      // check for a new version whenever the app comes back to the front
      document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') r.update().catch(() => { }); });
    }).catch(() => { });
  }
})();

})();
