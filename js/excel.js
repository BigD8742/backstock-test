// A small Excel writer and reader, so the app needs no outside library. One sheet, text, numbers, dates and times.
// Used for the bar counts: the floor analysis only opens real Excel files.
const text = new TextEncoder(), xml = v => String(v).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const ZERO = Date.UTC(1899, 11, 30), pad = n => String(n).padStart(2, '0');
// '2026-05-23' or '2026-05-23 19:54:10' (store time) to Excel's day number, and back
const toSerial = s => { const [y, m, d, h = 0, min = 0, sec = 0] = s.split(/[-: T]/).map(Number); return (Date.UTC(y, m - 1, d, h, min, sec) - ZERO) / 864e5; };
export const fromSerial = n => { const t = new Date(ZERO + Math.round(n * 86400) * 1000); return `${t.getUTCFullYear()}-${pad(t.getUTCMonth() + 1)}-${pad(t.getUTCDate())} ${pad(t.getUTCHours())}:${pad(t.getUTCMinutes())}:${pad(t.getUTCSeconds())}`; };
const TABLE = Array.from({ length: 256 }, (_, n) => { for (let k = 0; k < 8; k++) n = n & 1 ? 0xedb88320 ^ (n >>> 1) : n >>> 1; return n >>> 0; });
const crc = b => { let c = ~0; for (const x of b) c = TABLE[(c ^ x) & 255] ^ (c >>> 8); return ~c >>> 0; };
const column = i => { let s = ''; for (i++; i; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };

function zip(files) {
  const parts = [], list = []; let at = 0;
  for (const [name, content] of Object.entries(files)) {
    const n = text.encode(name), b = text.encode(content), same = [20, 0x800, 0, 0, 0x21, [crc(b)], [b.length], [b.length], n.length, 0];   // plain numbers take 2 bytes, those in [ ] take 4
    const pack = (sign, fields) => { const out = [[sign], ...fields], v = new DataView(new ArrayBuffer(out.reduce((t, x) => t + (Array.isArray(x) ? 4 : 2), 0))); let p = 0; for (const x of out) if (Array.isArray(x)) { v.setUint32(p, x[0], true); p += 4; } else { v.setUint16(p, x, true); p += 2; } return new Uint8Array(v.buffer); };
    const head = pack(0x04034b50, same);
    list.push(pack(0x02014b50, [20, ...same, 0, 0, 0, [0], [at]]), n); parts.push(head, n, b); at += head.length + n.length + b.length;
    zip.pack = pack;
  }
  const size = list.reduce((t, x) => t + x.length, 0), count = Object.keys(files).length;
  return new Blob([...parts, ...list, zip.pack(0x06054b50, [0, 0, count, count, [size], [at], 0])], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

// rows: the first one is the headings. A cell is text, a number, { date: '2026-05-23' } or { time: '2026-05-23 19:54:10' }
export function writeXlsx(sheet, rows) {
  const cell = (v, r, c, head) => { const at = `${column(c)}${r + 1}`;
    if (v == null || v === '') return '';
    if (typeof v === 'number') return `<c r="${at}"><v>${v}</v></c>`;
    if (v.date || v.time) return `<c r="${at}" s="${v.date ? 1 : 2}"><v>${toSerial(v.date || v.time)}</v></c>`;
    return `<c r="${at}" t="inlineStr"${head ? ' s="3"' : ''}><is><t xml:space="preserve">${xml(v)}</t></is></c>`; };
  const top = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', pack = 'http://schemas.openxmlformats.org/package/2006', type = 'application/vnd.openxmlformats-officedocument.spreadsheetml';
  return zip({
    '[Content_Types].xml': `${top}<Types xmlns="${pack}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${type}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="${type}.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="${type}.styles+xml"/></Types>`,
    '_rels/.rels': `${top}<Relationships xmlns="${pack}/relationships"><Relationship Id="rId1" Type="${rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `${top}<workbook xmlns="${main}" xmlns:r="${rel}"><sheets><sheet name="${xml(sheet)}" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `${top}<Relationships xmlns="${pack}/relationships"><Relationship Id="rId1" Type="${rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${rel}/styles" Target="styles.xml"/></Relationships>`,
    'xl/styles.xml': `${top}<styleSheet xmlns="${main}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="22" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`,
    'xl/worksheets/sheet1.xml': `${top}<worksheet xmlns="${main}"><cols><col min="1" max="${Math.max(...rows.map(r => r.length))}" width="17" customWidth="1"/></cols><sheetData>${rows.map((r, i) => `<row r="${i + 1}">${r.map((v, c) => cell(v, i, c, !i)).join('')}</row>`).join('')}</sheetData></worksheet>`,
  });
}

// The rows of one sheet, as text and numbers (dates stay Excel's day numbers). Uses the sheet with this name, or else the first one.
export async function readXlsx(file, sheet) {
  const bytes = new Uint8Array(await file.arrayBuffer()), v = new DataView(bytes.buffer), bad = () => new Error('This is not an Excel file. In Google Sheets, pick File, Download, Microsoft Excel (.xlsx).');
  let end = bytes.length - 22; while (end >= 0 && v.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0) throw bad();
  const files = {};
  for (let i = v.getUint16(end + 10, true), p = v.getUint32(end + 16, true); i > 0; i--) {
    const n = v.getUint16(p + 28, true), name = new TextDecoder().decode(bytes.subarray(p + 46, p + 46 + n));
    files[name] = { how: v.getUint16(p + 10, true), size: v.getUint32(p + 20, true), at: v.getUint32(p + 42, true) };
    p += 46 + n + v.getUint16(p + 30, true) + v.getUint16(p + 32, true);
  }
  const open = async name => { const f = files[name]; if (!f) return null;
    const from = f.at + 30 + v.getUint16(f.at + 26, true) + v.getUint16(f.at + 28, true), b = bytes.subarray(from, from + f.size);
    const s = f.how ? await new Response(new Blob([b]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text() : new TextDecoder().decode(b);
    return new DOMParser().parseFromString(s, 'application/xml'); };
  const all = (el, tag) => [...el.getElementsByTagNameNS('*', tag)], words = el => all(el, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
  const book = await open('xl/workbook.xml'), links = await open('xl/_rels/workbook.xml.rels');
  if (!book || !links) throw bad();
  const sheets = all(book, 'sheet'), pick = sheets.find(s => s.getAttribute('name') === sheet) || sheets[0], id = [...pick.attributes].find(a => a.localName === 'id' && a.prefix)?.value;
  const target = all(links, 'Relationship').find(r => r.getAttribute('Id') === id)?.getAttribute('Target') || '', page = await open(target.startsWith('/') ? target.slice(1) : `xl/${target}`);
  if (!page) throw bad();
  const shared = await open('xl/sharedStrings.xml'), strings = shared ? all(shared, 'si').map(words) : [];
  return all(page, 'row').map(r => { const out = [];
    for (const c of all(r, 'c')) { const i = [...(c.getAttribute('r') || '').replace(/\d/g, '')].reduce((t, x) => t * 26 + x.charCodeAt(0) - 64, 0) - 1, t = c.getAttribute('t'), val = all(c, 'v')[0]?.textContent;
      out[i < 0 ? out.length : i] = t === 's' ? strings[val] : t === 'inlineStr' ? words(c) : val == null || val === '' ? null : t === 'str' || t === 'e' ? val : Number(val); }
    return Array.from(out, x => x ?? null); });
}
