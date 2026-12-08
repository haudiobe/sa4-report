/**
 * Issue #38: synthetic .xlsx workbooks for the uploaded-agenda tests, written as real ZIP bytes (stored entries), so
 * the REAL reader of Code.js (Utilities.unzip of tests/helpers/fake-zip.js, regex XML) reads them as it would a file
 * saved by Excel. Nothing here comes from a real agenda: every title is synthetic.
 *
 *   xlsx({ sheets: [{ name, rows }], parts, contentTypes, externalLink })  -> Buffer
 *   POST_MEETING_ROWS()  -> the rows of a shared post-meeting agenda: Audio 1.x, MBS 2.x, Video 3.x, RTC 4.x, 6G 5.x
 *                           with the nested items 5.5.1 - 5.5.14 (the structure of the agenda of issue #38)
 *
 * A row is [A, B]; a cell is a string (a shared string), null (empty) or an object:
 *   { inline: 'text' }  an inline string        { num: '1.1' }    a number cell
 *   { formula: 'A1', value: '1.1' }              { error: '#REF!' }
 *   { raw: '<c r="A1" .../>' }                   the cell's XML as given
 */

const zlib = require('zlib');

const crc32 = (buf) => (zlib.crc32 ? zlib.crc32(buf) : (() => {
  let c = ~0;
  for (let i = 0; i < buf.length; i++) { c ^= buf[i]; for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xEDB88320 & -(c & 1)); }
  return ~c >>> 0;
})()) >>> 0;

/** A ZIP of stored entries: [{ name, data (string | Buffer) }]. */
function zip(entries) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  entries.forEach((e) => {
    const name = Buffer.from(e.name, 'utf8');
    const data = Buffer.isBuffer(e.data) ? e.data : Buffer.from(String(e.data), 'utf8');
    const crc = crc32(data);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(20, 4); local.writeUInt16LE(0, 6); local.writeUInt16LE(0, 8);
    local.writeUInt32LE(0, 10); local.writeUInt32LE(crc, 14); local.writeUInt32LE(data.length, 18); local.writeUInt32LE(data.length, 22);
    local.writeUInt16LE(name.length, 26); local.writeUInt16LE(0, 28);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0); central.writeUInt16LE(20, 4); central.writeUInt16LE(20, 6); central.writeUInt16LE(0, 8); central.writeUInt16LE(0, 10);
    central.writeUInt32LE(0, 12); central.writeUInt32LE(crc, 16); central.writeUInt32LE(data.length, 20); central.writeUInt32LE(data.length, 24);
    central.writeUInt16LE(name.length, 28); central.writeUInt16LE(0, 30); central.writeUInt16LE(0, 32); central.writeUInt16LE(0, 34);
    central.writeUInt16LE(0, 36); central.writeUInt32LE(0, 38); central.writeUInt32LE(offset, 42);
    locals.push(local, name, data);
    centrals.push(central, name);
    offset += 30 + name.length + data.length;
  });
  const cd = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat(locals.concat([cd, end]));
}

const esc = (s) => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

function xlsx(options) {
  const o = options || {};
  const sheets = o.sheets || [{ name: 'Feuil1', rows: POST_MEETING_ROWS() }];
  const shared = [];
  const sharedIndex = (s) => { let i = shared.indexOf(s); if (i === -1) { shared.push(s); i = shared.length - 1; } return i; };
  const cell = (ref, v) => {
    if (v === null || v === undefined) return '';
    if (typeof v === 'string') return '<c r="' + ref + '" t="s"><v>' + sharedIndex(v) + '</v></c>';
    if (v.raw !== undefined) return v.raw;
    if (v.inline !== undefined) return '<c r="' + ref + '" t="inlineStr"><is><t>' + esc(v.inline) + '</t></is></c>';
    if (v.num !== undefined) return '<c r="' + ref + '"><v>' + esc(v.num) + '</v></c>';
    if (v.formula !== undefined) return '<c r="' + ref + '" t="str"><f>' + esc(v.formula) + '</f><v>' + esc(v.value || '') + '</v></c>';
    if (v.error !== undefined) return '<c r="' + ref + '" t="e"><v>' + esc(v.error) + '</v></c>';
    throw new Error('cell ' + ref);
  };
  const sheetXml = (rows) => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
    rows.map((row, i) => '<row r="' + (i + 1) + '">' + (row || []).map((v, k) => cell(String.fromCharCode(65 + k) + (i + 1), v)).join('') + '</row>').join('') +
    '</sheetData></worksheet>';
  const sheetParts = sheets.map((s, i) => ({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: s.xml !== undefined ? s.xml : sheetXml(s.rows) }));
  const workbook = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
    sheets.map((s, i) => '<sheet name="' + esc(s.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>';
  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheets.map((s, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') +
    (o.externalLink ? '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' + esc(o.externalLink) + '" TargetMode="External"/>' : '') +
    '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>';
  const sst = () => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="' + shared.length + '" uniqueCount="' + shared.length + '">' +
    shared.map((s) => '<si><t xml:space="preserve">' + esc(s) + '</t></si>').join('') + '</sst>';
  const types = o.contentTypes || ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>');
  const entries = [{ name: '[Content_Types].xml', data: types }, { name: 'xl/workbook.xml', data: workbook }, { name: 'xl/_rels/workbook.xml.rels', data: rels }]
    .concat(sheetParts);
  entries.push({ name: 'xl/sharedStrings.xml', data: sst() });
  (o.parts || []).forEach((p) => entries.push(p));
  return zip(entries);
}

/**
 * A shared agenda of five SWG sections after a plenary meeting (synthetic titles), as issue #38 describes it: a title
 * row, then 1.0 - 5.0 with their items; the 6G section has 5.5 with the nested items 5.5.1 - 5.5.14.
 */
function POST_MEETING_ROWS() {
  const rows = [['Synthetic shared agenda of the SWG meetings after a plenary', null], [null, null]];
  const section = (root, name, work) => {
    rows.push([root + '.0', name + ' SWG meeting']);
    rows.push([root + '.1', 'Opening of the session']);
    rows.push([root + '.2', 'Approval of the agenda']);
    work.forEach((w, i) => rows.push([root + '.' + (i + 3), w]));
    rows.push([root + '.' + (work.length + 3), 'Close of the session']);
  };
  section(1, 'Audio', ['Audio topic A', 'Audio topic B', 'Audio topic C', 'Audio topic D', 'Audio liaison statements']);
  section(2, 'MBS', ['MBS topic A', 'MBS topic B']);
  section(3, 'Video', ['Video topic A', 'Video topic B', 'Video topic C']);
  section(4, 'RTC', ['RTC topic A', 'RTC topic B']);
  rows.push(['5.0', '6G SWG meeting']);
  rows.push(['5.1', 'Opening of the session']);
  rows.push(['5.2', 'Approval of the agenda']);
  rows.push(['5.3', '6G media study overview']);
  rows.push(['5.4', '6G liaison statements']);
  rows.push(['5.5', '6G media study key issues']);
  for (let k = 1; k <= 14; k++) rows.push(['5.5.' + k, '6G key issue ' + k]);
  rows.push(['5.6', 'Close of the session']);
  rows.push([null, null]);
  rows.push(['Note', 'Synthetic footnote row without a number']);
  return rows;
}

module.exports = { xlsx, zip, POST_MEETING_ROWS };
