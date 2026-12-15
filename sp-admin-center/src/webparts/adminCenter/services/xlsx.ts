/**
 * A minimal Excel workbook writer (.xlsx, one sheet) with no library: the header row in bold,
 * frozen and filterable, text kept as text (no formulas are ever written, so a title such as
 * "=HYPERLINK(…)" stays text), numbers as numbers. Compressed with the browser's own
 * CompressionStream when it has one, else stored uncompressed (still a valid file).
 */

/** Excel's own limits. */
export const XLSX_MAX_ROWS = 1048576;
export const XLSX_MAX_CELL = 32767;

const enc = new TextEncoder();

/** Characters XML 1.0 does not allow (Excel refuses the file when one is present). */
// eslint-disable-next-line no-control-regex
const BAD_XML = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

export function xmlText(v: string): string {
  return v.replace(BAD_XML, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** A1-style column name: 0 → A, 25 → Z, 26 → AA. */
export function colName(i: number): string {
  let s = '';
  for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) {
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  }
  return s;
}

function cellXml(v: unknown, ref: string, style: string): string {
  if (v === null || v === undefined || v === '') {
    return '';
  }
  if (typeof v === 'number' && isFinite(v)) {
    return `<c r="${ref}"${style}><v>${v}</v></c>`;
  }
  let s = v instanceof Date ? (isNaN(v.getTime()) ? '' : v.toISOString()) : String(v);
  if (s.length > XLSX_MAX_CELL) {
    s = s.substring(0, XLSX_MAX_CELL);
  }
  return `<c r="${ref}" t="inlineStr"${style}><is><t xml:space="preserve">${xmlText(s)}</t></is></c>`;
}

export function sheetXml(headers: string[], rows: unknown[][]): string {
  const parts: string[] = [];
  const widths = headers.map((h) => Math.min(60, Math.max(10, h.length + 2)));
  rows.slice(0, 200).forEach((r) =>
    r.forEach((v, i) => {
      if (i < widths.length) {
        widths[i] = Math.min(60, Math.max(widths[i], String(v === null || v === undefined ? '' : v).length + 2));
      }
    })
  );
  parts.push(
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
      '<cols>' +
      widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('') +
      '</cols><sheetData>'
  );
  parts.push(`<row r="1">${headers.map((h, i) => cellXml(h, `${colName(i)}1`, ' s="1"')).join('')}</row>`);
  rows.forEach((r, k) => {
    const n = k + 2;
    parts.push(`<row r="${n}">${r.map((v, i) => cellXml(v, `${colName(i)}${n}`, '')).join('')}</row>`);
  });
  const last = colName(Math.max(0, headers.length - 1));
  parts.push(`</sheetData><autoFilter ref="A1:${last}${rows.length + 1}"/></worksheet>`);
  return parts.join('');
}

function staticParts(sheetName: string): Array<[string, string]> {
  const name = xmlText(sheetName.replace(/[\\/?*[\]:]/g, ' ').substring(0, 31) || 'Sheet1');
  return [
    [
      '[Content_Types].xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'
    ],
    [
      '_rels/.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    ],
    [
      'xl/workbook.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        `<sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets></workbook>`
    ],
    [
      'xl/_rels/workbook.xml.rels',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'
    ],
    [
      'xl/styles.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '</styleSheet>'
    ]
  ];
}

// ---- zip ----------------------------------------------------------------------------------

let crcTable: Uint32Array | undefined;

export function crc32(data: Uint8Array): number {
  if (!crcTable) {
    crcTable = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      }
      crcTable[n] = c >>> 0;
    }
  }
  let crc = 0xffffffff;
  for (let i = 0; i < data.length; i++) {
    crc = crcTable[(crc ^ data[i]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

type Compressor = (data: Uint8Array) => Promise<Uint8Array>;

/** Raw deflate with the browser's CompressionStream, or undefined when it has none. */
function browserDeflate(): Compressor | undefined {
  const CS = (globalThis as unknown as { CompressionStream?: new (f: string) => unknown }).CompressionStream;
  if (!CS || typeof Response === 'undefined' || typeof Blob === 'undefined') {
    return undefined;
  }
  return async (data: Uint8Array) => {
    const stream = (new Blob([data]).stream() as unknown as { pipeThrough: (t: unknown) => ReadableStream }).pipeThrough(new CS('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  };
}

/** A zip archive: deflated when `deflate` is given, else stored. */
export async function zip(files: Array<[string, Uint8Array]>, deflate?: Compressor): Promise<Uint8Array> {
  const chunks: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let offset = 0;
  for (const [name, data] of files) {
    const nameBytes = enc.encode(name);
    const crc = crc32(data);
    let body = data;
    let method = 0;
    if (deflate) {
      try {
        const d = await deflate(data);
        if (d.length < data.length) {
          body = d;
          method = 8;
        }
      } catch {
        /* stored */
      }
    }
    const local = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0x0800, true); // UTF-8 names
    lv.setUint16(8, method, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, body.length, true);
    lv.setUint32(22, data.length, true);
    lv.setUint16(26, nameBytes.length, true);
    local.set(nameBytes, 30);
    const cen = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(cen.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0x0800, true);
    cv.setUint16(10, method, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, body.length, true);
    cv.setUint32(24, data.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    cen.set(nameBytes, 46);
    chunks.push(local, body);
    central.push(cen);
    offset += local.length + body.length;
  }
  const centralSize = central.reduce((n, c) => n + c.length, 0);
  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  const all = chunks.concat(central, [end]);
  const out = new Uint8Array(all.reduce((n, c) => n + c.length, 0));
  let p = 0;
  all.forEach((c) => {
    out.set(c, p);
    p += c.length;
  });
  return out;
}

/** The workbook's bytes. Throws when there are more rows than Excel can hold. */
export async function toXlsx(headers: string[], rows: unknown[][], sheetName = 'Sheet1', compress = true): Promise<Uint8Array> {
  if (rows.length + 1 > XLSX_MAX_ROWS) {
    throw new Error(`Too many rows for Excel (${rows.length.toLocaleString()}; the limit is ${(XLSX_MAX_ROWS - 1).toLocaleString()}). Use the CSV export or one row per site.`);
  }
  const files: Array<[string, Uint8Array]> = staticParts(sheetName).map(([n, x]) => [n, enc.encode(x)] as [string, Uint8Array]);
  files.splice(3, 0, ['xl/worksheets/sheet1.xml', enc.encode(sheetXml(headers, rows))]);
  return zip(files, compress ? browserDeflate() : undefined);
}

export async function downloadXlsx(fileName: string, headers: string[], rows: unknown[][], sheetName?: string): Promise<void> {
  const bytes = await toXlsx(headers, rows, sheetName);
  const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
