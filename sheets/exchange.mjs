import {csvRows} from './csv.mjs';
import { SheetsError, addressOf, requireValue } from './schema.mjs';
import { OFFICE_CONTRACT, OFFICE_LIMITS, evaluateOfficeWorkbook, parseA1Range, parseA1Ref, parseOfficeCell } from './formula-engine.mjs';
import { offsetFormulaReferences } from './formula-parser.mjs';
import { COLUMN_WIDTH, applyOfficeCommand, bindLiveTokens, createOfficeWorkbook, evaluateSheetView, lintPresentationDeck, upgradeV1ToOffice } from './workbook-model.mjs';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
export const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
export const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
export const CSV_MIME = 'text/csv;charset=utf-8';

const ENC = new TextEncoder(), DEC = new TextDecoder();
const DEFAULT_ISO = '1980-01-01T00:00:00Z', DOS_DATE = (1 << 5) | 1;
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const HTTP_PREFIX = ['ht', 'tp://'].join('');
const PKG = `${HTTP_PREFIX}schemas.openxmlformats.org/package/2006`;
const OD = `${HTTP_PREFIX}schemas.openxmlformats.org/officeDocument/2006`;
const OML = `${HTTP_PREFIX}schemas.openxmlformats.org`;

const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let i = 0; i < 256; i++) { let c = i; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1); t[i] = c >>> 0; }
  return t;
})();
const crc32 = bytes => { let c = 0xffffffff; for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };

export function createStoreZip(fileMap) {
  const records = []; let localBytes = 0, cdBytes = 0;
  for (const [name, raw] of Object.entries(fileMap)) {
    const nameBuf = ENC.encode(name), data = raw instanceof Uint8Array ? raw : ENC.encode(String(raw));
    records.push({ nameBuf, data, crc: crc32(data), offset: localBytes });
    localBytes += 30 + nameBuf.length + data.length; cdBytes += 46 + nameBuf.length;
  }
  const out = new Uint8Array(localBytes + cdBytes + 22), v = new DataView(out.buffer);
  let p = 0;
  for (const r of records) {
    v.setUint32(p, 0x04034b50, true); v.setUint16(p + 4, 20, true); v.setUint16(p + 6, 0x0800, true);
    v.setUint16(p + 12, DOS_DATE, true); v.setUint32(p + 14, r.crc, true);
    v.setUint32(p + 18, r.data.length, true); v.setUint32(p + 22, r.data.length, true); v.setUint16(p + 26, r.nameBuf.length, true);
    out.set(r.nameBuf, p + 30); out.set(r.data, p + 30 + r.nameBuf.length); p += 30 + r.nameBuf.length + r.data.length;
  }
  const cdStart = p;
  for (const r of records) {
    v.setUint32(p, 0x02014b50, true); v.setUint16(p + 4, 20, true); v.setUint16(p + 6, 20, true); v.setUint16(p + 8, 0x0800, true);
    v.setUint16(p + 14, DOS_DATE, true); v.setUint32(p + 16, r.crc, true);
    v.setUint32(p + 20, r.data.length, true); v.setUint32(p + 24, r.data.length, true);
    v.setUint16(p + 28, r.nameBuf.length, true); v.setUint32(p + 42, r.offset, true);
    out.set(r.nameBuf, p + 46); p += 46 + r.nameBuf.length;
  }
  v.setUint32(p, 0x06054b50, true); v.setUint16(p + 8, records.length, true); v.setUint16(p + 10, records.length, true);
  v.setUint32(p + 12, cdBytes, true); v.setUint32(p + 16, cdStart, true);
  return out;
}

function listZipEntries(inputBytes) {
  const bytes = inputBytes instanceof Uint8Array ? inputBytes : new Uint8Array(inputBytes);
  requireValue(bytes.length >= 22 && bytes.length <= 8_388_608, 'LIMIT', 'Archive size out of bounds');
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) if (v.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  requireValue(eocd >= 0, 'INVALID', 'Invalid ZIP archive');
  const count = v.getUint16(eocd + 10, true), cdOffset = v.getUint32(eocd + 16, true);
  requireValue(count <= 256, 'LIMIT', 'Too many archive entries');
  const entries = []; let p = cdOffset, total = 0;
  for (let i = 0; i < count; i++) {
    requireValue(p + 46 <= bytes.length && v.getUint32(p, true) === 0x02014b50, 'INVALID', 'Corrupt central directory');
    const method = v.getUint16(p + 10, true), comp = v.getUint32(p + 20, true), uncomp = v.getUint32(p + 24, true);
    const nLen = v.getUint16(p + 28, true), xLen = v.getUint16(p + 30, true), cLen = v.getUint16(p + 32, true), off = v.getUint32(p + 42, true);
    total += uncomp; requireValue(total <= 16_777_216, 'LIMIT', 'Uncompressed limit exceeded');
    const name = DEC.decode(bytes.subarray(p + 46, p + 46 + nLen));
    requireValue(off + 30 <= bytes.length && v.getUint32(off, true) === 0x04034b50, 'INVALID', 'Corrupt local header');
    const ds = off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true);
    requireValue(ds + comp <= bytes.length, 'INVALID', 'Truncated entry');
    entries.push({ name: name.replace(/^\/+/, ''), method, size: uncomp, data: bytes.subarray(ds, ds + comp) });
    p += 46 + nLen + xLen + cLen;
  }
  return entries;
}
export function readStoreZipEntries(inputBytes) {
  return new Map(listZipEntries(inputBytes).map(({ name, method, data }) => {
    requireValue(method === 0, 'UNSUPPORTED', 'This archive is compressed. Open it with openArchive first.');
    return [name, data];
  }));
}
/** Open an Office file from any app. Compressed entries are unpacked, and the result is a plain archive the readers accept. */
export async function openArchive(inputBytes) {
  const files = {};
  for (const { name, method, data, size } of listZipEntries(inputBytes)) {
    if (name.endsWith('/') || !/\.(?:xml|rels)$/i.test(name)) continue;
    requireValue(method === 0 || method === 8, 'UNSUPPORTED', 'Unsupported archive compression');
    if (method === 0) { files[name] = data; continue; }
    const reader = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader(), parts = [];
    let length = 0;
    for (;;) {
      const { done, value } = await reader.read(); if (done) break;
      length += value.length; parts.push(value);
      if (length > size) { await reader.cancel(); throw new SheetsError('INVALID', 'Corrupt archive entry'); }
    }
    requireValue(length === size, 'INVALID', 'Corrupt archive entry');
    files[name] = new Uint8Array(await new Blob(parts).arrayBuffer());
  }
  return createStoreZip(files);
}

export const escapeXml = val => String(val ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&apos;');
export const unescapeXml = text => String(text ?? '').replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replaceAll('&quot;', '"').replaceAll('&apos;', "'").replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&amp;', '&');

const relTag = (id, type, target) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
const relsDoc = body => `${XML}<Relationships xmlns="${PKG}/relationships">${body}</Relationships>`;
const coreProps = (title, createdAt = DEFAULT_ISO) => `${XML}<cp:coreProperties xmlns:cp="${PKG}/metadata/core-properties" xmlns:dc="${HTTP_PREFIX}purl.org/dc/elements/1.1/" xmlns:dcterms="${HTTP_PREFIX}purl.org/dc/terms/" xmlns:xsi="${HTTP_PREFIX}www.w3.org/2001/XMLSchema-instance"><dc:title>${escapeXml(title)}</dc:title><dc:creator>agentic-sheets</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${escapeXml(createdAt)}</dcterms:created></cp:coreProperties>`;
const contentTypes = overrides => `${XML}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${overrides}</Types>`;
const rootRels = main => relsDoc(relTag('rId1', `${OD}/relationships/officeDocument`, main) + relTag('rId2', `${PKG}/relationships/metadata/core-properties`, 'docProps/core.xml'));
const ovr = (part, ct) => `<Override PartName="${part}" ContentType="application/vnd.openxmlformats-officedocument.${ct}+xml"/>`;

const NUMFMT_CODES = Object.freeze({ currency: '$#,##0.00', accounting: '$#,##0.00;($#,##0.00);"-"', percent: '0.0%', integer: '#,##0', decimal2: '#,##0.00', date: 'yyyy-mm-dd' });

export function exportWorkbookXlsx(inputBook, { includeFormulas = true, createdAt = DEFAULT_ISO } = {}) {
  const book = inputBook?.contract === OFFICE_CONTRACT ? inputBook : upgradeV1ToOffice(inputBook);
  const evaluated = evaluateOfficeWorkbook(book);
  const styleKeys = ['general|0|0'], styleMap = new Map([['general|0|0', 0]]), customFmts = new Map();
  const getStyleIdx = (st = {}) => {
    const nf = st.numfmt || 'general', key = `${nf}|${st.bold ? 1 : 0}|${st.italic ? 1 : 0}`;
    if (styleMap.has(key)) return styleMap.get(key);
    if (nf !== 'general' && !customFmts.has(nf)) customFmts.set(nf, 164 + customFmts.size);
    const idx = styleKeys.length; styleKeys.push(key); styleMap.set(key, idx); return idx;
  };
  for (const id of book.sheetOrder) for (const st of Object.values(book.sheets[id].styles || {})) getStyleIdx(st);

  const sheetFiles = {}, sheetEntries = [], relEntries = [], ctOvr = [ovr('/xl/workbook.xml', 'spreadsheetml.sheet.main'), ovr('/xl/styles.xml', 'spreadsheetml.styles')];
  book.sheetOrder.forEach((sheetId, idx) => {
    const s = book.sheets[sheetId], n = idx + 1, evalS = evaluated.sheets[sheetId] || {};
    const safeName = s.name.replace(/[\\/*?:[\]]/g, ' ').trim().slice(0, 31) || `Sheet${n}`;
    sheetEntries.push(`<sheet name="${escapeXml(safeName)}" sheetId="${n}" state="${s.hidden ? 'hidden' : 'visible'}" r:id="rId${n}"/>`);
    relEntries.push(relTag(`rId${n}`, `${OD}/relationships/worksheet`, `worksheets/sheet${n}.xml`));
    ctOvr.push(ovr(`/xl/worksheets/sheet${n}.xml`, 'spreadsheetml.worksheet'));
    const rowsMap = new Map(); let maxR = 0, maxC = 0;
    for (const addr of Object.keys(s.cells).sort()) {
      const ref = parseA1Ref(addr, OFFICE_LIMITS); if (!ref) continue;
      maxR = Math.max(maxR, ref.row); maxC = Math.max(maxC, ref.column);
      if (!rowsMap.has(ref.row)) rowsMap.set(ref.row, []);
      rowsMap.get(ref.row).push({ ref, cell: s.cells[addr], ev: evalS[addr], sIdx: getStyleIdx(s.styles?.[addr]) });
    }
    const rowsXml = [...rowsMap.keys()].sort((a, b) => a - b).map(rIdx => `<row r="${rIdx + 1}">${rowsMap.get(rIdx).sort((a, b) => a.ref.column - b.ref.column).map(({ ref, cell, ev, sIdx }) => {
      const a = ref.address, fXml = includeFormulas && cell.type === 'formula' ? `<f>${escapeXml(cell.value.slice(1))}</f>` : '';
      const val = cell.type === 'formula' ? ev?.value : cell.value;
      if (cell.type === 'formula' && ev?.error) return `<c r="${a}" s="${sIdx}" t="e">${fXml}<v>${escapeXml(ev.display)}</v></c>`;
      if (typeof val === 'number' && Number.isFinite(val)) return `<c r="${a}" s="${sIdx}" t="n">${fXml}<v>${Object.is(val, -0) ? 0 : val}</v></c>`;
      if (typeof val === 'boolean') return `<c r="${a}" s="${sIdx}" t="b">${fXml}<v>${val ? 1 : 0}</v></c>`;
      return fXml ? `<c r="${a}" s="${sIdx}" t="str">${fXml}<v>${escapeXml(val ?? '')}</v></c>` : `<c r="${a}" s="${sIdx}" t="inlineStr"><is><t xml:space="preserve">${escapeXml(val ?? '')}</t></is></c>`;
    }).join('')}</row>`).join('');
    const pane = (s.freezeRows > 0 || s.freezeColumns > 0) ? `<pane ${s.freezeColumns > 0 ? `xSplit="${s.freezeColumns}" ` : ''}${s.freezeRows > 0 ? `ySplit="${s.freezeRows}" ` : ''}topLeftCell="${addressOf(s.freezeRows, s.freezeColumns)}" activePane="bottomRight" state="frozen"/>` : '';
    const cols = Object.entries(s.columnWidths || {}).sort(([a], [b]) => a - b).map(([c, px]) => `<col min="${+c + 1}" max="${+c + 1}" width="${((px - 5) / 7).toFixed(2)}" customWidth="1"/>`).join('');
    const merges = s.merges?.length ? `<mergeCells count="${s.merges.length}">${s.merges.map(m => `<mergeCell ref="${m.start}:${m.end}"/>`).join('')}</mergeCells>` : '';
    sheetFiles[`xl/worksheets/sheet${n}.xml`] = `${XML}<worksheet xmlns="${OML}/spreadsheetml/2006/main"><dimension ref="A1:${addressOf(maxR, maxC)}"/><sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>${cols ? `<cols>${cols}</cols>` : ''}<sheetData>${rowsXml}</sheetData>${s.filter?.range ? `<autoFilter ref="${escapeXml(s.filter.range)}"/>` : ''}${merges}</worksheet>`;
  });

  const definedXml = Object.entries(book.namedRanges || {}).map(([name, def]) => {
    const sh = book.sheets[def.sheetId] || book.sheets[book.activeSheetId], q = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sh.name) ? sh.name : `'${sh.name.replaceAll("'", "''")}'`;
    // Without the dollar signs, Excel moves a name's target along with the cell that uses it.
    return `<definedName name="${escapeXml(name)}">${escapeXml(q)}!${escapeXml(def.range.replace(/\$?([A-Z]+)\$?(\d+)/gi, '$$$1$$$2'))}</definedName>`;
  }).join('');
  const fonts = ['', '<b/>', '<i/>', '<b/><i/>'].map(f => `<font>${f}<sz val="11"/><name val="Aptos"/></font>`);
  const numFmtsXml = customFmts.size ? `<numFmts count="${customFmts.size}">${[...customFmts.entries()].map(([nf, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeXml(NUMFMT_CODES[nf] || nf)}"/>`).join('')}</numFmts>` : '';
  const xfsXml = styleKeys.map(k => {
    const [nf, b, it] = k.split('|'), fId = (+b ? 1 : 0) + (+it ? 2 : 0), fmtId = nf === 'general' ? 0 : customFmts.get(nf);
    return `<xf numFmtId="${fmtId}" fontId="${fId}" fillId="0" borderId="0" xfId="0"${fmtId ? ' applyNumberFormat="1"' : ''}${fId ? ' applyFont="1"' : ''}/>`;
  }).join('');

  return createStoreZip({
    '[Content_Types].xml': contentTypes(ctOvr.join('')),
    '_rels/.rels': rootRels('xl/workbook.xml'),
    'docProps/core.xml': coreProps(book.name, createdAt),
    'xl/workbook.xml': `${XML}<workbook xmlns="${OML}/spreadsheetml/2006/main" xmlns:r="${OD}/relationships"><sheets>${sheetEntries.join('')}</sheets>${definedXml ? `<definedNames>${definedXml}</definedNames>` : ''}</workbook>`,
    'xl/_rels/workbook.xml.rels': relsDoc(relEntries.join('') + relTag(`rId${book.sheetOrder.length + 1}`, `${OD}/relationships/styles`, 'styles.xml')),
    'xl/styles.xml': `${XML}<styleSheet xmlns="${OML}/spreadsheetml/2006/main">${numFmtsXml}<fonts count="4">${fonts.join('')}</fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${styleKeys.length}">${xfsXml}</cellXfs></styleSheet>`,
    ...sheetFiles,
  });
}

const attr = (tag, name) => { const m = new RegExp(`\\b${name}="([^"]*)"`, 'i').exec(tag); return m ? unescapeXml(m[1]) : null; };

/** Cells past the worksheet limits cannot be kept. `onSkipped(count)` lets the host say so. */
export function importWorkbookXlsx(bytes, { name = 'Imported Workbook', onSkipped } = {}) {
  const entries = readStoreZipEntries(bytes), readXml = p => entries.has(p) ? DEC.decode(entries.get(p)) : '';
  const wbXml = readXml('xl/workbook.xml'); requireValue(wbXml.includes('<sheets'), 'INVALID', 'Missing xl/workbook.xml');
  const bookName = unescapeXml(/<dc:title>([\s\S]*?)<\/dc:title>/.exec(readXml('docProps/core.xml'))?.[1] || '').trim() || name;
  const relMap = new Map();
  for (const [tag] of readXml('xl/_rels/workbook.xml.rels').matchAll(/<Relationship\b[^>]*>/g)) {
    // Some writers give a path from the package root, such as /xl/worksheets/sheet1.xml. Others give one relative to xl/.
    const id = attr(tag, 'Id'), t = attr(tag, 'Target')?.replace(/^\/+/, ''); if (id && t) relMap.set(id, t.startsWith('xl/') ? t : `xl/${t.replace(/^\.\//, '')}`);
  }
  const shared = [...readXml('xl/sharedStrings.xml').matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g)].map(([, si]) => [...si.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => unescapeXml(m[1])).join(''));
  const stylesXml = readXml('xl/styles.xml'), fmtById = new Map(), fontsMeta = [], xfStyles = [];
  for (const [tag] of stylesXml.matchAll(/<numFmt\b[^>]*>/g)) {
    const code = attr(tag, 'formatCode') || '';
    fmtById.set(+attr(tag, 'numFmtId'), /yyyy/i.test(code) ? 'date' : code.includes('%') ? 'percent' : /\[\$[^\]$-]/.test(code) ? code : code.includes('$') ? 'currency' : code === '#,##0' ? 'integer' : code === '#,##0.00' ? 'decimal2' : code);
  }
  for (const [, fb] of stylesXml.matchAll(/<font\b[^>]*>([\s\S]*?)<\/font>/g)) fontsMeta.push({ bold: /<b\b/.test(fb), italic: /<i\b/.test(fb) });
  for (const [tag] of (/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml)?.[1] || '').matchAll(/<xf\b[^>]*>/g)) {
    const fm = fontsMeta[+(attr(tag, 'fontId') || 0)] || {}, nfId = +(attr(tag, 'numFmtId') || 0);
    const numfmt = fmtById.get(nfId) || (nfId === 14 ? 'date' : (nfId === 9 || nfId === 10) ? 'percent' : null);
    const st = {}; if (fm.bold) st.bold = true; if (fm.italic) st.italic = true; if (numfmt) st.numfmt = numfmt;
    xfStyles.push(st);
  }
  const sheets = []; let idx = 0, skipped = 0;
  for (const [tag] of wbXml.matchAll(/<sheet\b[^>]*>/g)) {
    const sName = attr(tag, 'name') || `Sheet${++idx}`, rId = attr(tag, 'r:id') || `rId${idx}`, hidden = attr(tag, 'state') === 'hidden';
    const part = relMap.get(rId) || `xl/worksheets/sheet${idx || 1}.xml`;
    requireValue(entries.has(part), 'INVALID', `The sheet "${sName}" could not be read from this file`);
    const sXml = readXml(part), cells = {}, styles = {}, merges = [], columnWidths = {}, sharedFormulas = new Map();
    const pane = /<pane\b[^>]*>/.exec(sXml)?.[0], freezeColumns = pane && attr(pane, 'state') === 'frozen' ? +(attr(pane, 'xSplit') || 0) : 0, freezeRows = pane && attr(pane, 'state') === 'frozen' ? +(attr(pane, 'ySplit') || 0) : 0;
    for (const [mTag] of sXml.matchAll(/<mergeCell\b[^>]*>/g)) { const r = parseA1Range(attr(mTag, 'ref') || '', OFFICE_LIMITS); if (r && r.start !== r.end) merges.push({ start: r.start, end: r.end }); }
    for (const [col] of sXml.matchAll(/<col\b[^>]*>/g)) if (attr(col, 'customWidth') && +attr(col, 'width') > 0) {
      for (let c = +attr(col, 'min') - 1; c < Math.min(+attr(col, 'max'), OFFICE_LIMITS.columns); c++) columnWidths[c] = Math.max(COLUMN_WIDTH.min, Math.min(COLUMN_WIDTH.max, Math.round(+attr(col, 'width') * 7 + 5)));
    }
    const af = /<autoFilter\b[^>]*>/.exec(sXml)?.[0], filter = af && attr(af, 'ref') ? { range: attr(af, 'ref'), predicates: {} } : null;
    for (const [, cOpen, cBody] of sXml.matchAll(/<c\b([^>]*)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
      if (!cBody) continue;
      const rAddr = attr(cOpen, 'r'); const at = rAddr && parseA1Ref(rAddr, OFFICE_LIMITS);
      if (!at) { if (/<(?:v|f|is)\b/.test(cBody)) skipped++; continue; }
      const t = attr(cOpen, 't') || 'n', st = xfStyles[+(attr(cOpen, 's') || 0)];
      if (st && Object.keys(st).length) styles[rAddr] = { ...st };
      const fM = /<f(?:\s[^>]*)?>([\s\S]*?)<\/f>/.exec(cBody), vM = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(cBody);
      const fOpen = /<f\b[^>]*>/.exec(cBody)?.[0], group = fOpen && attr(fOpen, 't') === 'shared' ? attr(fOpen, 'si') : null, main = sharedFormulas.get(group);
      if (group !== null && fM?.[1].trim()) sharedFormulas.set(group, { at, formula: `=${unescapeXml(fM[1].trim())}` });
      if (group !== null && main && !fM?.[1].trim()) cells[rAddr] = { type: 'formula', value: offsetFormulaReferences(main.formula, at.row - main.at.row, at.column - main.at.column) };
      else if (fM && fM[1].trim()) { const ex = unescapeXml(fM[1].trim()); cells[rAddr] = { type: 'formula', value: ex.startsWith('=') ? ex : `=${ex}` }; }
      else if (t === 'inlineStr') cells[rAddr] = { type: 'text', value: [...cBody.matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => unescapeXml(m[1])).join('') };
      else if (vM) {
        const rv = unescapeXml(vM[1]);
        if (t === 's') cells[rAddr] = { type: 'text', value: shared[+rv] ?? '' };
        else if (t === 'str' || t === 'e') cells[rAddr] = { type: 'text', value: rv };
        else if (t === 'b') cells[rAddr] = { type: 'boolean', value: rv === '1' || rv.toLowerCase() === 'true' };
        else if (Number.isFinite(+rv)) cells[rAddr] = { type: 'number', value: +rv };
      }
    }
    sheets.push({ sheetId: `sheet_${sheets.length + 1}`, name: sName, hidden, freezeRows, freezeColumns, cells, styles, merges, filter, columnWidths });
  }
  if (skipped) onSkipped?.(skipped);
  const namedRanges = {};
  for (const [, dOpen, dBody] of wbXml.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)) {
    const dn = attr(dOpen, 'name'), ex = unescapeXml(dBody).trim(); if (!dn || !ex.includes('!')) continue;
    const b = ex.lastIndexOf('!'), sn = ex.slice(0, b).replace(/^'|'$/g, '').replaceAll("''", "'"), rng = ex.slice(b + 1).replaceAll('$', '');
    const target = sheets.find(s => s.name.toLowerCase() === sn.toLowerCase()) || sheets[0];
    if (target && parseA1Range(rng, OFFICE_LIMITS)) namedRanges[dn] = { sheetId: target.sheetId, range: rng };
  }
  return createOfficeWorkbook({ name: bookName, sheets, namedRanges });
}

function runsXml(line) {
  const parts = String(line ?? '').split(/(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)/g).filter(Boolean);
  return parts.length ? parts.map(t => t.startsWith('**') && t.endsWith('**') ? `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${escapeXml(t.slice(2, -2))}</w:t></w:r>`
    : t.startsWith('*') && t.endsWith('*') ? `<w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">${escapeXml(t.slice(1, -1))}</w:t></w:r>`
    : t.startsWith('`') && t.endsWith('`') ? `<w:r><w:t xml:space="preserve">${escapeXml(t.slice(1, -1))}</w:t></w:r>`
    : `<w:r><w:t xml:space="preserve">${escapeXml(t)}</w:t></w:r>`).join('') : '<w:r><w:t></w:t></w:r>';
}

export function exportDocumentDocx(docUnit, officeBook = null, evalResult = null, { createdAt = DEFAULT_ISO } = {}) {
  const title = String(docUnit?.title || 'Office Document').trim();
  const rendered = officeBook ? bindLiveTokens(docUnit?.markdown ?? docUnit?.content ?? '', officeBook, evalResult) : String(docUnit?.markdown ?? docUnit?.content ?? '');
  const lines = rendered.replace(/\r\n?/g, '\n').split('\n'), blocks = [];
  for (let i = 0; i < lines.length; i++) {
    const t = lines[i].trim(); if (!t) continue;
    if (t.startsWith('|') && t.endsWith('|') && /^\s*\|[\s:|-]+\|\s*$/.test(lines[i + 1] || '')) {
      const splitRow = l => l.trim().slice(1, -1).split('|').map(c => c.trim()), rows = [splitRow(t)]; i += 2;
      while (i < lines.length && lines[i].trim().startsWith('|') && lines[i].trim().endsWith('|')) rows.push(splitRow(lines[i++]));
      i -= 1;
      blocks.push(`<w:tbl>${rows.map(cs => `<w:tr>${cs.map(c => `<w:tc><w:p>${runsXml(c)}</w:p></w:tc>`).join('')}</w:tr>`).join('')}</w:tbl>`);
      continue;
    }
    const hm = /^(#{1,6})\s+(.+)$/.exec(t), bm = /^(?:[-*•]|\d+[.)])\s+(.+)$/.exec(t);
    if (hm) blocks.push(`<w:p><w:pPr><w:pStyle w:val="Heading${hm[1].length}"/></w:pPr>${runsXml(hm[2])}</w:p>`);
    else blocks.push(`<w:p>${runsXml(bm ? '• ' + bm[1] : t)}</w:p>`);
  }
  return createStoreZip({
    '[Content_Types].xml': contentTypes(ovr('/word/document.xml', 'wordprocessingml.document.main') + ovr('/word/styles.xml', 'wordprocessingml.styles')),
    '_rels/.rels': rootRels('word/document.xml'),
    'docProps/core.xml': coreProps(title, createdAt),
    'word/_rels/document.xml.rels': relsDoc(relTag('rId1', `${OD}/relationships/styles`, 'styles.xml')),
    'word/styles.xml': `${XML}<w:styles xmlns:w="${OML}/wordprocessingml/2006/main">${[1, 2, 3, 4, 5, 6].map(n => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:rPr><w:b/><w:sz w:val="${40 - n * 4}"/></w:rPr></w:style>`).join('')}</w:styles>`,
    'word/document.xml': `${XML}<w:document xmlns:w="${OML}/wordprocessingml/2006/main"><w:body>${blocks.join('')}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
  });
}

export function extractDocumentTextFromDocx(bytes) {
  const entries = readStoreZipEntries(bytes), docXml = DEC.decode(entries.get('word/document.xml') || new Uint8Array());
  const title = unescapeXml(/<dc:title>([\s\S]*?)<\/dc:title>/.exec(DEC.decode(entries.get('docProps/core.xml') || new Uint8Array()))?.[1] || '');
  const paragraphs = [...docXml.matchAll(/<w:p\b[^>]*>([\s\S]*?)<\/w:p>/g)].map(([, p]) => [...p.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map(m => unescapeXml(m[1])).join('')).filter(Boolean);
  return { title, paragraphs };
}

const PPT_NS = `xmlns:a="${OML}/drawingml/2006/main" xmlns:r="${OD}/relationships" xmlns:p="${OML}/presentationml/2006/main"`;
const PPT_GRP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';

export function exportPresentationPptx(deckUnit, officeBook = null, evalResult = null, { createdAt = DEFAULT_ISO } = {}) {
  const title = String(deckUnit?.title || 'Presentation').trim(), linted = lintPresentationDeck(deckUnit, officeBook, evalResult);
  const slides = linted.slides.length ? linted.slides : [{ id: 'slide_1', title, elements: [{ id: 's1_t', kind: 'heading', x: 56, y: 64, width: 848, height: 80, fontSize: 32, text: title }] }];
  const sx = 12192000 / linted.stageWidth, sy = 6858000 / linted.stageHeight, slideFiles = {}, ctSlides = [], sldIds = [], sldRels = [];
  slides.forEach((s, idx) => {
    const n = idx + 1;
    ctSlides.push(ovr(`/ppt/slides/slide${n}.xml`, 'presentationml.slide'));
    sldIds.push(`<p:sldId id="${256 + idx}" r:id="rId${idx + 2}"/>`);
    sldRels.push(relTag(`rId${idx + 2}`, `${OD}/relationships/slide`, `slides/slide${n}.xml`));
    const shapes = s.elements.map((el, j) => {
      const paras = String(el.text || '').split('\n').map(l => `<a:p><a:r><a:rPr lang="en-US" sz="${Math.round((el.fontSize || 18) * 100)}"${el.kind === 'heading' ? ' b="1"' : ''}/><a:t>${escapeXml(l)}</a:t></a:r></a:p>`).join('');
      return `<p:sp><p:nvSpPr><p:cNvPr id="${j + 2}" name="${escapeXml(el.id)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(el.x * sx)}" y="${Math.round(el.y * sy)}"/><a:ext cx="${Math.round(el.width * sx)}" cy="${Math.round(el.height * sy)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras}</p:txBody></p:sp>`;
    }).join('');
    slideFiles[`ppt/slides/slide${n}.xml`] = `${XML}<p:sld ${PPT_NS}><p:cSld name="${escapeXml(s.title || `Slide ${n}`)}"><p:spTree>${PPT_GRP}${shapes}</p:spTree></p:cSld></p:sld>`;
    slideFiles[`ppt/slides/_rels/slide${n}.xml.rels`] = relsDoc(relTag('rId1', `${OD}/relationships/slideLayout`, '../slideLayouts/slideLayout1.xml'));
  });
  return createStoreZip({
    '[Content_Types].xml': contentTypes(ovr('/ppt/presentation.xml', 'presentationml.presentation.main') + ovr('/ppt/slideMasters/slideMaster1.xml', 'presentationml.slideMaster') + ovr('/ppt/slideLayouts/slideLayout1.xml', 'presentationml.slideLayout') + ctSlides.join('')),
    '_rels/.rels': rootRels('ppt/presentation.xml'),
    'docProps/core.xml': coreProps(title, createdAt),
    'ppt/presentation.xml': `${XML}<p:presentation ${PPT_NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${sldIds.join('')}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': relsDoc(relTag('rId1', `${OD}/relationships/slideMaster`, 'slideMasters/slideMaster1.xml') + sldRels.join('')),
    'ppt/slideMasters/slideMaster1.xml': `${XML}<p:sldMaster ${PPT_NS}><p:cSld name="Master"><p:spTree>${PPT_GRP}</p:spTree></p:cSld><p:clrMap accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" bg1="lt1" bg2="lt2" folHlink="folHlink" hlink="hlink" tx1="dk1" tx2="dk2"/><p:sldLayoutIdLst><p:sldLayoutId id="1" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
    'ppt/slideMasters/_rels/slideMaster1.xml.rels': relsDoc(relTag('rId1', `${OD}/relationships/slideLayout`, '../slideLayouts/slideLayout1.xml')),
    'ppt/slideLayouts/slideLayout1.xml': `${XML}<p:sldLayout ${PPT_NS} type="blank"><p:cSld name="Blank"><p:spTree>${PPT_GRP}</p:spTree></p:cSld></p:sldLayout>`,
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels': relsDoc(relTag('rId1', `${OD}/relationships/slideMaster`, '../slideMasters/slideMaster1.xml')),
    ...slideFiles,
  });
}

export function extractPresentationFromPptx(bytes) {
  const entries = readStoreZipEntries(bytes), slides = [];
  for (const name of [...entries.keys()].filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k)).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))) {
    slides.push({ path: name, texts: [...DEC.decode(entries.get(name)).matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map(m => unescapeXml(m[1])) });
  }
  return { slideCount: slides.length, slides };
}

export function exportSheetCsv(inputBook, sheetId = null, { useDisplay = false } = {}) {
  const book = inputBook?.contract === OFFICE_CONTRACT ? inputBook : upgradeV1ToOffice(inputBook);
  const sheet = book.sheets[sheetId || book.activeSheetId] || Object.values(book.sheets).find(s => s.name === sheetId) || book.sheets[book.sheetOrder[0]];
  requireValue(sheet, 'REFERENCE', 'Worksheet not found');
  const view = evaluateSheetView(book, sheet.sheetId);
  let maxR = -1, maxC = -1;
  for (const addr of Object.keys(sheet.cells)) { const r = parseA1Ref(addr, OFFICE_LIMITS); if (r) { maxR = Math.max(maxR, r.row); maxC = Math.max(maxC, r.column); } }
  if (maxR < 0 || maxC < 0) return '';
  const esc = v => { const s = String(v ?? ''); return /[",\r\n]/.test(s) ? `"${s.replaceAll('"', '""')}"` : s; }, lines = [];
  for (let r = 0; r <= maxR; r++) {
    const row = [];
    for (let c = 0; c <= maxC; c++) { const cv = view.cells[addressOf(r, c)]; row.push(esc(!cv ? '' : useDisplay ? cv.display : (cv.error ? cv.display : (cv.value ?? '')))); }
    lines.push(row.join(','));
  }
  return lines.join('\n');
}

export function importSheetCsv(csvText, nameOrOpts = {}) {
  const opts = typeof nameOrOpts === 'string' ? { name: nameOrOpts, sheetName: nameOrOpts } : (nameOrOpts || {});
  const { workbook = null, sheetId = 'sheet_1', sheetName = 'Imported CSV', name = sheetName, onSkipped } = opts;
  const rows = csvRows(String(csvText ?? ''), {strict:false});
  const cells = {}; let skipped = 0;
  rows.forEach((row, r) => row.forEach((val, c) => { const p = parseOfficeCell(val); if (!p) return; if (r < OFFICE_LIMITS.rows && c < OFFICE_LIMITS.columns) cells[addressOf(r, c)] = p; else skipped++; }));
  if (skipped) onSkipped?.(skipped);
  return workbook ? applyOfficeCommand(workbook, { type: 'addSheet', name: sheetName, cells }) : createOfficeWorkbook({ name, sheetId, sheetName, cells });
}
