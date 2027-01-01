import {csvRows} from './csv.mjs';
import { EXCEL_EPOCH, SheetsError, addressOf, dataCell, isDateFormat, requireValue } from './schema.mjs';
import { OFFICE_CONTRACT, OFFICE_LIMITS, evaluateOfficeWorkbook, parseA1Range, parseA1Ref, parseOfficeCell, renameSheetInFormula } from './formula-engine.mjs';
import { offsetFormulaReferences } from './formula-parser.mjs';
import { withLayout } from './sheet-commands.mjs'; import { attr, elements, escapeXml, textOf, unescapeXml } from './xml.mjs';
import { alignmentXml, extraConditionXml, fontName, fontXml, printNames, readAlignment, readExtraCondition, readFont, readSheetLayout, sheetLayoutXml, usualFont } from './exchange-layout.mjs';
import { COLUMN_WIDTH, NUMFMT_CODES, applyOfficeCommand, bindLiveTokens, chartLayout, columnsToFit, createOfficeWorkbook, evaluateSheetView, tableFromRange, upgradeV1ToOffice } from './workbook-model.mjs';

export const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', CSV_MIME = 'text/csv;charset=utf-8';

const ENC = new TextEncoder(), DEC = new TextDecoder(), DEFAULT_ISO = '1980-01-01T00:00:00Z', DOS_DATE = (1 << 5) | 1;
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const HTTP_PREFIX = ['ht', 'tp://'].join('');
const PKG = `${HTTP_PREFIX}schemas.openxmlformats.org/package/2006`;
const OD = `${HTTP_PREFIX}schemas.openxmlformats.org/officeDocument/2006`, OML = `${HTTP_PREFIX}schemas.openxmlformats.org`;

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

export { escapeXml, unescapeXml };

const relTag = (id, type, target) => `<Relationship Id="${id}" Type="${type}" Target="${target}"/>`;
const relsDoc = body => `${XML}<Relationships xmlns="${PKG}/relationships">${body}</Relationships>`;
const coreProps = (title, createdAt = DEFAULT_ISO) => `${XML}<cp:coreProperties xmlns:cp="${PKG}/metadata/core-properties" xmlns:dc="${HTTP_PREFIX}purl.org/dc/elements/1.1/" xmlns:dcterms="${HTTP_PREFIX}purl.org/dc/terms/" xmlns:xsi="${HTTP_PREFIX}www.w3.org/2001/XMLSchema-instance"><dc:title>${escapeXml(title)}</dc:title><dc:creator>agentic-sheets</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${escapeXml(createdAt)}</dcterms:created></cp:coreProperties>`;
const contentTypes = overrides => `${XML}<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>${overrides}</Types>`;
const rootRels = main => relsDoc(relTag('rId1', `${OD}/relationships/officeDocument`, main) + relTag('rId2', `${PKG}/relationships/metadata/core-properties`, 'docProps/core.xml'));
const ovr = (part, ct) => `<Override PartName="${part}" ContentType="application/vnd.openxmlformats-officedocument.${ct}+xml"/>`;

const WEB_LINK = /^(?:https?|mailto|tel):/i;
// Excel stores functions added after 2007 with a prefix, and shows #NAME? without it.
const LATER_FUNCTIONS = 'CONCAT|DAYS|IFNA|IFS|ISFORMULA|ISOWEEKNUM|MAXIFS|MINIFS|SWITCH|TEXTAFTER|TEXTBEFORE|TEXTJOIN|UNICHAR|UNICODE|XLOOKUP|XOR', QUOTED = `"(?:[^"]|"")*"|'(?:[^']|'')*'`;
const APP_FUNCTIONS = /\b(?:LAG|LEAD|ROLLING_AVG|ROLLING_SUM|YTD)\s*\(/i;
const toFileFormula = formula => formula.slice(1).replace(new RegExp(`${QUOTED}|\\b(${LATER_FUNCTIONS})(?=\\s*\\()`, 'gi'), (text, name) => name ? `_xlfn.${name.toUpperCase()}` : text);
const fromFileFormula = text => '=' + text.trim().replace(/^=/, '').replace(new RegExp(`${QUOTED}|_xlfn\\.(?:_xlws\\.)?|_xlpm\\.`, 'g'), part => /^["']/.test(part) ? part : '');
const isAppFormula = formula => APP_FUNCTIONS.test(formula.replace(new RegExp(QUOTED, 'g'), ''));

// Cell highlights by tone. Later rules win in the app, and Excel gives way to the lowest priority number.
const TONES = Object.freeze({ positive: ['006100', 'C6EFCE'], warning: ['7F6000', 'FFEB9C'], critical: ['9C0006', 'FFC7CE'], accent: ['1F3864', 'DDEBF7'] }), TONE_NAMES = Object.keys(TONES);
const CHART_COLOURS = Object.freeze({ blue: '4472C4', green: '70AD47', amber: 'ED9B33', rose: 'C0504D', slate: '5B6B7F' }), FILTER_OPERATORS = Object.freeze({ neq: 'notEqual', gt: 'greaterThan', gte: 'greaterThanOrEqual', lt: 'lessThan', lte: 'lessThanOrEqual' });
const SPARKLINES = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}', X14 = `${HTTP_PREFIX}schemas.microsoft.com/office/spreadsheetml/2009/9/main`, XM = `${HTTP_PREFIX}schemas.microsoft.com/office/excel/2006/main`;
const DRAWING = `${OML}/drawingml/2006`, BORDER = /^(left|right|top|bottom):(thin|medium|thick|double|hair|dotted|dashed|dashDot|dashDotDot|mediumDashed|mediumDashDot|mediumDashDotDot|slantDashDot)$/;
const hexOf = value => /^[0-9A-F]{6}$/i.test(value ?? '') ? value.toUpperCase() : '';
const isoToSerial = text => { const at = /^\d{4}-\d{2}-\d{2}$/.test(text ?? '') ? Date.parse(text + 'T00:00:00Z') : NaN; return Number.isFinite(at) ? (at - EXCEL_EPOCH) / 86400000 : null; };
const quoteName = name => /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !parseA1Ref(name) ? name : `'${name.replaceAll("'", "''")}'`;
const fixedRange = range => range.replace(/\$?([A-Z]+)\$?(\d+)/gi, '$$$1$$$2'), literal = value => typeof value === 'number' || (String(value ?? '').trim() !== '' && Number.isFinite(+value)) ? String(+value) : `"${String(value ?? '').replaceAll('"', '""')}"`;
const plural = (count, one, many = one + 's') => `${count} ${count === 1 ? one : many}`;
const pool = () => { const items = []; return { items, add: xml => { const at = items.indexOf(xml); return at < 0 ? items.push(xml) - 1 : at; } }; };

function validationXml(range, rule) {
  const kind = rule.kind || rule.type, first = range.split(':')[0], serial = isoToSerial, low = rule.min ?? rule.minLength ?? serial(rule.minDate), high = rule.max ?? rule.maxLength ?? serial(rule.maxDate);
  let type, formulas; if (kind === 'oneOf' || kind === 'list') {
    const values = (rule.values || rule.options || []).map(String), list = values.join(',');
    if (!values.length || values.some(value => value.includes(',')) || list.length > 255) return null;
    type = 'type="list"'; formulas = [`"${list.replaceAll('"', '""')}"`];
  } else if (kind === 'required') { type = 'type="custom"'; formulas = [`LEN(TRIM(${first}))>0`]; }
  else {
    type = { numberRange: rule.integerOnly ? 'whole' : 'decimal', between: rule.integerOnly ? 'whole' : 'decimal', dateRange: 'date', textLength: 'textLength' }[kind];
    if (!type || (low == null && high == null)) return null;
    type = `type="${type}"${low != null && high != null ? '' : ` operator="${low != null ? 'greaterThanOrEqual' : 'lessThanOrEqual'}"`}`; formulas = [low, high].filter(value => value != null);
  }
  return `<dataValidation ${type} allowBlank="${rule.allowBlank === false || kind === 'required' ? 0 : 1}" showInputMessage="1" showErrorMessage="1"${rule.message ? ` error="${escapeXml(String(rule.message).slice(0, 225))}"` : ''} sqref="${range}">${formulas.map((formula, i) => `<formula${i + 1}>${escapeXml(formula)}</formula${i + 1}>`).join('')}</dataValidation>`;
}

function conditionXml(rule, range, values, priority, styleOf) {
  const kind = rule.kind || rule.type || rule.operator, tone = TONE_NAMES.includes(rule.tone) ? rule.tone : 'accent', first = range.start, dxf = () => `dxfId="${styleOf(tone)}" priority="${priority}"`, fixed = fixedRange(`${range.start}:${range.end}`);
  const formula = text => `<formula>${escapeXml(text)}</formula>`; let body = null;
  if (kind === 'topN') body = `<cfRule type="top10" ${dxf()} rank="${Math.max(1, Math.trunc(rule.n || 3))}"/>`;
  // The bar starts at zero, or at the lowest value when that is negative, as in the app.
  else if (kind === 'dataBar') body = `<cfRule type="dataBar" priority="${priority}"><dataBar><cfvo type="formula" val="MIN(0,${fixed})"/><cfvo type="max"/><color rgb="FF${CHART_COLOURS[{ positive: 'green', warning: 'amber', critical: 'rose' }[tone] ?? 'blue']}"/></dataBar></cfRule>`;
  else if (kind === 'containsText') body = `<cfRule type="containsText" ${dxf()} operator="containsText" text="${escapeXml(rule.value)}">${formula(`NOT(ISERROR(SEARCH(${`"${String(rule.value ?? '').replaceAll('"', '""')}"`},${first})))`)}</cfRule>`;
  else if (kind === 'equals') body = `<cfRule type="cellIs" ${dxf()} operator="equal">${formula(literal(rule.value))}</cfRule>`;
  else if (['greaterThan', 'lessThan', 'between'].includes(kind)) {
    const limits = (kind === 'between' ? [rule.min, rule.max] : [rule.value]).map(Number); if (!limits.every(Number.isFinite)) return null;
    // Excel treats a blank as 0 and text as larger than any number. The app skips both, so a mixed range needs its own test.
    body = values.every(value => typeof value === 'number') ? `<cfRule type="cellIs" ${dxf()} operator="${kind}">${limits.map(limit => formula(String(limit))).join('')}</cfRule>`
      : `<cfRule type="expression" ${dxf()}>${formula(`AND(ISNUMBER(${first}),${kind === 'between' ? `${first}>=${limits[0]},${first}<=${limits[1]}` : `${first}${kind === 'greaterThan' ? '>' : '<'}${limits[0]}`})`)}</cfRule>`;
  }
  else body = extraConditionXml(rule, priority, dxf);
  return body && `<conditionalFormatting sqref="${range.start}:${range.end}">${body}</conditionalFormatting>`;
}

function filterXml({ range, predicates }, sheet) {
  const area = parseA1Range(range, sheet); if (!area) return '';
  const custom = (value, operator) => `<customFilters><customFilter${operator ? ` operator="${operator}"` : ''} val="${escapeXml(value)}"/></customFilters>`;
  const columns = Object.entries(predicates || {}).filter(([, rule]) => rule?.op).map(([key, { op, value }]) => {
    const id = (/^\d+$/.test(key) ? +key : parseA1Ref(`${key}1`)?.column ?? -1) - area.startCol, listed = [].concat(value ?? '').map(item => `<filter val="${escapeXml(item)}"/>`).join('');
    const body = op === 'eq' || op === 'in' ? `<filters>${listed}</filters>` : op === 'isEmpty' ? '<filters blank="1"/>' : op === 'notEmpty' ? custom(' ', 'notEqual') : op === 'contains' ? custom(`*${value}*`) : op === 'notContains' ? custom(`*${value}*`, 'notEqual') : FILTER_OPERATORS[op] ? custom(value, FILTER_OPERATORS[op]) : '';
    return id >= 0 && id <= area.endCol - area.startCol && body ? [id, `<filterColumn colId="${id}">${body}</filterColumn>`] : null;
  }).filter(Boolean).sort(([a], [b]) => a - b).map(([, xml]) => xml).join('');
  return `<autoFilter ref="${area.start}:${area.end}">${columns}</autoFilter>`;
}

function notesXml(notes, index) {
  const shapes = notes.map(([{ row, column }], i) => `<v:shape id="_x0000_s${index * 1024 + i + 1}" type="#_x0000_t202" style="position:absolute;margin-left:60pt;margin-top:2pt;width:160pt;height:72pt;z-index:${i + 1};visibility:hidden" fillcolor="#ffffe1" o:insetmode="auto"><v:fill color2="#ffffe1"/><v:shadow on="t" color="black" obscured="t"/><v:path o:connecttype="none"/><v:textbox style="mso-direction-alt:auto"><div style="text-align:left"></div></v:textbox><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>${column + 1}, 15, ${Math.max(0, row - 1)}, 10, ${column + 4}, 15, ${row + 4}, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>${row}</x:Row><x:Column>${column}</x:Column></x:ClientData></v:shape>`).join('');
  return [`${XML}<comments xmlns="${OML}/spreadsheetml/2006/main"><authors><author></author></authors><commentList>${notes.map(([{ address }, text]) => `<comment ref="${address}" authorId="0"><text><r><t xml:space="preserve">${escapeXml(text)}</t></r></text></comment>`).join('')}</commentList></comments>`,
    `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${index}"/></o:shapelayout><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe"><v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>${shapes}</xml>`];
}

function chartXml(book, sheet, chart, evaluated) {
  const layout = chartLayout(book, sheet.sheetId, chart, evaluated); if (!layout) return null;
  const { nameRow, body: [firstRow], lastRow, labelColumn, column } = layout, results = evaluated.sheets[sheet.sheetId] || {}, colour = CHART_COLOURS[chart.tone] ?? CHART_COLOURS.blue, kind = { line: 'line', area: 'area' }[chart.kind] ?? 'bar';
  const at = (from, to, col) => `${quoteName(sheet.name)}!${fixedRange(from === to ? addressOf(from, col) : `${addressOf(from, col)}:${addressOf(to, col)}`)}`;
  const source = (tag, from, to, col) => { const points = Array.from({ length: to - from + 1 }, (_, i) => results[addressOf(from + i, col)]?.value); return `<c:${tag}Ref><c:f>${escapeXml(at(from, to, col))}</c:f><c:${tag}Cache>${tag === 'num' ? '<c:formatCode>General</c:formatCode>' : ''}<c:ptCount val="${points.length}"/>${points.map((value, i) => value == null || (tag === 'num' && typeof value !== 'number') ? '' : `<c:pt idx="${i}"><c:v>${escapeXml(value)}</c:v></c:pt>`).join('')}</c:${tag}Cache></c:${tag}Ref>`; };
  const fill = `<a:solidFill><a:srgbClr val="${colour}"/></a:solidFill>`, title = chart.title ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${escapeXml(chart.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>` : '';
  const series = `<c:ser><c:idx val="0"/><c:order val="0"/>${nameRow === null ? '' : `<c:tx>${source('str', nameRow, nameRow, column)}</c:tx>`}<c:spPr>${kind === 'line' ? `<a:ln w="28575" cap="rnd">${fill}</a:ln>` : fill}</c:spPr>${kind === 'bar' ? '<c:invertIfNegative val="0"/>' : kind === 'line' ? '<c:marker><c:symbol val="none"/></c:marker>' : ''}${labelColumn === null ? '' : `<c:cat>${source('str', firstRow, lastRow, labelColumn)}</c:cat>`}<c:val>${source('num', firstRow, lastRow, column)}</c:val>${kind === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`;
  const axis = (tag, id, other, position, extra) => `<c:${tag}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${position}"/>${extra}<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${other}"/><c:crosses val="autoZero"/></c:${tag}>`;
  return `${XML}<c:chartSpace xmlns:c="${DRAWING}/chart" xmlns:a="${DRAWING}/main" xmlns:r="${OD}/relationships"><c:roundedCorners val="0"/><c:chart>${title}<c:autoTitleDeleted val="${title ? 0 : 1}"/><c:plotArea><c:layout/><c:${kind}Chart>${kind === 'bar' ? '<c:barDir val="col"/><c:grouping val="clustered"/>' : '<c:grouping val="standard"/>'}<c:varyColors val="0"/>${series}${kind === 'bar' ? '<c:gapWidth val="80"/>' : kind === 'line' ? '<c:marker val="1"/>' : ''}<c:axId val="1001"/><c:axId val="1002"/></c:${kind}Chart>${axis('catAx', 1001, 1002, 'b', '')}${axis('valAx', 1002, 1001, 'l', '<c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/>')}</c:plotArea><c:plotVisOnly val="0"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`;
}
const drawingXml = (charts, column) => `${XML}<xdr:wsDr xmlns:xdr="${DRAWING}/spreadsheetDrawing" xmlns:a="${DRAWING}/main">${charts.map((chart, i) => `<xdr:twoCellAnchor><xdr:from><xdr:col>${column}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${1 + i * 16}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${column + 8}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${16 + i * 16}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i + 2}" name="Chart ${i + 1}" descr="${escapeXml(chart.title || 'Chart')}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${DRAWING}/chart"><c:chart xmlns:c="${DRAWING}/chart" xmlns:r="${OD}/relationships" r:id="rId${i + 1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`).join('')}</xdr:wsDr>`;

/** Write an Excel file. `onDropped(list)` names anything in the workbook that the file cannot hold. */
export function exportWorkbookXlsx(inputBook, { includeFormulas = true, createdAt = DEFAULT_ISO, onDropped } = {}) {
  const book = inputBook?.contract === OFFICE_CONTRACT ? inputBook : upgradeV1ToOffice(inputBook);
  const evaluated = evaluateOfficeWorkbook(book), dropped = new Map(), drop = (one, count = 1, many) => count && dropped.set(one, { count: (dropped.get(one)?.count ?? 0) + count, many });
  const fonts = pool(), fills = pool(), borders = pool(), formats = pool(), xfs = pool(), highlights = pool();
  const highlight = tone => highlights.add(`<dxf><font><color rgb="FF${TONES[tone][0]}"/></font><fill><patternFill><bgColor rgb="FF${TONES[tone][1]}"/></patternFill></fill></dxf>`);
  const styleIndex = (st = {}) => {
    const nf = st.numfmt || 'general', color = hexOf(st.color), fill = hexOf(st.fill), sides = new Map(String(st.border ?? '').split(' ').map(side => BORDER.exec(side)?.slice(1)).filter(Boolean));
    const font = fonts.add(`<font>${st.bold ? '<b/>' : ''}${st.italic ? '<i/>' : ''}${st.strike ? '<strike/>' : ''}${st.underline ? '<u/>' : ''}${fontXml(st)}${color ? `<color rgb="FF${color}"/>` : ''}${fontName(st)}</font>`);
    const fillId = fills.add(fill ? `<fill><patternFill patternType="solid"><fgColor rgb="FF${fill}"/><bgColor indexed="64"/></patternFill></fill>` : '<fill><patternFill patternType="none"/></fill>');
    const border = borders.add(`<border>${['left', 'right', 'top', 'bottom'].map(side => sides.has(side) ? `<${side} style="${sides.get(side)}"><color auto="1"/></${side}>` : `<${side}/>`).join('')}<diagonal/></border>`);
    const format = nf === 'general' ? 0 : 164 + formats.add(escapeXml(NUMFMT_CODES[nf] || nf)), layout = alignmentXml(st);
    return xfs.add(`<xf numFmtId="${format}" fontId="${font}" fillId="${fillId}" borderId="${border}" xfId="0"${format ? ' applyNumberFormat="1"' : ''}${font ? ' applyFont="1"' : ''}${fillId ? ' applyFill="1"' : ''}${border ? ' applyBorder="1"' : ''}${layout.apply}${layout.body ? `>${layout.body}</xf>` : '/>'}`);
  };
  for (const st of [{}, { bold: true }, { italic: true }, { bold: true, italic: true }]) styleIndex(st);
  fills.add('<fill><patternFill patternType="gray125"/></fill>');

  const files = {}, sheetEntries = [], relEntries = [], parts = [ovr('/xl/workbook.xml', 'spreadsheetml.sheet.main'), ovr('/xl/styles.xml', 'spreadsheetml.styles')], hiddenNames = [], names = new Set(), tableNames = new Set(Object.keys(book.namedRanges || {}).map(name => name.toLowerCase()));
  let chartCount = 0, tableCount = 0, noteParts = 0; const sheetNames = new Map(book.sheetOrder.map((sheetId, i) => {
    const base = book.sheets[sheetId].name.replace(/[\\/*?:[\]]/g, ' ').trim().slice(0, 31) || `Sheet${i + 1}`; let name = base;
    for (let n = 2; names.has(name.toLowerCase()); n++) name = `${base.slice(0, 28)} ${n}`;
    names.add(name.toLowerCase()); return [sheetId, name];
  }));
  // Excel allows 31 characters in a sheet name, so a formula must use the name as the file has it.
  const renamed = book.sheetOrder.map(id => [book.sheets[id].name, sheetNames.get(id)]).filter(([from, to]) => from !== to), fileFormula = formula => toFileFormula(renamed.reduce((text, [from, to]) => renameSheetInFormula(text, from, to), formula));
  book.sheetOrder.forEach((sheetId, idx) => {
    const s = withLayout(book.sheets[sheetId]), n = idx + 1, evalS = evaluated.sheets[sheetId] || {}, name = sheetNames.get(sheetId), rels = [];
    const link = (type, target, external = false) => { rels.push(external ? relTag(`rId${rels.length + 1}`, `${OD}/relationships/${type}`, escapeXml(target)).replace('/>', ' TargetMode="External"/>') : relTag(`rId${rels.length + 1}`, `${OD}/relationships/${type}`, target)); return `rId${rels.length}`; };
    const areaOf = range => parseA1Range(String(range ?? ''), OFFICE_LIMITS), overlaps = (a, b) => a.startRow <= b.endRow && b.startRow <= a.endRow && a.startCol <= b.endCol && b.startCol <= a.endCol;
    sheetEntries.push(`<sheet name="${escapeXml(name)}" sheetId="${n}" state="${s.hidden ? 'hidden' : 'visible'}" r:id="rId${n}"/>`);
    relEntries.push(relTag(`rId${n}`, `${OD}/relationships/worksheet`, `worksheets/sheet${n}.xml`));
    parts.push(ovr(`/xl/worksheets/sheet${n}.xml`, 'spreadsheetml.worksheet'));

    const rowsMap = new Map(); let maxR = 0, maxC = 0;
    // A cell with a style and no value still counts, or a coloured band would lose its empty cells.
    for (const addr of new Set([...Object.keys(s.cells), ...Object.keys(s.styles || {})])) {
      const ref = parseA1Ref(addr, OFFICE_LIMITS); if (!ref) continue;
      maxR = Math.max(maxR, ref.row); maxC = Math.max(maxC, ref.column);
      if (!rowsMap.has(ref.row)) rowsMap.set(ref.row, []);
      rowsMap.get(ref.row).push({ ref, cell: s.cells[addr], ev: evalS[addr], style: s.styles?.[addr] });
    }
    const hiddenRows = new Set(s.filter?.range ? evaluateSheetView(book, sheetId, evaluated).hiddenRows : []);
    const cellXml = ({ ref, cell, ev, style }) => {
      const a = ref.address, isFormula = cell?.type === 'formula', own = isFormula && isAppFormula(cell.value);
      if (own && includeFormulas) drop('formula kept as its value because Excel lacks the function', 1, 'formulas kept as their values because Excel lacks the function');
      let val = isFormula ? ev?.value : cell?.value;
      // The app shows a calculated date as text. Excel holds it as a number with a date format.
      const serial = isFormula && !ev?.error && /^=\s*(?:DATE|EDATE|EOMONTH|TODAY|WORKDAY)\s*\(/i.test(cell.value) ? isoToSerial(val) : null;
      if (serial !== null) { val = serial; if (!style?.numfmt) style = { ...style, numfmt: 'date' }; }
      const open = `<c r="${a}" s="${styleIndex(style)}"`, fXml = includeFormulas && isFormula && !own ? `<f>${escapeXml(fileFormula(cell.value))}</f>` : '';
      if (!cell) return `${open}/>`; if (isFormula && ev?.error) return `${open} t="e">${fXml}<v>${escapeXml(/^#(?:CYCLE|PARSE)!$/.test(ev.display) ? '#VALUE!' : ev.display)}</v></c>`;
      if (typeof val === 'number' && Number.isFinite(val)) return `${open} t="n">${fXml}<v>${Object.is(val, -0) ? 0 : val}</v></c>`;
      if (typeof val === 'boolean') return `${open} t="b">${fXml}<v>${val ? 1 : 0}</v></c>`;
      return fXml ? `${open} t="str">${fXml}<v>${escapeXml(val ?? '')}</v></c>` : `${open} t="inlineStr"><is><t xml:space="preserve">${escapeXml(val ?? '')}</t></is></c>`;
    };
    // Excel shows ##### for an amount that does not fit, so a column nobody has sized gets the width it needs.
    const sized = s.columnWidths || {}, widths = [...Object.entries(columnsToFit(book, sheetId, evaluated)).filter(([c, size]) => !(c in sized) && size > 9).map(([c, size]) => [+c, size, 'bestFit']), ...Object.entries(sized).map(([c, px]) => [+c, (px - 5) / 7, 'customWidth'])];
    const layout = sheetLayoutXml(s, widths, hiddenRows);
    for (const row of layout.rows) if (!rowsMap.has(row)) rowsMap.set(row, []);
    const rowsXml = [...rowsMap.keys()].sort((a, b) => a - b).map(row => `<row r="${row + 1}"${layout.rowAttributes(row)}>${rowsMap.get(row).sort((a, b) => a.ref.column - b.ref.column).map(cellXml).join('')}</row>`).join('');
    const corner = s.freezeRows > 0 && s.freezeColumns > 0 ? 'bottomRight' : s.freezeRows > 0 ? 'bottomLeft' : 'topRight';
    const pane = s.freezeRows > 0 || s.freezeColumns > 0 ? `<pane ${s.freezeColumns > 0 ? `xSplit="${s.freezeColumns}" ` : ''}${s.freezeRows > 0 ? `ySplit="${s.freezeRows}" ` : ''}topLeftCell="${addressOf(s.freezeRows, s.freezeColumns)}" activePane="${corner}" state="frozen"/>` : '';
    const merges = s.merges?.length ? `<mergeCells count="${s.merges.length}">${s.merges.map(m => `<mergeCell ref="${m.start}:${m.end}"/>`).join('')}</mergeCells>` : '';
    const filter = s.filter?.range ? filterXml(s.filter, s) : '', filterArea = filter && areaOf(s.filter.range);
    if (filter) hiddenNames.push(`<definedName name="_xlnm._FilterDatabase" localSheetId="${idx}" hidden="1">${escapeXml(quoteName(name))}!${fixedRange(`${filterArea.start}:${filterArea.end}`)}</definedName>`);

    hiddenNames.push(...printNames(s.page, quoteName(name), idx)); drop('pivot table kept as its values', s.pivots.length, 'pivot tables kept as their values');
    const rules = (s.conditionalRules || []).map((rule, i, list) => { const range = areaOf(rule.range || 'A1'); return range && conditionXml(rule, range, range.addresses.map(a => evalS[a]?.value), list.length - i, highlight); }), conditions = rules.filter(Boolean);
    drop('conditional format', rules.length - conditions.length);
    const checks = Object.entries(s.validations || {}).map(([range, rule]) => areaOf(range) && validationXml(range.replaceAll('$', ''), rule)), validations = checks.filter(Boolean);
    drop('validation rule', checks.length - validations.length);
    const links = Object.entries(s.hyperlinks || {}).map(([address, { url, label }]) => {
      const text = String(url ?? ''), shown = label && label !== url ? ` display="${escapeXml(label)}"` : '';
      if (text.startsWith('#')) return `<hyperlink ref="${address}" location="${escapeXml(text.slice(1))}"${shown}/>`;
      if (WEB_LINK.test(text)) return `<hyperlink ref="${address}" r:id="${link('hyperlink', text, true)}"${shown}/>`;
      drop('link'); return '';
    }).join('');

    const remarks = new Map(Object.entries(s.notes || {}));
    for (const thread of book.comments || []) {
      const at = thread.targetId?.lastIndexOf('!') ?? -1, owner = at > 0 && thread.targetId.slice(0, at); if (thread.resolved || (owner !== s.name && owner !== s.sheetId)) continue;
      const text = [thread, ...(thread.replies || [])].map(item => `${item.author}: ${item.text}`).join('\n'), address = thread.targetId.slice(at + 1);
      remarks.set(address, [remarks.get(address), text].filter(Boolean).join('\n\n'));
    }
    const notes = [...remarks].map(([address, text]) => [parseA1Ref(address, OFFICE_LIMITS), String(text).slice(0, 32000)]).filter(([ref]) => ref).sort(([a], [b]) => a.row - b.row || a.column - b.column);
    const tables = Object.values(book.tables || {}).filter(table => table.sheetId === sheetId).flatMap(table => {
      const area = areaOf(table.range), heads = area ? area.addresses.slice(0, area.endCol - area.startCol + 1).map(a => s.cells[a]?.type === 'text' ? s.cells[a].value : '') : [];
      const fits = area && area.endRow > area.startRow && heads.every(Boolean) && new Set(heads.map(head => head.toLowerCase())).size === heads.length && !(filterArea && overlaps(area, filterArea)) && !(s.merges || []).some(m => overlaps(area, areaOf(`${m.start}:${m.end}`)));
      if (!fits) return [];
      const base = String(table.name || table.id).replace(/[^A-Za-z0-9_.]+/g, '_').replace(/^(?![A-Za-z_])/, '_').slice(0, 200), clean = parseA1Ref(base) || /^[rc]$/i.test(base) ? base + '_' : base; let title = clean;
      for (let i = 2; tableNames.has(title.toLowerCase()); i++) title = `${clean}_${i}`;
      tableNames.add(title.toLowerCase()); return [{ area, heads, title }];
    });
    // Excel refuses a file whose tables overlap.
    const kept = tables.filter((table, i) => !tables.slice(0, i).some(other => overlaps(table.area, other.area)));
    const charts = (s.charts || []).map(chart => ({ chart, xml: chartXml(book, { ...s, name }, chart, evaluated) })).filter(({ xml }) => xml);
    drop('chart', (s.charts || []).length - charts.length); drop('table', Object.values(book.tables || {}).filter(table => table.sheetId === sheetId).length - kept.length);

    let tail = '';
    if (charts.length) {
      const first = chartCount + 1; charts.forEach(({ xml }) => { files[`xl/charts/chart${++chartCount}.xml`] = xml; parts.push(ovr(`/xl/charts/chart${chartCount}.xml`, 'drawingml.chart')); });
      files[`xl/drawings/drawing${n}.xml`] = drawingXml(charts.map(({ chart }) => chart), maxC + 2); parts.push(ovr(`/xl/drawings/drawing${n}.xml`, 'drawing'));
      files[`xl/drawings/_rels/drawing${n}.xml.rels`] = relsDoc(charts.map((_, i) => relTag(`rId${i + 1}`, `${OD}/relationships/chart`, `../charts/chart${first + i}.xml`)).join(''));
      tail += `<drawing r:id="${link('drawing', `../drawings/drawing${n}.xml`)}"/>`;
    }
    if (notes.length) {
      noteParts++; [files[`xl/comments${n}.xml`], files[`xl/drawings/vmlDrawing${n}.vml`]] = notesXml(notes, n); parts.push(ovr(`/xl/comments${n}.xml`, 'spreadsheetml.comments'));
      link('comments', `../comments${n}.xml`); tail += `<legacyDrawing r:id="${link('vmlDrawing', `../drawings/vmlDrawing${n}.vml`)}"/>`;
    }
    if (kept.length) tail += `<tableParts count="${kept.length}">${kept.map(({ area, heads, title }) => {
      const id = ++tableCount, ref = `${area.start}:${area.end}`; parts.push(ovr(`/xl/tables/table${id}.xml`, 'spreadsheetml.table'));
      files[`xl/tables/table${id}.xml`] = `${XML}<table xmlns="${OML}/spreadsheetml/2006/main" id="${id}" name="${title}" displayName="${title}" ref="${ref}" totalsRowShown="0"><autoFilter ref="${ref}"/><tableColumns count="${heads.length}">${heads.map((head, i) => `<tableColumn id="${i + 1}" name="${escapeXml(head)}"/>`).join('')}</tableColumns><tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
      return `<tablePart r:id="${link('table', `../tables/table${id}.xml`)}"/>`;
    }).join('')}</tableParts>`;
    const sparks = Object.entries(s.sparklines || {}).filter(([, spark]) => areaOf(spark.range));
    if (sparks.length) tail += `<extLst><ext uri="${SPARKLINES}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}">${sparks.map(([address, { kind, range }]) => `<x14:sparklineGroup${kind === 'bar' ? ' type="column"' : kind === 'winloss' ? ' type="stacked"' : ''} displayEmptyCellsAs="gap"><x14:colorSeries rgb="FF${CHART_COLOURS.blue}"/><x14:sparklines><x14:sparkline><xm:f>${escapeXml(`${quoteName(name)}!${range.replaceAll('$', '')}`)}</xm:f><xm:sqref>${address}</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup>`).join('')}</x14:sparklineGroups></ext></extLst>`;

    const tab = hexOf(String(s.tabColor ?? '').replace('#', ''));
    // The order of these parts is fixed by the file format.
    files[`xl/worksheets/sheet${n}.xml`] = `${XML}<worksheet xmlns="${OML}/spreadsheetml/2006/main" xmlns:r="${OD}/relationships">${tab || layout.properties ? `<sheetPr>${tab ? `<tabColor rgb="FF${tab}"/>` : ''}${layout.properties}</sheetPr>` : ''}<dimension ref="A1:${addressOf(maxR, maxC)}"/><sheetViews><sheetView${layout.viewAttributes.replace(/ zoomScale.*/, '')}${sheetId === book.activeSheetId ? ' tabSelected="1"' : ''}${/ zoomScale.*/.exec(layout.viewAttributes)?.[0] ?? ''} workbookViewId="0">${pane}</sheetView></sheetViews>${layout.format}${layout.cols ? `<cols>${layout.cols}</cols>` : ''}<sheetData>${rowsXml}</sheetData>${layout.guard}${filter}${merges}${conditions.join('')}${validations.length ? `<dataValidations count="${validations.length}">${validations.join('')}</dataValidations>` : ''}${links ? `<hyperlinks>${links}</hyperlinks>` : ''}${layout.print}${tail}</worksheet>`;
    if (rels.length) files[`xl/worksheets/_rels/sheet${n}.xml.rels`] = relsDoc(rels.join(''));
  });

  const definedXml = Object.entries(book.namedRanges || {}).map(([name, def]) => {
    // Without the dollar signs, Excel moves a name's target along with the cell that uses it.
    return `<definedName name="${escapeXml(name)}">${escapeXml(quoteName(sheetNames.get(def.sheetId) ?? sheetNames.get(book.activeSheetId)))}!${escapeXml(fixedRange(def.range))}</definedName>`;
  }).join('') + hiddenNames.join('');
  drop('table without a worksheet range', Object.values(book.tables || {}).filter(table => !book.sheets[table.sheetId]).length, 'tables without a worksheet range');
  drop('document', Object.keys(book.documents || {}).length); drop('presentation', Object.keys(book.presentations || {}).length);
  if (dropped.size) onDropped?.([...dropped].map(([one, { count, many }]) => plural(count, one, many)));
  const list = (tag, items) => `<${tag} count="${items.length}">${items.join('')}</${tag}>`, active = Math.max(0, book.sheetOrder.indexOf(book.activeSheetId));

  return createStoreZip({
    '[Content_Types].xml': contentTypes((noteParts ? '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>' : '') + parts.join('')),
    '_rels/.rels': rootRels('xl/workbook.xml'),
    'docProps/core.xml': coreProps(book.name, createdAt),
    'xl/workbook.xml': `${XML}<workbook xmlns="${OML}/spreadsheetml/2006/main" xmlns:r="${OD}/relationships"><bookViews><workbookView activeTab="${active}"/></bookViews><sheets>${sheetEntries.join('')}</sheets>${definedXml ? `<definedNames>${definedXml}</definedNames>` : ''}</workbook>`,
    'xl/_rels/workbook.xml.rels': relsDoc(relEntries.join('') + relTag(`rId${book.sheetOrder.length + 1}`, `${OD}/relationships/styles`, 'styles.xml')),
    'xl/styles.xml': `${XML}<styleSheet xmlns="${OML}/spreadsheetml/2006/main">${formats.items.length ? list('numFmts', formats.items.map((code, i) => `<numFmt numFmtId="${164 + i}" formatCode="${code}"/>`)) : ''}${list('fonts', fonts.items)}${list('fills', fills.items)}${list('borders', borders.items)}<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>${list('cellXfs', xfs.items)}<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>${highlights.items.length ? list('dxfs', highlights.items) : ''}</styleSheet>`,
    ...files,
  });
}

const BUILT_IN_FORMATS = Object.freeze({ 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 14: 'yyyy-mm-dd', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'yyyy-mm-dd h:mm', 37: '#,##0;(#,##0)', 38: '#,##0;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)', 41: '#,##0;(#,##0);"-"', 42: '$#,##0;($#,##0);"-"', 43: '#,##0.00;(#,##0.00);"-"', 44: '$#,##0.00;($#,##0.00);"-"', 45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '0.0E+0' });
const STYLE_BY_CODE = new Map([...Object.entries(NUMFMT_CODES).map(([style, code]) => [code, style]), ['[$$-409]#,##0.00', 'currency'], ['General', null], ['@', null]]), styleOfCode = code => STYLE_BY_CODE.has(code) ? STYLE_BY_CODE.get(code) : code;
/** Excel limits a rule to a whole column by naming its last row. Keep the part that fits here. */
const fitRange = ref => {
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(ref ?? ''); if (!m) return null;
  const column = label => [...label.toUpperCase()].reduce((sum, ch) => sum * 26 + ch.charCodeAt(0) - 64, 0) - 1, [c1, c2] = [column(m[1]), column(m[3] ?? m[1])], [r1, r2] = [+m[2] - 1, +(m[4] ?? m[2]) - 1];
  if (r1 >= OFFICE_LIMITS.rows || c1 >= OFFICE_LIMITS.columns || r1 < 0) return null;
  const start = addressOf(r1, c1), end = addressOf(Math.min(r2, OFFICE_LIMITS.rows - 1), Math.min(c2, OFFICE_LIMITS.columns - 1)); return start === end ? start : `${start}:${end}`;
};
const serialToIso = value => Number.isFinite(+value) ? new Date(EXCEL_EPOCH + Math.floor(+value) * 86400000).toISOString().slice(0, 10) : null;
/** Split a reference such as 'My sheet'!$A$1:$B$2 into its sheet and range. */
const splitRef = text => { const bang = text.lastIndexOf('!'); return [bang < 0 ? null : text.slice(0, bang).replace(/^'|'$/g, '').replaceAll("''", "'"), text.slice(bang + 1).replaceAll('$', '')]; };
const unquote = text => /^"[\s\S]*"$/.test(text) ? text.slice(1, -1).replaceAll('""', '"') : null, numeric = text => text !== undefined && text.trim() !== '' && Number.isFinite(+text) ? +text : null;
/** Name the closest of the app's four tones for a highlight colour. */
function toneOf(style) {
  const known = TONE_NAMES.find(tone => style.fill === TONES[tone][1] || (!style.fill && style.color === TONES[tone][0])); if (known) return known;
  const [r, g, b] = ((style.fill || style.color || '').match(/../g) ?? []).map(pair => parseInt(pair, 16)); if (r === undefined) return 'accent';
  return r > g + 24 && r > b + 24 ? (g > b + 40 ? 'warning' : 'critical') : g > r + 12 && g >= b ? 'positive' : r > b + 60 && g > b + 60 ? 'warning' : 'accent';
}

function readValidation(open, body, listValues) {
  const type = attr(open, 'type'), operator = attr(open, 'operator') || 'between', [a, b] = ['formula1', 'formula2'].map(name => unescapeXml(elements(body, name)[0]?.body ?? '').trim()), rule = {}, message = attr(open, 'error');
  if (attr(open, 'allowBlank') !== '1') rule.allowBlank = false; if (message) rule.message = message;
  if (type === 'list') { const inline = unquote(a), values = inline !== null ? inline.split(',').map(value => value.trim()) : listValues(a); return values?.length ? { kind: 'oneOf', values, ...rule, fixed: inline === null } : null; }
  if (type === 'custom') return /^LEN\(TRIM\(\$?[A-Z]+\$?\d+\)\)>0$/i.test(a) ? { kind: 'required', ...(message ? { message } : {}) } : null;
  const low = numeric(a), high = operator === 'between' ? numeric(b) : null, names = { whole: ['numberRange', 'min', 'max'], decimal: ['numberRange', 'min', 'max'], date: ['dateRange', 'minDate', 'maxDate'], textLength: ['textLength', 'minLength', 'maxLength'] }[type];
  if (!names || low === null || (operator === 'between' && high === null) || !['between', 'greaterThanOrEqual', 'lessThanOrEqual'].includes(operator)) return null;
  const show = value => type === 'date' ? serialToIso(value) : value, [kind, least, most] = names;
  return { kind, ...(operator === 'lessThanOrEqual' ? { [most]: show(low) } : { [least]: show(low) }), ...(operator === 'between' ? { [most]: show(high) } : {}), ...(type === 'whole' ? { integerOnly: true } : {}), ...rule };
}

function readCondition(open, body, tones) {
  const type = attr(open, 'type'), operator = attr(open, 'operator'), limits = elements(body, 'formula').map(item => unescapeXml(item.body).trim()), tone = tones[+(attr(open, 'dxfId') ?? -1)] ?? 'accent', [a, b] = limits.map(numeric);
  if (type === 'cellIs' && (operator === 'greaterThan' || operator === 'lessThan') && a !== null) return { kind: operator, value: a, tone };
  if (type === 'cellIs' && operator === 'between' && a !== null && b != null) return { kind: 'between', min: a, max: b, tone };
  if (type === 'cellIs' && operator === 'equal' && (a ?? unquote(limits[0] ?? '')) !== null) return { kind: 'equals', value: a ?? unquote(limits[0]), tone };
  if (type === 'containsText' && attr(open, 'text')) return { kind: 'containsText', value: attr(open, 'text'), tone };
  if (type === 'top10' && attr(open, 'percent') !== '1' && attr(open, 'bottom') !== '1') return { kind: 'topN', n: +attr(open, 'rank') || 10, tone };
  if (type === 'dataBar') { const colour = /rgb="[0-9A-F]{2}([0-9A-F]{6})"/i.exec(body)?.[1].toUpperCase(); return { kind: 'dataBar', tone: colour === CHART_COLOURS.blue ? 'accent' : toneOf({ fill: colour }) }; }
  const extra = readExtraCondition(open, body, tone); if (extra) return extra;
  const own = type === 'expression' && /^AND\(ISNUMBER\((\w+)\),\1(>=|>|<)(-?[\d.eE+-]+)(?:,\1<=(-?[\d.eE+-]+))?\)$/.exec(limits[0] ?? '');
  return !own ? null : own[2] === '>=' ? { kind: 'between', min: +own[3], max: +own[4], tone } : { kind: own[2] === '>' ? 'greaterThan' : 'lessThan', value: +own[3], tone };
}

function readFilter(open, body) {
  const range = fitRange(attr(open, 'ref')), area = range && parseA1Range(range); if (!area) return { filter: null, lost: 1 };
  const predicates = {}; let lost = 0;
  for (const column of elements(body, 'filterColumn')) {
    const key = area.startCol + +attr(column.open, 'colId'), rules = elements(column.body, 'customFilter'), listed = elements(column.body, 'filter').map(item => attr(item.open, 'val')), list = elements(column.body, 'filters')[0], op = rules.length === 1 && (attr(rules[0].open, 'operator') || 'equal'), value = rules.length === 1 ? attr(rules[0].open, 'val') ?? '' : '', part = /^\*([^*?]+)\*$/.exec(value)?.[1];
    if (list && !listed.length && attr(list.open, 'blank') === '1') predicates[key] = { op: 'isEmpty' };
    else if (listed.length && attr(list.open, 'blank') !== '1') predicates[key] = listed.length === 1 ? { op: 'eq', value: listed[0] } : { op: 'in', value: listed };
    else if (op === 'notEqual' && value === ' ') predicates[key] = { op: 'notEmpty' };
    else if (part && (op === 'equal' || op === 'notEqual')) predicates[key] = { op: op === 'equal' ? 'contains' : 'notContains', value: part };
    else if (op && !/[*?]/.test(value)) predicates[key] = { op: op === 'equal' ? 'eq' : Object.keys(FILTER_OPERATORS).find(name => FILTER_OPERATORS[name] === op), value };
    else lost++;
  }
  return { filter: { range, predicates }, lost };
}

function readChart(xml, sheetName) {
  const plots = [...xml.matchAll(/<(?:\w+:)?(\w+Chart)\b/g)].map(m => m[1]), kind = { barChart: 'column', lineChart: 'line', areaChart: 'area' }[plots[0]], series = elements(xml, 'ser');
  if (plots.length !== 1 || !kind || series.length !== 1 || /barDir val="bar"/.test(xml)) return null;
  const area = tag => { const [owner, range] = splitRef(unescapeXml(elements(elements(series[0].body, tag)[0]?.body ?? '', 'f')[0]?.body ?? '')); return owner === sheetName ? parseA1Range(range) : null; };
  const values = area('val'), labels = area('cat'), name = area('tx'); if (!values || values.startCol !== values.endCol) return null;
  const together = labels && labels.startCol === labels.endCol && labels.startCol < values.startCol && labels.startRow === values.startRow, left = together ? labels.startCol : values.startCol, top = name && name.startRow === values.startRow - 1 ? name.startRow : values.startRow;
  const colour = /<(?:\w+:)?spPr>[\s\S]*?srgbClr val="([0-9A-F]{6})"/i.exec(series[0].body)?.[1].toUpperCase();
  return { kind, tone: Object.keys(CHART_COLOURS).find(tone => CHART_COLOURS[tone] === colour) ?? 'blue', title: textOf(elements(xml, 'title')[0]?.body ?? '').slice(0, 120), range: `${addressOf(top, left)}:${addressOf(values.endRow, values.startCol)}`, series: values.startCol - left - (together ? 1 : 0) };
}

/**
 * Read an Excel file. Cells past the worksheet limits cannot be kept, and `onSkipped(count)` lets the host say so.
 * `onDropped(list)` names anything else in the file that a workbook here cannot hold.
 */
export function importWorkbookXlsx(bytes, { name = 'Imported Workbook', onSkipped, onDropped } = {}) {
  const entries = readStoreZipEntries(bytes), readXml = p => entries.has(p) ? DEC.decode(entries.get(p)) : '';
  const wbXml = readXml('xl/workbook.xml'); requireValue(wbXml.includes('<sheets'), 'INVALID', 'Missing xl/workbook.xml');
  const dropped = new Map(), drop = (one, count = 1, many = one + 's') => count && dropped.set(one, { count: (dropped.get(one)?.count ?? 0) + count, many });
  const bookName = unescapeXml(/<dc:title>([\s\S]*?)<\/dc:title>/.exec(readXml('docProps/core.xml'))?.[1] || '').trim() || name;
  // Some writers give a path from the package root, such as /xl/worksheets/sheet1.xml. Others give one relative to the part.
  const relations = part => {
    const folder = part.slice(0, part.lastIndexOf('/')), found = new Map();
    for (const { open } of elements(readXml(`${folder}/_rels/${part.slice(folder.length + 1)}.rels`), 'Relationship')) {
      const target = attr(open, 'Target') ?? '', external = attr(open, 'TargetMode') === 'External', steps = target.startsWith('/') || (folder === 'xl' && target.startsWith('xl/')) ? [] : folder.split('/');
      if (!external) for (const step of target.split('/')) if (step === '..') steps.pop(); else if (step && step !== '.') steps.push(step);
      found.set(attr(open, 'Id'), { type: (attr(open, 'Type') ?? '').split('/').at(-1), target: external ? target : steps.join('/') });
    }
    return found;
  };
  const relMap = relations('xl/workbook.xml'), shared = elements(readXml('xl/sharedStrings.xml'), 'si').map(({ body }) => textOf(body.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '')));
  const stylesXml = readXml('xl/styles.xml'), inside = tag => elements(stylesXml, tag)[0]?.body ?? '', codes = new Map(Object.entries(BUILT_IN_FORMATS).map(([id, code]) => [+id, code]));
  for (const { open } of elements(inside('numFmts'), 'numFmt')) codes.set(+attr(open, 'numFmtId'), attr(open, 'formatCode') || 'General');
  const colourOf = (xml, tag) => /\brgb="[0-9A-F]{2}([0-9A-F]{6})"/i.exec(elements(xml, tag)[0]?.open ?? '')?.[1].toUpperCase(), has = (xml, tag) => elements(xml, tag).some(({ open }) => !/^(?:0|false|none)$/.test(attr(open, 'val') ?? ''));
  const fontOf = xml => { const color = colourOf(xml, 'color'); return { ...(has(xml, 'b') ? { bold: true } : {}), ...(has(xml, 'i') ? { italic: true } : {}), ...(has(xml, 'u') ? { underline: true } : {}), ...(has(xml, 'strike') ? { strike: true } : {}), ...(color && color !== '000000' ? { color } : {}) }; };
  const fontList = elements(inside('fonts'), 'font').map(({ body }) => body), usual = usualFont(fontList[0] ?? ''), fonts = fontList.map(body => ({ ...fontOf(body), ...readFont(body, usual) })), fills = elements(inside('fills'), 'fill').map(({ body }) => /patternType="solid"/.test(body) ? colourOf(body, 'fgColor') : undefined);
  const borders = elements(inside('borders'), 'border').map(({ body }) => ['left', 'right', 'top', 'bottom'].map(side => { const line = attr(elements(body, side)[0]?.open ?? '', 'style'); return line && BORDER.test(`${side}:${line}`) ? `${side}:${line}` : ''; }).filter(Boolean).join(' '));
  const xfStyles = elements(inside('cellXfs'), 'xf').map(({ open, body }) => {
    const id = key => +(attr(open, key) || 0), numfmt = id('numFmtId') ? styleOfCode(codes.get(id('numFmtId')) ?? 'General') : null, layout = elements(body, 'alignment')[0]?.open ?? '', align = attr(layout, 'horizontal'), fill = fills[id('fillId')], border = borders[id('borderId')];
    return { ...fonts[id('fontId')], ...(fill ? { fill } : {}), ...(border ? { border } : {}), ...(['left', 'center', 'right'].includes(align) ? { align } : {}), ...(attr(layout, 'wrapText') === '1' ? { wrap: true } : {}), ...readAlignment(body), ...(numfmt ? { numfmt } : {}) };
  });
  const tones = elements(inside('dxfs'), 'dxf').map(({ body }) => toneOf({ color: colourOf(elements(body, 'font')[0]?.body ?? '', 'color'), fill: colourOf(body, 'bgColor') ?? colourOf(elements(body, 'fill')[0]?.body ?? '', 'fgColor') }));
  // Files from older Mac versions of Excel count dates from 1904.
  const shift = /<workbookPr\b[^>]*\bdate1904="(?:1|true)"/.test(wbXml) ? 1462 : 0, isDate = style => isDateFormat(NUMFMT_CODES[style?.numfmt] ?? style?.numfmt ?? 'General');
  const sheets = [], tableParts = [], comments = [], people = new Map([...relMap.values()].filter(({ type }) => type === 'person').flatMap(({ target }) => elements(readXml(target), 'person').map(({ open }) => [attr(open, 'id'), attr(open, 'displayName')])));
  const printed = elements(wbXml, 'definedName').filter(({ open }) => /^_xlnm\.Print_/.test(attr(open, 'name') ?? '')).map(({ open, body }) => [+attr(open, 'localSheetId'), attr(open, 'name'), unescapeXml(body)]);
  let skipped = 0; for (const [tagIndex, { open: tag }] of elements(wbXml, 'sheet').entries()) {
    const sName = attr(tag, 'name') || `Sheet${sheets.length + 1}`, relation = relMap.get(attr(tag, 'r:id') ?? `rId${sheets.length + 1}`), hidden = /hidden/i.test(attr(tag, 'state') ?? '');
    if (relation?.type === 'chartsheet' || relation?.type === 'dialogsheet') { drop('chart sheet'); continue; }
    const part = relation?.target || `xl/worksheets/sheet${sheets.length + 1}.xml`;
    requireValue(entries.has(part), 'INVALID', `The sheet "${sName}" could not be read from this file`);
    const sXml = readXml(part), rels = relations(part), cells = {}, styles = {}, merges = [], columnWidths = {}, sharedFormulas = new Map(), sheetId = `sheet_${sheets.length + 1}`, first = tagName => elements(sXml, tagName)[0];
    const pane = first('pane')?.open, frozen = pane && attr(pane, 'state')?.startsWith('frozen'), freezeColumns = frozen ? +(attr(pane, 'xSplit') || 0) : 0, freezeRows = frozen ? +(attr(pane, 'ySplit') || 0) : 0;
    for (const { open } of elements(sXml, 'mergeCell')) { const r = parseA1Range(attr(open, 'ref') || '', OFFICE_LIMITS); if (r && r.start !== r.end) merges.push({ start: r.start, end: r.end }); }
    for (const { open } of elements(first('cols')?.body ?? '', 'col')) if (attr(open, 'customWidth') && +attr(open, 'width') > 0) {
      for (let c = +attr(open, 'min') - 1; c < Math.min(+attr(open, 'max'), OFFICE_LIMITS.columns); c++) columnWidths[c] = Math.max(COLUMN_WIDTH.min, Math.min(COLUMN_WIDTH.max, Math.round(+attr(open, 'width') * 7 + 5)));
    }
    for (const { open, body } of elements(first('sheetData')?.body ?? '', 'c')) {
      const rAddr = attr(open, 'r'), at = rAddr && parseA1Ref(rAddr, OFFICE_LIMITS);
      if (!at) { if (/<(?:v|f|is)\b/.test(body)) skipped++; continue; }
      const t = attr(open, 't') || 'n', st = xfStyles[+(attr(open, 's') || 0)];
      if (st && Object.keys(st).length) styles[rAddr] = { ...st };
      if (!body) continue;
      const formula = elements(body, 'f')[0], source = formula?.body.trim(), value = elements(body, 'v')[0], group = formula && attr(formula.open, 't') === 'shared' ? attr(formula.open, 'si') : null, main = sharedFormulas.get(group);
      if (group !== null && source) sharedFormulas.set(group, { at, formula: fromFileFormula(unescapeXml(source)) });
      if (group !== null && main && !source) cells[rAddr] = { type: 'formula', value: offsetFormulaReferences(main.formula, at.row - main.at.row, at.column - main.at.column) };
      else if (source) cells[rAddr] = { type: 'formula', value: fromFileFormula(unescapeXml(source)) };
      else if (t === 'inlineStr') cells[rAddr] = { type: 'text', value: textOf(body) };
      else if (value) {
        const rv = unescapeXml(value.body);
        if (t === 's' || t === 'str' || t === 'e') cells[rAddr] = { type: 'text', value: t === 's' ? shared[+rv] ?? '' : rv };
        else if (t === 'b') cells[rAddr] = { type: 'boolean', value: rv === '1' || rv.toLowerCase() === 'true' };
        else if (t === 'd') { const time = Date.parse(/T/.test(rv) ? rv.replace(/(?<=T[\d:.]+)$/, 'Z') : rv + 'T00:00:00Z'); if (Number.isFinite(time)) { cells[rAddr] = { type: 'number', value: (time - EXCEL_EPOCH) / 86400000 }; if (!isDate(st)) styles[rAddr] = { ...st, numfmt: 'date' }; } }
        else if (Number.isFinite(+rv)) cells[rAddr] = { type: 'number', value: +rv + (shift && isDate(st) ? shift : 0) };
      }
    }
    const listValues = source => {
      // A list that reads other cells becomes a fixed list of what they hold now.
      const [sheetName, range] = splitRef(source), owner = sheetName === null ? cells : sheets.find(sheet => sheet.name === sheetName)?.cells, area = owner && parseA1Range(range);
      return area?.addresses.map(address => owner[address]).filter(cell => cell && cell.type !== 'formula').map(cell => String(cell.value));
    };
    const validations = {}, conditionalRules = [], hyperlinks = {}, notes = {}, sparklines = {}, charts = [], extension = first('extLst')?.body ?? '', main = extension ? sXml.replace(extension, '') : sXml;
    for (const { open, body } of elements(main, 'dataValidation')) {
      const rule = readValidation(open, body, listValues), ranges = (attr(open, 'sqref') ?? '').split(/\s+/).map(fitRange).filter(Boolean); if (!rule) { drop('validation rule'); continue; }
      const { fixed, ...kept } = rule; if (fixed) drop('drop-down list that read other cells is now a fixed list', 1, 'drop-down lists that read other cells are now fixed lists');
      for (const range of ranges) validations[range] = { ...kept };
    }
    const conditions = elements(main, 'conditionalFormatting').flatMap(({ open, body }) => elements(body, 'cfRule').map(rule => ({ ranges: (attr(open, 'sqref') ?? '').split(/\s+/).map(fitRange).filter(Boolean), priority: +(attr(rule.open, 'priority') || 0), rule: readCondition(rule.open, rule.body, tones) })));
    drop('conditional format', conditions.filter(({ rule }) => !rule).length);
    for (const { ranges, rule } of conditions.filter(item => item.rule).sort((a, b) => b.priority - a.priority)) for (const range of ranges) conditionalRules.push({ id: `cond_${conditionalRules.length + 1}`, range, ...rule });
    for (const { open } of elements(main, 'hyperlink')) {
      const range = fitRange(attr(open, 'ref')), address = range?.split(':')[0], location = attr(open, 'location'), target = rels.get(attr(open, 'r:id'))?.target, url = target ? target + (location ? '#' + location : '') : location ? '#' + location : null;
      if (address && url && (url.startsWith('#') || WEB_LINK.test(url))) hyperlinks[address] = { url, label: attr(open, 'display') || (cells[address]?.type === 'text' ? cells[address].value : url) }; else drop('link');
    }
    for (const { type, target } of rels.values()) {
      if (type === 'comments') for (const { open, body } of elements(readXml(target), 'comment')) { const address = parseA1Ref(attr(open, 'ref'))?.address, text = textOf(body); if (address && text && !/^\[Threaded comment\]/.test(text)) notes[address] = text; }
      else if (type === 'threadedComment') {
        const threads = new Map();
        for (const { open, body } of elements(readXml(target), 'threadedComment')) {
          const item = { id: attr(open, 'id') ?? `comment_${comments.length + 1}`, author: people.get(attr(open, 'personId')) || 'Reviewer', text: elements(body, 'text').map(entry => unescapeXml(entry.body)).join(''), createdAt: attr(open, 'dT') || DEFAULT_ISO }, parent = threads.get(attr(open, 'parentId')), address = parseA1Ref(attr(open, 'ref'))?.address;
          if (parent) parent.replies.push(item);
          else if (address) { const thread = { ...item, targetId: `${sName}!${address}`, targetKind: 'cell', quote: '', resolved: attr(open, 'done') === '1', replies: [] }; threads.set(item.id, thread); comments.push(thread); }
        }
      } else if (type === 'table') tableParts.push({ sheetId, xml: readXml(target) });
      else if (type === 'pivotTable') drop('pivot table');
      else if (type === 'drawing') {
        const drawing = readXml(target); drop('image or shape', elements(drawing, 'pic').length + elements(drawing, 'sp').length, 'images or shapes');
        for (const chartPart of relations(target).values()) if (/^chart/.test(chartPart.type) && !/Style|Color/i.test(chartPart.type)) { const chart = chartPart.type === 'chart' ? readChart(readXml(chartPart.target), sName) : null; if (chart) charts.push({ id: `chart_${charts.length + 1}`, ...chart }); else drop('chart'); }
      }
    }
    for (const group of elements(extension, 'sparklineGroup')) for (const { body } of elements(group.body, 'sparkline')) {
      const [owner, source] = splitRef(unescapeXml(elements(body, 'f')[0]?.body ?? '')), range = fitRange(source), address = parseA1Ref((elements(body, 'sqref')[0]?.body ?? '').split(':')[0])?.address, type = attr(group.open, 'type');
      if (address && range && owner === sName) sparklines[address] = { kind: type === 'column' ? 'bar' : type === 'stacked' ? 'winloss' : 'line', range }; else drop('sparkline');
    }
    drop('conditional format', elements(extension, 'cfRule').filter(({ open }) => attr(open, 'type') !== 'dataBar').length); drop('validation rule', elements(extension, 'dataValidation').length);
    if (/(?:hashValue|password)="/.test(first('sheetProtection')?.open ?? '')) drop('sheet password');
    const auto = first('autoFilter'), { filter, lost } = auto ? readFilter(auto.open, auto.body) : { filter: null, lost: 0 }; drop('filter condition', lost);
    const layout = readSheetLayout(main, first('sheetData')?.body ?? '', printed.filter(([index]) => index === tagIndex).map(([, name, text]) => [name, text]), parseOfficeCell), refiltered = filter ? evaluateSheetView(createOfficeWorkbook({ sheets: [{ sheetId, name: sName, cells, filter }] }), sheetId).hiddenRows : [];
    layout.hiddenRows = layout.hiddenRows.filter(row => !refiltered.includes(row));
    sheets.push({ ...layout, sheetId, name: sName, hidden, tabColor: colourOf(sXml, 'tabColor')?.replace(/^/, '#') ?? null, freezeRows, freezeColumns, cells, styles, merges, filter, columnWidths, validations, conditionalRules, hyperlinks, notes, sparklines, charts });
  }
  if (skipped) onSkipped?.(skipped); const namedRanges = {};
  for (const { open, body } of elements(wbXml, 'definedName')) {
    const dn = attr(open, 'name'), ex = unescapeXml(body).trim(); if (!dn || dn.startsWith('_xlnm.') || attr(open, 'hidden') === '1') continue;
    const [owner, rng] = splitRef(ex), target = owner && sheets.find(s => s.name.toLowerCase() === owner.toLowerCase());
    if (target && parseA1Range(rng, OFFICE_LIMITS)) namedRanges[dn] ??= { sheetId: target.sheetId, range: rng }; else drop('defined name');
  }
  if (/macroEnabled/i.test(readXml('[Content_Types].xml'))) drop('set of macros', 1, 'sets of macros');
  drop('link to another workbook', [...relMap.values()].filter(({ type }) => type === 'externalLink').length, 'links to other workbooks');
  const activeTab = +(attr(elements(wbXml, 'workbookView')[0]?.open ?? '', 'activeTab') ?? 0), book = createOfficeWorkbook({ name: bookName, sheets, namedRanges, comments, activeSheetId: sheets[activeTab]?.hidden ? undefined : sheets[activeTab]?.sheetId }), evaluated = tableParts.length ? evaluateOfficeWorkbook(book) : null;
  for (const { sheetId, xml } of tableParts) {
    const open = elements(xml, 'table')[0]?.open ?? '', title = attr(open, 'displayName') ?? attr(open, 'name'), table = title && tableFromRange(book, sheetId, fitRange(attr(open, 'ref')), { id: title, name: title.replaceAll('_', ' ') }, evaluated);
    if (table) book.tables[table.id] = table; else drop('table');
  }
  if (dropped.size) onDropped?.([...dropped].map(([one, { count, many }]) => plural(count, one, many)));
  return book;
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

export function exportSheetCsv(inputBook, sheetId = null, { useDisplay = false } = {}) {
  const book = inputBook?.contract === OFFICE_CONTRACT ? inputBook : upgradeV1ToOffice(inputBook);
  const sheet = Object.hasOwn(book.sheets, sheetId ?? book.activeSheetId) ? book.sheets[sheetId ?? book.activeSheetId] : Object.values(book.sheets).find(s => s.name === sheetId);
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
  rows.forEach((row, r) => row.forEach((val, c) => { const p = dataCell(val); if (!p) return; if (r < OFFICE_LIMITS.rows && c < OFFICE_LIMITS.columns) cells[addressOf(r, c)] = p; else skipped++; }));
  if (skipped) onSkipped?.(skipped);
  return workbook ? applyOfficeCommand(workbook, { type: 'addSheet', name: sheetName, cells }) : createOfficeWorkbook({ name, sheetId, sheetName, cells });
}
