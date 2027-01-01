import { addressOf } from './schema.mjs';
import { OFFICE_LIMITS, parseA1Range, parseA1Ref } from './formula-parser.mjs';
import { FONT_SIZE, MARGINS, PAPER, ROW_HEIGHT, SHEET_PERMISSIONS, ZOOM } from './sheet-commands.mjs';
import { COLOR_SCALES, ICON_SETS } from './conditional-format.mjs';
import { attr, elements, escapeXml, unescapeXml } from './xml.mjs';

/** How a worksheet's layout, page setup, protection and extra rules are written to and read from an Excel file. */
const LOCKS = Object.freeze({ format: ['formatCells'], lines: ['formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'deleteColumns', 'deleteRows'], sort: ['sort'], filter: ['autoFilter'] });
const CODES = Object.freeze({ page: 'P', pages: 'N', date: 'D', time: 'T', file: 'F', sheet: 'A' });
const ICONS = Object.freeze({ arrows: '3Arrows', signs: '3Symbols2', dots: '3TrafficLights1' });
const yes = (open, name, usual = false) => { const value = attr(open, name); return value === null ? usual : value === '1' || value === 'true'; };
const near = (a, b) => Math.abs(a - b) < 0.011;

/** A font, alignment and lock, beyond bold and colour. */
export const fontXml = style => `<sz val="${style.size ?? FONT_SIZE.usual}"/>`;
export const fontName = style => `<name val="${escapeXml(style.font || 'Aptos')}"/>`;
export function alignmentXml(style) {
  const parts = [['left', 'center', 'right'].includes(style.align) ? ` horizontal="${style.align}"` : style.indent ? ' horizontal="left"' : '', { top: ' vertical="top"', middle: ' vertical="center"' }[style.valign] ?? '', style.rotate ? ` textRotation="${style.rotate < 0 ? 90 - style.rotate : style.rotate}"` : '', style.wrap ? ' wrapText="1"' : '', style.indent ? ` indent="${style.indent}"` : ''].join('');
  return { apply: `${parts ? ' applyAlignment="1"' : ''}${style.unlocked ? ' applyProtection="1"' : ''}`, body: `${parts ? `<alignment${parts}/>` : ''}${style.unlocked ? '<protection locked="0"/>' : ''}` };
}
export function readFont(body, usual) {
  const size = Number(attr(elements(body, 'sz')[0]?.open ?? '', 'val')), font = attr(elements(body, 'name')[0]?.open ?? '', 'val');
  return { ...(size && size !== usual.size && size >= FONT_SIZE.min && size <= FONT_SIZE.max ? { size } : {}), ...(font && font !== usual.font ? { font } : {}) };
}
export const usualFont = body => ({ size: Number(attr(elements(body, 'sz')[0]?.open ?? '', 'val')) || FONT_SIZE.usual, font: attr(elements(body, 'name')[0]?.open ?? '', 'val') });
export function readAlignment(body) {
  const open = elements(body, 'alignment')[0]?.open ?? '', lock = elements(body, 'protection')[0]?.open, valign = { top: 'top', center: 'middle' }[attr(open, 'vertical')], turn = Number(attr(open, 'textRotation') || 0), indent = Number(attr(open, 'indent') || 0);
  return { ...(valign ? { valign } : {}), ...(turn > 0 && turn <= 180 ? { rotate: turn > 90 ? 90 - turn : turn } : {}), ...(indent > 0 && indent <= 15 ? { indent } : {}), ...(lock && !yes(lock, 'locked', true) ? { unlocked: true } : {}) };
}

/** Everything about one sheet that is neither a cell nor a rule. `widths` are `[column, characters, kind]`. */
export function sheetLayoutXml(sheet, widths, filteredRows) {
  const hiddenRows = new Set([...filteredRows, ...sheet.hiddenRows]), hiddenColumns = new Set(sheet.hiddenColumns), { view, page } = sheet;
  const rows = new Set([...hiddenRows, ...Object.keys(sheet.rowHeights).map(Number), ...Object.keys(sheet.rowLevels).map(Number)]);
  const rowAttributes = row => `${sheet.rowHeights[row] ? ` ht="${sheet.rowHeights[row] * 0.75}" customHeight="1"` : ''}${hiddenRows.has(row) ? ' hidden="1"' : ''}${sheet.rowLevels[row] ? ` outlineLevel="${sheet.rowLevels[row]}"` : ''}`;
  const sizes = new Map(widths.map(([column, size, kind]) => [column, [size, kind]])), columns = [...new Set([...sizes.keys(), ...hiddenColumns, ...Object.keys(sheet.columnLevels).map(Number)])].sort((a, b) => a - b);
  const cols = columns.map(column => { const [size, kind] = sizes.get(column) ?? [9.14, null]; return `<col min="${column + 1}" max="${column + 1}" width="${size.toFixed(2)}"${kind ? ` ${kind}="1"` : ''}${hiddenColumns.has(column) ? ' hidden="1"' : ''}${sheet.columnLevels[column] ? ` outlineLevel="${sheet.columnLevels[column]}"` : ''}/>`; }).join('');
  const depth = levels => Math.max(0, ...Object.values(levels)), format = depth(sheet.rowLevels) || depth(sheet.columnLevels) ? `<sheetFormatPr defaultRowHeight="15"${depth(sheet.rowLevels) ? ` outlineLevelRow="${depth(sheet.rowLevels)}"` : ''}${depth(sheet.columnLevels) ? ` outlineLevelCol="${depth(sheet.columnLevels)}"` : ''}/>` : '';
  const viewAttributes = `${view.formulas ? ' showFormulas="1"' : ''}${view.gridlines === false ? ' showGridLines="0"' : ''}${view.headings === false ? ' showRowColHeaders="0"' : ''}`, zoom = view.zoom ? ` zoomScale="${view.zoom}" zoomScaleNormal="${view.zoom}"` : '', fit = page.fitWidth || page.fitHeight;
  const protection = sheet.protection ? `<sheetProtection sheet="1" objects="1" scenarios="1"${Object.entries(LOCKS).filter(([name]) => sheet.protection.allow.includes(name)).flatMap(([, names]) => names).map(name => ` ${name}="0"`).join('')}/>` : '';
  const shown = cell => cell === null ? '' : cell.type === 'boolean' ? (cell.value ? 'TRUE' : 'FALSE') : String(cell.value);
  const scenarios = sheet.scenarios.length ? `<scenarios current="0" show="0">${sheet.scenarios.map(({ name, cells }) => `<scenario name="${escapeXml(name)}" count="${Object.keys(cells).length}" user="agentic-sheets">${Object.entries(cells).map(([address, cell]) => `<inputCells r="${address}" val="${escapeXml(shown(cell))}"/>`).join('')}</scenario>`).join('')}</scenarios>` : '';
  const margins = MARGINS[page.margins], hasPage = Object.keys(page).some(key => !['printArea', 'titleRows', 'titleColumns'].includes(key)), paper = PAPER[page.paper]?.[0];
  const coded = text => escapeXml(`&C${String(text).replaceAll('&', '&&').replace(/\{(\w+)\}/g, (token, name) => CODES[name] ? `&${CODES[name]}` : token)}`), breaks = (tag, list, limit) => list?.length ? `<${tag} count="${list.length}" manualBreakCount="${list.length}">${list.map(at => `<brk id="${at}" max="${limit}" man="1"/>`).join('')}</${tag}>` : '';
  const print = `${page.printGridlines || page.printHeadings ? `<printOptions${page.printHeadings ? ' headings="1"' : ''}${page.printGridlines ? ' gridLines="1"' : ''}/>` : ''}${hasPage ? `<pageMargins left="${(margins ?? MARGINS.normal)[0]}" right="${(margins ?? MARGINS.normal)[0]}" top="${(margins ?? MARGINS.normal)[1]}" bottom="${(margins ?? MARGINS.normal)[1]}" header="0.3" footer="0.3"/>` : ''}${paper || page.scale || fit || page.orientation ? `<pageSetup${paper ? ` paperSize="${paper}"` : ''}${page.scale && !fit ? ` scale="${page.scale}"` : ''}${fit ? ` fitToWidth="${page.fitWidth ?? 0}" fitToHeight="${page.fitHeight ?? 0}"` : ''}${page.orientation ? ` orientation="${page.orientation}"` : ''}/>` : ''}${page.header || page.footer ? `<headerFooter>${page.header ? `<oddHeader>${coded(page.header)}</oddHeader>` : ''}${page.footer ? `<oddFooter>${coded(page.footer)}</oddFooter>` : ''}</headerFooter>` : ''}${breaks('rowBreaks', page.rowBreaks, 16383)}${breaks('colBreaks', page.columnBreaks, 1048575)}`;
  return { rows, rowAttributes, cols, format, viewAttributes: viewAttributes + zoom, properties: fit ? '<pageSetUpPr fitToPage="1"/>' : '', guard: protection + scenarios, print };
}
/** The workbook names that Excel uses for a sheet's print area and repeated headings. */
export function printNames(page, sheetRef, index) {
  const list = [], name = (key, text) => list.push(`<definedName name="_xlnm.${key}" localSheetId="${index}">${escapeXml(text)}</definedName>`), fixed = range => range.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
  if (page.printArea) name('Print_Area', `${sheetRef}!${fixed(page.printArea)}`);
  const titles = [page.titleColumns && `${sheetRef}!$A:$${addressOf(0, page.titleColumns - 1).slice(0, -1)}`, page.titleRows && `${sheetRef}!$1:$${page.titleRows}`].filter(Boolean); if (titles.length) name('Print_Titles', titles.join(','));
  return list;
}

/** Read the layout back. `names` are the sheet's own print names, as `[name, text]`. */
export function readSheetLayout(xml, rowsXml, names, parseCell) {
  const first = tag => elements(xml, tag)[0], open = tag => first(tag)?.open ?? '', out = { rowHeights: {}, hiddenRows: [], rowLevels: {}, hiddenColumns: [], columnLevels: {}, view: {}, page: {}, protection: null, scenarios: [] };
  for (const [, tag] of rowsXml.matchAll(/<(?:\w+:)?row\b([^>]*)>/g)) { const row = Number(attr(' ' + tag, 'r')) - 1; if (!(row >= 0 && row < OFFICE_LIMITS.rows)) continue; const height = Math.round(Number(attr(' ' + tag, 'ht')) / 0.75), level = Number(attr(' ' + tag, 'outlineLevel') || 0);
    if (yes(' ' + tag, 'customHeight') && height >= ROW_HEIGHT.min && height <= ROW_HEIGHT.max) out.rowHeights[row] = height; if (yes(' ' + tag, 'hidden')) out.hiddenRows.push(row); if (level) out.rowLevels[row] = Math.min(7, level); }
  for (const { open: tag } of elements(first('cols')?.body ?? '', 'col')) for (let column = Number(attr(tag, 'min')) - 1; column < Math.min(Number(attr(tag, 'max')), OFFICE_LIMITS.columns); column++) { if (yes(tag, 'hidden')) out.hiddenColumns.push(column); const level = Number(attr(tag, 'outlineLevel') || 0); if (level) out.columnLevels[column] = Math.min(7, level); }
  const view = open('sheetView'), zoom = Number(attr(view, 'zoomScale') || 100); if (!yes(view, 'showGridLines', true)) out.view.gridlines = false; if (!yes(view, 'showRowColHeaders', true)) out.view.headings = false; if (yes(view, 'showFormulas')) out.view.formulas = true; if (zoom !== 100) out.view.zoom = Math.max(ZOOM.min, Math.min(ZOOM.max, zoom));
  const guard = first('sheetProtection')?.open; if (guard && yes(guard, 'sheet')) out.protection = { allow: Object.keys(SHEET_PERMISSIONS).filter(name => LOCKS[name].every(key => attr(guard, key) === '0' || attr(guard, key) === 'false')) };
  for (const { open: tag, body } of elements(first('scenarios')?.body ?? '', 'scenario')) out.scenarios.push({ name: attr(tag, 'name') ?? 'Scenario', cells: Object.fromEntries(elements(body, 'inputCells').flatMap(({ open: cell }) => { const at = parseA1Ref(attr(cell, 'r') ?? ''); return at ? [[at.address, parseCell(attr(cell, 'val') ?? '')]] : []; })) });
  const setup = open('pageSetup'), margins = open('pageMargins'), options = open('printOptions'), paper = Object.keys(PAPER).find(name => PAPER[name][0] === Number(attr(setup, 'paperSize'))), fit = yes(elements(first('sheetPr')?.body ?? '', 'pageSetUpPr')[0]?.open ?? '', 'fitToPage'), scale = Number(attr(setup, 'scale') || 100), page = out.page;
  if (attr(setup, 'orientation') === 'landscape' || attr(setup, 'orientation') === 'portrait') page.orientation = attr(setup, 'orientation'); if (paper) page.paper = paper;
  if (fit) { const wide = Number(attr(setup, 'fitToWidth') ?? 1), tall = Number(attr(setup, 'fitToHeight') ?? 1); if (wide) page.fitWidth = wide; if (tall) page.fitHeight = tall; } else if (scale !== 100 && scale >= 10 && scale <= 400) page.scale = scale;
  const known = Object.keys(MARGINS).find(name => near(Number(attr(margins, 'left')), MARGINS[name][0]) && near(Number(attr(margins, 'top')), MARGINS[name][1])); if (known && known !== 'normal') page.margins = known;
  if (yes(options, 'gridLines')) page.printGridlines = true; if (yes(options, 'headings')) page.printHeadings = true;
  const plain = tag => unescapeXml(first(tag)?.body ?? '').split(/(?<!&)&[LCR]/).filter(Boolean).map(part => part.replace(/&"[^"]*"|(?<!&)&\d+|(?<!&)&[BIUSXYE]/g, '').replace(/(?<!&)&([PNDTFA])/g, (_, code) => `{${Object.keys(CODES).find(name => CODES[name] === code)}}`).replaceAll('&&', '&').trim()).filter(Boolean).join(' '); if (plain('oddHeader')) page.header = plain('oddHeader'); if (plain('oddFooter')) page.footer = plain('oddFooter');
  for (const [tag, key, limit] of [['rowBreaks', 'rowBreaks', OFFICE_LIMITS.rows], ['colBreaks', 'columnBreaks', OFFICE_LIMITS.columns]]) { const list = elements(first(tag)?.body ?? '', 'brk').map(({ open: brk }) => Number(attr(brk, 'id'))).filter(at => at > 0 && at < limit); if (list.length) page[key] = list; }
  for (const [name, text] of names) for (const part of text.split(/,(?=(?:[^']*'[^']*')*[^']*$)/)) {
    const ref = part.slice(part.lastIndexOf('!') + 1).replaceAll('$', ''), rows = /^1:(\d+)$/.exec(ref), columns = /^A:([A-Z]{1,2})$/.exec(ref);
    if (name === '_xlnm.Print_Area' && parseA1Range(ref) && !page.printArea) page.printArea = ref; else if (name === '_xlnm.Print_Titles' && rows) page.titleRows = +rows[1]; else if (name === '_xlnm.Print_Titles' && columns) page.titleColumns = parseA1Ref(columns[1] + '1').column + 1;
  }
  return out;
}

/** Rules that compare a cell with the rest of its range, or colour it by its place on a scale. */
export function extraConditionXml(rule, priority, dxf) {
  const { kind } = rule, point = (type, color) => [`<cfvo type="${type}"${type === 'percentile' ? ' val="50"' : ''}/>`, `<color rgb="FF${color}"/>`];
  if (kind === 'colorScale') { const [low, middle, high] = COLOR_SCALES[rule.scale] ?? COLOR_SCALES.greenRed, points = [point('min', low), ...(middle ? [point('percentile', middle)] : []), point('max', high)]; return `<cfRule type="colorScale" priority="${priority}"><colorScale>${points.map(([stop]) => stop).join('')}${points.map(([, color]) => color).join('')}</colorScale></cfRule>`; }
  if (kind === 'iconSet') return `<cfRule type="iconSet" priority="${priority}"><iconSet iconSet="${ICONS[rule.icons] ?? ICONS.arrows}"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>`;
  if (kind === 'duplicate' || kind === 'unique') return `<cfRule type="${kind}Values" ${dxf()}/>`; if (kind === 'aboveAverage' || kind === 'belowAverage') return `<cfRule type="aboveAverage" ${dxf()}${kind === 'belowAverage' ? ' aboveAverage="0"' : ''}/>`;
  return kind === 'bottomN' ? `<cfRule type="top10" ${dxf()} bottom="1" rank="${Math.max(1, Math.trunc(rule.n || 10))}"/>` : null;
}
export function readExtraCondition(open, body, tone) {
  const type = attr(open, 'type');
  if (type === 'colorScale') { const colors = elements(body, 'color').map(({ open: color }) => attr(color, 'rgb')?.slice(2).toUpperCase() ?? null), scale = Object.keys(COLOR_SCALES).find(name => JSON.stringify(COLOR_SCALES[name].filter(Boolean)) === JSON.stringify(colors)); return scale ? { kind: 'colorScale', scale } : null; }
  if (type === 'iconSet') { const name = attr(elements(body, 'iconSet')[0]?.open ?? '', 'iconSet') ?? '3TrafficLights1', icons = Object.keys(ICONS).find(key => ICONS[key] === name); return icons && ICON_SETS[icons] && !/reverse="1"/.test(body) ? { kind: 'iconSet', icons } : null; }
  if (type === 'duplicateValues' || type === 'uniqueValues') return { kind: type.replace('Values', ''), tone }; if (type === 'aboveAverage' && !attr(open, 'stdDev') && attr(open, 'equalAverage') !== '1') return { kind: yes(open, 'aboveAverage', true) ? 'aboveAverage' : 'belowAverage', tone };
  return type === 'top10' && yes(open, 'bottom') && !yes(open, 'percent') ? { kind: 'bottomN', n: Number(attr(open, 'rank')) || 10, tone } : null;
}
