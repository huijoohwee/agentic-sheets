import { buildPresentationArtifactFromDeck, buildSlideDeckSpec, editSlides, lintSlideDeck, openPresentation, readPresentation, readSlideBodies, readSlideParagraphs, renderSlideDeckSvg } from './graph-slides.mjs';
import { evaluateOfficeWorkbook } from './formula-engine.mjs';
import { addressOf } from './schema.mjs';
import { bindLiveTokens, chartSeries, formatCellValue, parseA1Range } from './workbook-model.mjs';

export { SLIDE_STEP_EFFECTS, SLIDE_TRANSITIONS } from './graph-slides.mjs';
export const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const LAYOUTS = new Set(['title', 'content', 'two-column', 'table-spotlight', 'metrics-grid', 'section']);
const SETTINGS = Object.freeze({ layout: 'default', unknownLayout: '', transition: 'none', background: '', footer: '', steps: true });
/** Every edit keeps a copy of the workbook for undo, so its pictures have a limit. */
const MEDIA_BYTES = 4 * 1024 * 1024;
const LIVE_TABLE = { rows: 30, columns: 12 };

const lineOf = ({ marker, ordinal, runs }) => (marker === 'bullet' ? '• ' : marker ? `${ordinal}. ` : '') + runs.map(run => run.text).join('');
/** Styled paragraphs for the file, and the same words as plain text for the preview and the checks. */
function bodyText(text) {
  const paragraphs = readSlideParagraphs(text);
  return { paragraphs, text: paragraphs.map(lineOf).join('\n') };
}

/** A worksheet chart as the slide draws it, read from the cells each time. */
function liveChart({ sheetId, chartId }, book, evaluated) {
  const chart = book?.sheets[sheetId]?.charts?.find(item => item.id === chartId); if (!chart) return null;
  const { names, points } = chartSeries(book, sheetId, chart, evaluated), shown = points.slice(0, 100); if (!shown.length) return null;
  return { kind: 'xy', ...(chart.kind === 'area' ? { style: { area: true } } : {}), title: chart.title || '', horizontal: false, xTitle: '', yTitle: '', yMin: null, yMax: null,
    categories: shown.map(point => point.label), series: [{ name: names[chart.series || 0] || names[0] || 'Value', type: chart.kind === 'column' ? 'bar' : 'line', values: shown.map(point => point.value) }] };
}
/** A worksheet range as a slide table, with each value formatted as its cell shows it. */
function liveTable({ sheetId, range }, book, evaluated) {
  const sheet = book?.sheets[sheetId], box = sheet && parseA1Range(range, sheet); if (!box) return null;
  const columns = Math.min(box.endCol - box.startCol + 1, LIVE_TABLE.columns), rows = Math.min(box.endRow - box.startRow + 1, LIVE_TABLE.rows);
  const at = (row, column) => { const address = addressOf(box.startRow + row, box.startCol + column), cell = evaluated.sheets[sheetId]?.[address]; return cell?.value == null ? '' : cell.error ? cell.display : formatCellValue(cell.value, sheet.styles?.[address]?.numfmt || 'general'); };
  const grid = Array.from({ length: rows }, (_, row) => Array.from({ length: columns }, (_, column) => String(at(row, column))));
  const numeric = column => grid.length > 1 && grid.slice(1).every((_, row) => typeof evaluated.sheets[sheetId]?.[addressOf(box.startRow + row + 1, box.startCol + column)]?.value === 'number');
  return { columns: grid[0], rows: grid.slice(1), alignments: grid[0].map((_, column) => numeric(column) ? 'right' : null) };
}
/** Fill an element in: its words from live cells, and a linked chart or table from the worksheet. */
function placeElement(element, id, { bind, book, evaluated }) {
  const kind = element.kind || 'body', placed = { ...element, id: element.id || id, kind, x: +(element.x ?? 56), y: +(element.y ?? 132), width: +(element.width ?? 848), height: +(element.height ?? 320), fontSize: +(element.fontSize ?? 18), text: bind(element.text) };
  delete placed.live;
  const bindRuns = runs => runs.map(run => ({ ...run, text: bind(run.text) }));
  if (element.live && evaluated) {
    const chart = kind === 'chart' && liveChart(element.live, book, evaluated), table = kind === 'table' && liveTable(element.live, book, evaluated);
    if (chart) return { ...placed, chart, text: chart.title || chart.categories.join(', ') };
    if (table) return { ...placed, table, text: [table.columns, ...table.rows].map(row => row.join(' | ')).join('\n') };
    return { ...placed, kind: 'body', ...bodyText(`This ${kind} is no longer in the workbook.`) };
  }
  if (element.table) return { ...placed, table: { ...element.table, columns: element.table.columns.map(bind), rows: element.table.rows.map(row => row.map(bind)), ...(element.table.runs ? { runs: element.table.runs.map(row => row.map(bindRuns)) } : {}) } };
  if (element.paragraphs) return { ...placed, paragraphs: element.paragraphs.map(paragraph => ({ ...paragraph, runs: bindRuns(paragraph.runs) })) };
  return kind === 'body' ? { ...placed, ...bodyText(placed.text) } : placed;
}

/** Place one structured slide: title, subtitle, metric cards and body, or the elements it already carries. */
function placeSlide(slide, index, context) {
  const { bind } = context, id = slide.id || `slide_${index + 1}`, title = bind(slide.title).replace(/\s*\n\s*/g, ' '), elements = [];
  const add = (name, kind, text, box, fontSize) => { if (text.trim()) elements.push({ id: `${id}_${name}`, kind, text, ...box, fontSize, ...(kind === 'body' ? bodyText(text) : {}) }); };
  if (slide.elements) {
    slide.elements.forEach((element, i) => elements.push(placeElement(element, `${id}_el_${i + 1}`, context)));
  } else {
    let y = 120;
    add('title', 'heading', title, { x: 48, y: 36, width: 864, height: 64 }, 28);
    if (slide.subtitle) { add('subtitle', 'body', bind(slide.subtitle), { x: 48, y: 100, width: 864, height: 36 }, 18); y = 148; }
    const metrics = Array.isArray(slide.metrics) ? slide.metrics : [], across = Math.min(4, metrics.length);
    metrics.forEach((metric, i) => {
      const width = Math.floor((864 - 16 * (across - 1)) / across);
      add(`metric_${i + 1}`, 'metric', `${bind(metric.label)}\n${bind(metric.value)}`, { x: 48 + (i % across) * (width + 16), y: y + Math.floor(i / across) * 104, width, height: 92 }, 20);
    });
    if (metrics.length) y += Math.ceil(metrics.length / across) * 104 + 12;
    add('body', 'body', bind(slide.body ?? slide.markdown), { x: 48, y, width: 864, height: Math.max(40, 484 - y) }, 18);
  }
  // The title layout has room for one line under the title, without bullets.
  const layout = !LAYOUTS.has(slide.layout) || slide.layout === 'title' && (slide.metrics?.length || slide.body) ? 'content' : slide.layout;
  return { index, id, layout, title, elements, speakerNotes: bind(slide.speakerNotes || slide.notes), ...(slide.backdrop ? { backdrop: slide.backdrop } : {}), ...(slide.settings ? { settings: { ...SETTINGS, ...slide.settings } } : {}) };
}

const PLAIN = { bind: value => String(value ?? '') };
const isPlaced = deck => Array.isArray(deck?.slides) && deck.slides.length > 0;
/** Bind live cells and lay the deck out. The preview, the lint and the exported file all read this model. */
export function layoutPresentation(deck, officeBook = null, evalResult = null) {
  const evaluated = officeBook ? evalResult || evaluateOfficeWorkbook(officeBook) : null;
  const bind = value => officeBook ? bindLiveTokens(String(value ?? ''), officeBook, evaluated) : String(value ?? '');
  const stageWidth = deck?.stageWidth || 960, stageHeight = deck?.stageHeight || 540;
  const model = isPlaced(deck)
    ? { stageWidth, stageHeight, slides: deck.slides.map((slide, index) => placeSlide(slide, index, { bind, book: officeBook, evaluated })) }
    : buildSlideDeckSpec(bind(deck?.markdown), { stageWidth, stageHeight });
  return { ...model, ...lintSlideDeck(model) };
}

const bytesOf = data => Uint8Array.from(atob(data), character => character.charCodeAt(0));
function toBase64(bytes) { let text = ''; for (let at = 0; at < bytes.length; at += 0x8000) text += String.fromCharCode(...bytes.subarray(at, at + 0x8000)); return btoa(text); }
const mediaIn = slide => [slide?.settings?.background, ...[...(slide?.elements ?? []), ...(slide?.backdrop ?? [])].flatMap(element => [element.image?.src, element.video?.src, element.video?.poster])].filter(Boolean);
const assetsOf = (deck, names = Object.keys(deck?.assets ?? {})) => Object.fromEntries(names.filter(name => typeof deck?.assets?.[name] === 'string').map(name => [name, bytesOf(deck.assets[name])]));

/** One slide as an SVG picture. Pass the deck to show its pictures. */
export const renderPresentationSlide = (model, index, deck = null) => renderSlideDeckSvg(model, index, { assets: assetsOf(deck, mediaIn(model.slides[index])) });

const stepsIn = element => [element.step ?? 0, ...(element.paragraphs ?? []).map(paragraph => paragraph.step ?? 0)];
export const slideSteps = slide => slide?.settings?.steps === false ? 0 : Math.max(0, ...(slide?.elements ?? []).flatMap(stepsIn));
/** The deck with one slide as it looks after some of its click steps. Words still to come keep their place. */
export function slideAtStep(model, index, step) {
  const elements = model.slides[index].elements.filter(element => (element.step ?? 0) <= step).map(element => element.paragraphs?.some(paragraph => (paragraph.step ?? 0) > step)
    ? { ...element, paragraphs: element.paragraphs.filter(paragraph => (paragraph.step ?? 0) <= step), text: element.paragraphs.filter(paragraph => (paragraph.step ?? 0) <= step).map(lineOf).join('\n'), anchor: 'top' } : element);
  return { ...model, slides: model.slides.map((slide, at) => at === index ? { ...slide, elements } : slide) };
}

export const slideTarget = (deckId, slideId) => `deck:${deckId}:${slideId}`;
/** Write a deck as a PowerPoint file. Comments stay out unless asked for, because a shared deck should not carry them. */
export function exportPresentationPptx(deck, officeBook = null, evalResult = null, { comments = false, onFindings } = {}) {
  const layout = layoutPresentation(deck, officeBook, evalResult), threads = officeBook?.comments ?? [];
  for (const slide of layout.slides) {
    const found = threads.filter(comment => comment.targetId === slideTarget(deck.id, slide.id)).flatMap(({ id, author, text, resolved, createdAt: date, replies = [] }) => [{ id, author, text, resolved, date }, ...replies.map(reply => ({ id: reply.id, author: reply.author, text: reply.text, resolved, date: reply.createdAt }))]);
    if (found.length) slide.comments = [...(slide.comments ?? []), ...found];
  }
  const built = buildPresentationArtifactFromDeck({ deck: layout, title: deck?.title, assets: assetsOf(deck), includeComments: comments });
  onFindings?.(built.findings);
  return built.bytes;
}

/** Read a PowerPoint file as a deck, each part where the file puts it. `dropped` says what does not fit. */
export function importPresentationPptx(bytes, { name = 'PowerPoint deck' } = {}) {
  const { deck, title, assets, dropped } = readPresentation(openPresentation(bytes)), kept = {}, comments = [];
  let used = 0, left = 0;
  for (const [key, data] of Object.entries(assets)) { if (used + data.length > MEDIA_BYTES) { left++; continue; } used += data.length; kept[key] = toBase64(data); }
  const slides = deck.slides.map(({ index: _, comments: marks = [], ...slide }) => { comments.push(...marks.map(({ author, text, resolved, date }) => ({ slideId: slide.id, author, text, resolved, createdAt: date }))); return slide; });
  return { title: title && title !== 'Presentation' ? title : name, stageWidth: deck.stageWidth, stageHeight: deck.stageHeight, slides, comments,
    ...(used ? { assets: kept } : {}), dropped: [...dropped, ...(left ? [`${left} ${left === 1 ? 'picture or video' : 'pictures or videos'} over the 4 MB limit`] : [])] };
}

const freeId = (taken, stem) => { let n = taken.length + 1; while (taken.includes(`${stem}_${n}`)) n++; return `${stem}_${n}`; };
/** The same deck with every slide as placed parts, so a part can be moved, added or taken away. Live words stay live. */
export function placeDeck(deck) {
  const strip = ({ paragraphs, ...element }) => element.kind === 'body' && paragraphs?.every(({ runs }) => runs.every(run => Object.keys(run).length === 1)) ? element : { ...element, ...(paragraphs ? { paragraphs } : {}) };
  const own = ({ index: _, ...slide }) => ({ ...slide, elements: slide.elements.map(strip) });
  if (!isPlaced(deck)) { const { markdown, ...rest } = deck, spec = buildSlideDeckSpec(String(markdown ?? '')); return { ...rest, slides: spec.slides.map(own) }; }
  return { ...deck, slides: deck.slides.map((slide, index) => slide.elements ? slide : own(placeSlide(slide, index, PLAIN))) };
}

/**
 * Make one change to a deck, in whichever form it is kept, and say which slide to show next.
 * `action` is a slide bar action, or `setting`, `notes` or `body` with its new `value`.
 */
export function changeSlides(deck, { action, index, key, value }) {
  const count = isPlaced(deck) ? deck.slides.length : readSlideBodies(String(deck?.markdown ?? '')).length;
  const next = { add: index + 1, duplicate: index + 1, later: index + 1, earlier: index - 1, remove: Math.min(index, count - 2) }[action] ?? index;
  if (!isPlaced(deck)) {
    const hidden = () => layoutPresentation(deck).slides[index]?.settings?.hidden;
    const edit = { add: () => ({ type: 'insert', index: index + 1 }), duplicate: () => ({ type: 'duplicate', index }), remove: () => ({ type: 'remove', index }), earlier: () => ({ type: 'move', index, to: next }), later: () => ({ type: 'move', index, to: next }),
      hide: () => ({ type: 'settings', index, values: { hidden: hidden() ? '' : 'true' } }), setting: () => ({ type: 'settings', index, values: { [key]: value } }), notes: () => ({ type: 'notes', index, notes: value }), body: () => ({ type: 'body', index, markdown: value }) }[action]();
    return { deck: { ...deck, markdown: editSlides(String(deck?.markdown ?? ''), edit) }, index: next };
  }
  const slides = [...deck.slides], slide = slides[index], ids = slides.map(item => item.id), settings = values => { slides[index] = { ...slide, settings: { ...slide.settings, ...values } }; };
  if (action === 'add') { const id = freeId(ids, 'slide'); slides.splice(next, 0, { id, layout: 'content', title: 'New slide', elements: [{ id: `${id}_title`, kind: 'heading', x: 56, y: 48, width: 848, height: 68, fontSize: 28, text: 'New slide' }, { id: `${id}_body`, kind: 'body', x: 56, y: 140, width: 848, height: 320, fontSize: 18, text: '- First point' }], speakerNotes: '' }); }
  else if (action === 'duplicate') slides.splice(next, 0, { ...structuredClone(slide), id: freeId(ids, 'slide') });
  else if (action === 'remove') { if (count === 1) throw new Error('A deck needs at least one slide.'); slides.splice(index, 1); }
  else if (action === 'earlier' || action === 'later') slides.splice(next, 0, ...slides.splice(index, 1));
  else if (action === 'hide') settings({ hidden: !slide.settings?.hidden });
  else if (action === 'setting') {
    if (key === 'advance') { if (value && !(Number(value) > 0)) throw new Error('Slides move on after a number of seconds above 0.'); settings({ advance: value ? Number(value) : undefined }); }
    else settings({ [key]: value || SETTINGS[key] });
  } else if (action === 'notes') slides[index] = { ...slide, speakerNotes: value };
  else if (action === 'body') slides[index] = { ...slide, body: value };
  return { deck: { ...deck, slides }, index: next };
}

/** New words for a part. Lines that did not change keep their look, and new lines take the look of the line they replace. */
function rewrite(element, text) {
  if (element.image) return { ...element, text, image: { ...element.image, alt: text } };
  if (element.table) {
    const { runs: _, ...table } = element.table, grid = text.split('\n').filter(line => line.trim()).map(line => line.split('|').map(cell => cell.trim())); if (!grid.length) throw new Error('A table needs at least one row.');
    const width = Math.max(...grid.map(row => row.length)), [columns, ...rows] = grid.map(row => Array.from({ length: width }, (_, at) => row[at] ?? ''));
    return { ...element, text, table: { ...table, columns, rows, alignments: columns.map((_, at) => table.alignments?.[at] ?? null) } };
  }
  if (!element.paragraphs) return { ...element, text };
  const before = element.paragraphs, paragraphs = readSlideParagraphs(text).map((paragraph, at) => {
    const same = before.find(old => lineOf(old) === lineOf(paragraph)); if (same) return same;
    const { runs: [{ text: _, href: __, ...look } = {}] = [], marker: ___, ordinal: ____, ...like } = before[Math.min(at, before.length - 1)] ?? {};
    return { ...like, ...paragraph, step: like.step ?? 0, runs: paragraph.runs.map(run => ({ ...look, ...run })) };
  });
  return { ...element, text: paragraphs.map(lineOf).join('\n'), paragraphs };
}
/** Change one part of a slide: new `text`, a new place, or `null` to take it away. A new part is added when `id` is not there. */
export function changeElement(deck, index, id, change) {
  const placed = placeDeck(deck), slide = placed.slides[index], found = slide.elements.find(element => element.id === id);
  const edited = found && change && { ...(change.text === undefined ? found : rewrite(found, change.text)), ...Object.fromEntries(Object.entries(change).filter(([key]) => key !== 'text')) };
  const elements = !found ? [...slide.elements, { id: freeId(slide.elements.map(element => element.id), `${slide.id}_part`), fontSize: 18, text: '', ...change }] : change ? slide.elements.map(element => element === found ? edited : element) : slide.elements.filter(element => element !== found);
  const title = edited?.kind === 'heading' ? edited.text.replace(/\s*\n\s*/g, ' ') : slide.title;
  return { ...placed, slides: placed.slides.map((item, at) => at === index ? { ...slide, title, elements } : item) };
}
/** Put a picture on a slide, no larger than the space under the title. */
export function addPicture(deck, index, { name, bytes, width, height, alt = '' }) {
  const used = Object.values(deck.assets ?? {}).reduce((sum, data) => sum + data.length * 0.75, 0); if (used + bytes.length > MEDIA_BYTES) throw new Error('Pictures in one deck are limited to 4 MB.');
  const taken = Object.keys(deck.assets ?? {}), dot = name.lastIndexOf('.'), stem = (dot > 0 ? name.slice(0, dot) : name).replace(/[^\w-]+/g, '-'), end = dot > 0 ? name.slice(dot).toLowerCase() : ''; let key = stem + end; for (let n = 2; taken.includes(key); n++) key = `${stem}-${n}${end}`;
  const stageWidth = deck.stageWidth || 960, stageHeight = deck.stageHeight || 540, scale = Math.min(1, (stageWidth - 112) / width, (stageHeight - 200) / height), box = { width: Math.round(width * scale), height: Math.round(height * scale) };
  return changeElement({ ...deck, assets: { ...deck.assets, [key]: toBase64(bytes) } }, index, null, { kind: 'image', x: Math.round((stageWidth - box.width) / 2), y: 140, ...box, text: alt, image: { src: key, alt, width, height } });
}
/** The words a Markdown or simple slide keeps in one piece. Slides with placed parts are edited part by part. */
export const slideBody = (deck, index) => isPlaced(deck) ? deck.slides[index]?.elements ? null : deck.slides[index]?.body ?? '' : readSlideBodies(String(deck?.markdown ?? ''))[index] ?? '';
