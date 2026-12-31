import { buildPresentationArtifactFromDeck, buildSlideDeckSpec, lintSlideDeck, readSlideParagraphs, renderSlideDeckSvg } from './graph-slides.mjs';
import { evaluateOfficeWorkbook } from './formula-engine.mjs';
import { bindLiveTokens } from './workbook-model.mjs';

export const PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const LAYOUTS = new Set(['title', 'content', 'two-column', 'table-spotlight', 'metrics-grid', 'section']);

/** Styled paragraphs for the file, and the same words as plain text for the preview and the checks. */
function bodyText(text) {
  const paragraphs = readSlideParagraphs(text);
  return { paragraphs, text: paragraphs.map(({ marker, ordinal, runs }) => (marker === 'bullet' ? '• ' : marker ? `${ordinal}. ` : '') + runs.map(run => run.text).join('')).join('\n') };
}

/** Place one structured slide: title, subtitle, metric cards and body, or the elements it already carries. */
function placeSlide(slide, index, bind) {
  const id = slide.id || `slide_${index + 1}`, title = bind(slide.title).replace(/\s*\n\s*/g, ' '), elements = [];
  const add = (name, kind, text, box, fontSize) => { if (text.trim()) elements.push({ id: `${id}_${name}`, kind, text, ...box, fontSize, ...(kind === 'body' ? bodyText(text) : {}) }); };
  if (slide.elements) {
    slide.elements.forEach((el, i) => {
      const text = bind(el.text), kind = el.kind || 'body';
      elements.push({ id: el.id || `${id}_el_${i + 1}`, kind, x: +(el.x ?? 56), y: +(el.y ?? 132), width: +(el.width ?? 848), height: +(el.height ?? 320), fontSize: +(el.fontSize ?? 18), text, ...(kind === 'body' ? bodyText(text) : {}) });
    });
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
  return { index, id, layout, title, elements, speakerNotes: bind(slide.speakerNotes || slide.notes) };
}

/** Bind live cells and lay the deck out. The preview, the lint and the exported file all read this model. */
export function layoutPresentation(deck, officeBook = null, evalResult = null) {
  const evaluated = officeBook ? evalResult || evaluateOfficeWorkbook(officeBook) : null;
  const bind = value => officeBook ? bindLiveTokens(String(value ?? ''), officeBook, evaluated) : String(value ?? '');
  const stageWidth = deck?.stageWidth || 960, stageHeight = deck?.stageHeight || 540;
  const model = Array.isArray(deck?.slides) && deck.slides.length
    ? { stageWidth, stageHeight, slides: deck.slides.map((slide, index) => placeSlide(slide, index, bind)) }
    : buildSlideDeckSpec(bind(deck?.markdown), { stageWidth, stageHeight });
  return { ...model, ...lintSlideDeck(model) };
}

export const renderPresentationSlide = (model, index) => renderSlideDeckSvg(model, index);

export function exportPresentationPptx(deck, officeBook = null, evalResult = null) {
  return buildPresentationArtifactFromDeck({ deck: layoutPresentation(deck, officeBook, evalResult), title: deck?.title }).bytes;
}
