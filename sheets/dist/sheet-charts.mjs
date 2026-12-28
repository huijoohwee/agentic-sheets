import { attachViewHost } from './record-views.mjs';

const KINDS = [['column', 'Column'], ['line', 'Line'], ['area', 'Area']];
const TONES = [['blue', 'Blue'], ['green', 'Green'], ['amber', 'Amber'], ['rose', 'Rose'], ['slate', 'Slate']];
const make = (tag, className, text) => { const node = document.createElement(tag); if (className) node.className = className; if (text !== undefined) node.textContent = text; return node; };

/** Show a worksheet's charts with the Base chart renderer. The workbook owns the settings, and the cells own the numbers. */
export function createSheetCharts(host, { onChange, onDelete, onSelectSource, onError }) {
  const cards = new Map();

  function choice(label, options, key) {
    const select = make('select', 'agentic-form-control'); select.setAttribute('aria-label', label);
    const fill = (pairs, value) => { select.replaceChildren(...pairs.map(([id, text]) => { const option = make('option', '', text); option.value = id; return option; })); select.value = String(value); };
    fill(options, options[0]?.[0] ?? '');
    return { select, fill, listen: card => select.addEventListener('change', () => onChange({ ...card.chart, [key]: key === 'series' ? Number(select.value) : select.value })) };
  }
  function createCard() {
    const element = make('li', 'agentic-collection-item agentic-dashboard-card'); element.dataset.layout = 'grid';
    const title = make('strong'), controls = make('div', 'agentic-dashboard-actions'), plot = make('div'), empty = make('p', 'agentic-dashboard-observation');
    const kind = choice('Chart type', KINDS, 'kind'), series = choice('Charted column', [], 'series'), tone = choice('Chart color', TONES, 'tone');
    const source = make('button', 'agentic-form-control'), remove = make('button', 'agentic-form-control', 'Remove chart');
    source.type = remove.type = 'button'; plot.setAttribute('role', 'group');
    const card = { element, title, plot, empty, kind, series, tone, source, chart: null, state: null, view: null, surface: null, removed: false };
    for (const control of [kind, series, tone]) { control.listen(card); controls.append(control.select); }
    source.addEventListener('click', () => onSelectSource(card.chart.range)); remove.addEventListener('click', () => onDelete(card.chart.id));
    controls.append(source, remove); element.append(title, plot, empty, controls);
    return card;
  }
  async function draw(card) {
    if (!card.state) { card.view?.destroy(); card.view = null; return; }
    if (card.view) { card.view.update(card.state); return; }
    card.loading ??= (async () => {
      const { mountDashboardChart } = await import('./browser-data-view.js');
      card.surface ??= attachViewHost(card.plot); await card.surface.ready;
      if (!card.removed && card.state) card.view = mountDashboardChart(card.surface.content, card.state);
    })().finally(() => { card.loading = null; });
    await card.loading;
  }
  function drop(id, card) { card.removed = true; card.view?.destroy(); card.surface?.destroy(); card.element.remove(); cards.delete(id); }

  return { update(charts) {
    host.hidden = !charts.length;
    const wanted = new Set(charts.map(({ key }) => key));
    for (const [id, card] of cards) if (!wanted.has(id)) drop(id, card);
    for (const { key, chart, names, points } of charts) {
      const card = cards.get(key) ?? createCard(); cards.set(key, card);
      const index = Math.min(chart.series, Math.max(0, names.length - 1)), name = chart.title || names[index] || chart.range;
      card.chart = chart; card.title.textContent = name; card.plot.setAttribute('aria-label', `${name}, ${chart.kind} chart of ${chart.range}`);
      card.kind.select.value = chart.kind; card.tone.select.value = chart.tone;
      card.series.fill(names.map((text, at) => [String(at), text]), index); card.series.select.hidden = names.length < 2;
      card.source.textContent = `Select ${chart.range}`;
      card.empty.hidden = points.length > 0; card.empty.textContent = `${chart.range} has no numbers to chart.`; card.plot.hidden = !points.length;
      card.state = points.length ? { type: chart.kind, tone: chart.tone, gridEnabled: true, series: points } : null;
      if (!card.element.isConnected) host.append(card.element);
      draw(card).catch(onError);
    }
  } };
}
