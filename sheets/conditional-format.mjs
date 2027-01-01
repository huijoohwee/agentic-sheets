import { parseA1Range } from './formula-parser.mjs';

/** Colour scales run from low to high. The middle colour is used for a three-colour scale. */
export const COLOR_SCALES = Object.freeze({ greenRed: ['F8696B', 'FFEB84', '63BE7B'], redGreen: ['63BE7B', 'FFEB84', 'F8696B'], white: ['FFFFFF', null, '5A8AC6'] });
/** Icon sets split the values into three equal parts. Each icon is a character, so it needs no image. */
export const ICON_SETS = Object.freeze({ arrows: ['▼', '►', '▲'], signs: ['✕', '!', '✓'], dots: ['○', '◐', '●'] });
export const CONDITION_KINDS = Object.freeze({ greaterThan: 'Greater than', lessThan: 'Less than', between: 'Between', equals: 'Equal to', containsText: 'Text contains', duplicate: 'Duplicate values', unique: 'Unique values', topN: 'Top items', bottomN: 'Bottom items', aboveAverage: 'Above average', belowAverage: 'Below average', dataBar: 'Data bars', colorScale: 'Color scale', iconSet: 'Icon set' });
const channels = hex => hex.match(/../g).map(pair => parseInt(pair, 16));
const mix = (a, b, share) => channels(a).map((value, i) => Math.round(value + (channels(b)[i] - value) * share).toString(16).padStart(2, '0')).join('').toUpperCase();
/** The colour at a place from 0 to 1 on a scale. */
export const scaleColor = (scale, share) => { const [low, middle, high] = COLOR_SCALES[scale] ?? COLOR_SCALES.greenRed; return middle ? share < 0.5 ? mix(low, middle, share * 2) : mix(middle, high, share * 2 - 1) : mix(low, high, share); };
const same = value => typeof value === 'string' ? value.toLowerCase() : value;

/** What each rule shows on each cell: a tone, a bar, a fill or an icon. Later rules win where two set the same thing. */
export function evaluateConditions(sheet, results) {
  const shown = new Map(), put = (address, look) => shown.set(address, { ...(shown.get(address) || {}), ...look });
  for (const rule of sheet.conditionalRules || []) {
    const r = parseA1Range(rule.range || 'A1', sheet); if (!r) continue;
    const kind = rule.kind || rule.type || rule.operator, tone = rule.tone || 'accent', cells = r.addresses.map(address => [address, results[address]?.value]).filter(([, value]) => value !== null && value !== undefined), numbers = cells.filter(([, value]) => typeof value === 'number'), list = numbers.map(([, value]) => value);
    const low = Math.min(...list), high = Math.max(...list), mean = list.reduce((sum, value) => sum + value, 0) / list.length, counts = new Map();
    if (kind === 'dataBar') { const min = Math.min(0, low), span = high - min || 1; for (const [address, value] of numbers) put(address, { tone, barRatio: Math.max(0, Math.min(1, (value - min) / span)) }); continue; }
    if (kind === 'colorScale') { for (const [address, value] of numbers) put(address, { fill: scaleColor(rule.scale, high === low ? 0.5 : (value - low) / (high - low)) }); continue; }
    if (kind === 'iconSet') { const icons = ICON_SETS[rule.icons] ?? ICON_SETS.arrows; for (const [address, value] of numbers) put(address, { icon: icons[high === low ? 1 : value >= low + (high - low) * 0.67 ? 2 : value >= low + (high - low) * 0.33 ? 1 : 0] }); continue; }
    if (kind === 'duplicate' || kind === 'unique') for (const [, value] of cells) counts.set(same(value), (counts.get(same(value)) ?? 0) + 1);
    const ranked = [...list].sort((a, b) => kind === 'bottomN' ? a - b : b - a), cut = ranked[Math.min(ranked.length - 1, Math.max(0, (rule.n || (kind === 'topN' ? 3 : 10)) - 1))];
    for (const [address, value] of cells) {
      const number = typeof value === 'number';
      const hit = kind === 'greaterThan' ? number && value > +rule.value : kind === 'lessThan' ? number && value < +rule.value : kind === 'between' ? number && value >= +rule.min && value <= +rule.max : kind === 'equals' ? String(value).toLowerCase() === String(rule.value).toLowerCase() : kind === 'containsText' ? String(value).toLowerCase().includes(String(rule.value || '').toLowerCase())
        : kind === 'duplicate' ? counts.get(same(value)) > 1 : kind === 'unique' ? counts.get(same(value)) === 1 : kind === 'topN' ? number && value >= cut : kind === 'bottomN' ? number && value <= cut : kind === 'aboveAverage' ? number && value > mean : kind === 'belowAverage' ? number && value < mean : false;
      if (hit) put(address, { tone });
    }
  }
  return shown;
}
