export function summarizeSelectionRange(values) {
  const flat = [], push = x => Array.isArray(x) ? x.forEach(push) : (x && typeof x === 'object' && ('value' in x || 'error' in x)) ? (!x.error && flat.push(x.value)) : flat.push(x);
  push(values ?? []);
  let count = 0, numericCount = 0, sum = 0, min = Infinity, max = -Infinity;
  for (const v of flat) {
    if (v !== null && v !== undefined && v !== '') count++;
    if (typeof v === 'number' && Number.isFinite(v)) { numericCount++; sum += v; if (v < min) min = v; if (v > max) max = v; }
  }
  return { count, numericCount, sum, average: numericCount ? sum / numericCount : null, min: numericCount ? min : null, max: numericCount ? max : null };
}
