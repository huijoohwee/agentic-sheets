// A literal table reader for interchange. Workbook interpretation belongs to the caller.
export function csvRows(text, {strict=true, separator=','}={}) {
  if (typeof text !== 'string') throw TypeError('CSV text required');
  if (strict && (new TextEncoder().encode(text).length >= 500000 || text.includes('\0'))) throw Error('Invalid CSV size or data');
  const rows = [];
  let row = [], field = '', quoted = false, closed = false;
  function endCell() {
    if (strict && row.length >= 128) throw Error('Too many CSV columns');
    row.push(field);
    field = ''; closed = false;
  }
  function endRow() {
    endCell();
    if (strict && rows.length && rows[0].length !== row.length) throw Error('Ragged CSV row ' + (rows.length+1));
    rows.push(row);
    row = [];
  }
  for (let i = text.startsWith('\uFEFF') ? 1 : 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch !== '"') field += ch;
      else if (text[i+1] === '"') { field += '"'; i++; }
      else { quoted = false; closed = true; }
    } else if (ch === separator) endCell();
    else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i+1] === '\n') i++;
      endRow();
    } else if (strict && closed) throw Error('Unexpected characters after quoted CSV field');
    else if (ch === '"') {
      if (strict && field) throw Error('Unexpected CSV quote');
      quoted = true;
    } else field += ch;
  }
  if (strict && quoted) throw Error('Unclosed CSV field');
  if (field || row.length || closed) endRow();
  return rows;
}

export function literalRecords(text) {
  const [header, ...rows] = csvRows(text);
  if (!header?.length || header.some(k => !/^[a-zA-Z][a-zA-Z0-9_]*$/.test(k)) ||
      new Set(header).size !== header.length) throw Error('Invalid or duplicate CSV column');
  return rows.map(row => Object.fromEntries(header.map((k,i) => [k,row[i]])));
}
