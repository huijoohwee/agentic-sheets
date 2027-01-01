/** The few XML helpers that reading and writing Office files share. */
export const escapeXml = val => String(val ?? '').replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '').replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;').replaceAll("'", '&apos;');
export const unescapeXml = text => String(text ?? '').replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replaceAll('&quot;', '"').replaceAll('&apos;', "'").replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&amp;', '&');
export const attr = (tag, name) => { const m = new RegExp(`(?:^|\\s)${name}="([^"]*)"`, 'i').exec(tag); return m ? unescapeXml(m[1]) : null; };
/** Every element with this local name, with or without a prefix: its opening tag and its content. */
export const elements = (xml, name) => [...xml.matchAll(new RegExp(`<((?:\\w+:)?${name})\\b([^>]*?)(?:/>|>([\\s\\S]*?)</\\1>)`, 'g'))].map(([, , open, body = '']) => ({ open: ' ' + open, body }));
export const textOf = xml => elements(xml, 't').map(item => unescapeXml(item.body)).join('');
