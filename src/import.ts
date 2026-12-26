import schema from './schema.json';
export type DataRow = { excelRow: number; values: Record<string, string> };
const text = (node: Element | undefined | null) => node?.textContent ?? '';
const elements = (node: Document | Element, tag: string) => Array.from(node.getElementsByTagNameNS('*', tag));
const parse = (xml: string) => {
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('Neispravan Excel dokument.');
  return doc;
};
// Read standard XLSX ZIP entries with native browser decompression; no server upload.
export async function unzip(buffer: ArrayBuffer) {
  const view = new DataView(buffer);
  let end = buffer.byteLength - 22;
  while (end >= Math.max(0, buffer.byteLength - 65557) && view.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0 || view.getUint32(end, true) !== 0x06054b50) throw new Error('Datoteka nije važeći .xlsx dokument.');
  const count = view.getUint16(end + 10, true);
  if (count > 2000) throw new Error('Excel dokument ima previše delova.');
  let offset = view.getUint32(end + 16, true), total = 0;
  const entries = new Map<string, string>();
  for (let i = 0; i < count; i++) {
    if (view.getUint32(offset, true) !== 0x02014b50) throw new Error('Oštećen Excel dokument.');
    const flags = view.getUint16(offset + 8, true), method = view.getUint16(offset + 10, true);
    const size = view.getUint32(offset + 20, true), expanded = view.getUint32(offset + 24, true);
    const nameLength = view.getUint16(offset + 28, true), extra = view.getUint16(offset + 30, true), comment = view.getUint16(offset + 32, true);
    const name = new TextDecoder().decode(buffer.slice(offset + 46, offset + 46 + nameLength));
    const local = view.getUint32(offset + 42, true);
    offset += 46 + nameLength + extra + comment;
    total += expanded;
    if (total > 30_000_000 || flags & 1) throw new Error('Dokument je prevelik ili zaštićen lozinkom.');
    if (!name.endsWith('.xml') && !name.endsWith('.rels')) continue;
    const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
    const bytes = buffer.slice(start, start + size);
    let content: ArrayBuffer;
    if (method === 0) content = bytes;
    else if (method === 8) {
      const reader = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
      const chunks: Uint8Array[] = []; let length = 0;
      while (true) {
        const { value, done } = await reader.read(); if (done) break;
        length += value.length;
        if (length > expanded || length > 30_000_000) { await reader.cancel(); throw new Error('Prevelik sadržaj dokumenta.'); }
        chunks.push(value);
      }
      const joined = new Uint8Array(length); let pos = 0;
      for (const chunk of chunks) { joined.set(chunk, pos); pos += chunk.length; }
      content = joined.buffer;
    } else throw new Error('Nepodržan način kompresije. Sačuvajte datoteku kao .xlsx.');
    entries.set(name, new TextDecoder().decode(content));
  }
  return entries;
}
export async function readWorkbook(file: File): Promise<DataRow[]> {
  if (!file.name.toLowerCase().endsWith('.xlsx')) throw new Error('Izaberite Excel datoteku (.xlsx).');
  if (file.size > 5_000_000) throw new Error('Najveća dozvoljena veličina je 5 MB.');
  const entries = await unzip(await file.arrayBuffer());
  const workbook = parse(entries.get('xl/workbook.xml') ?? '');
  const first = elements(workbook, 'sheet')[0];
  const id = first?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
  const rels = parse(entries.get('xl/_rels/workbook.xml.rels') ?? '');
  const target = elements(rels, 'Relationship').find(r => r.getAttribute('Id') === id)?.getAttribute('Target');
  const path = target?.startsWith('/') ? target.slice(1) : `xl/${target?.replace(/^\.\//, '')}`;
  const sheetXml = entries.get(path); if (!sheetXml) throw new Error('Prvi list nije pronađen.');
  const shared = entries.has('xl/sharedStrings.xml') ? elements(parse(entries.get('xl/sharedStrings.xml')!), 'si').map(si => elements(si, 't').map(text).join('')) : [];
  const rows = elements(parse(sheetXml), 'row');
  const values = (row: Element) => Object.fromEntries(elements(row, 'c').map(c => {
    const key = c.getAttribute('r')?.replace(/\d+$/, '') ?? '';
    const raw = text(elements(c, 'v')[0]);
    const value = c.getAttribute('t') === 's' ? shared[Number(raw)] ?? '' : c.getAttribute('t') === 'inlineStr' ? elements(c, 't').map(text).join('') : raw;
    return [key, value.trim()];
  }));
  const header = rows.find(r => r.getAttribute('r') === '1');
  const headings = header ? values(header) : {};
  const missing = schema.filter(c => headings[c.key]?.replace(/\s+/g, ' ') !== c.label.replace(/\s+/g, ' '));
  if (missing.length) throw new Error('Kolone ne odgovaraju šablonu. Koristite ponuđeni šablon i ne menjajte zaglavlja.');
  const data = rows.filter(r => Number(r.getAttribute('r')) > 1).map(r => { const cells = values(r); return { excelRow: Number(r.getAttribute('r')), values: Object.fromEntries(schema.map(c => [c.key, cells[c.key] ?? ''])) }; }).filter(r => schema.some(c => c.key !== 'A' && !['R', 'U', 'AI'].includes(c.key) && r.values[c.key]));
  if (data.length > 500) throw new Error('Prototip podržava najviše 500 popunjenih redova.');
  if (!data.length) throw new Error('Nema popunjenih redova. Unesite podatke ispod zaglavlja.');
  return data;
}
export function validate(key: string, raw: string) {
  const value = raw.trim();
  if (['B', 'C', 'D', 'I', 'J', 'K', 'L'].includes(key) && !value) return 'Obavezno polje';
  if (!value) return '';
  if (['L', 'AU'].includes(key) && !/^\d{13}$/.test(value)) return 'JMBG mora imati tačno 13 cifara';
  if (['I', 'AE'].includes(key) && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(value)) return 'Unesite ispravnu e-mail adresu';
  if (['C', 'AQ'].includes(key) && !/^\d{9}$/.test(value)) return 'PIB mora imati 9 cifara';
  if (['D', 'AR'].includes(key) && !/^\d{8}$/.test(value)) return 'Matični broj mora imati 8 cifara';
  if (key === 'V' && !/^\d+$/.test(value)) return 'Unesite ceo nenegativan broj';
  if (['P', 'S', 'AG'].includes(key) && (!/^\d+$/.test(value) || +value < 1 || +value > 31)) return 'Dan mora biti od 1 do 31';
  if (['Q', 'T', 'AH'].includes(key) && (!/^\d+$/.test(value) || +value < 1 || +value > 12)) return 'Mesec mora biti od 1 do 12';
  if (key === 'AJ' && (!/^\d+(?:[.,]\d+)?$/.test(value) || Number(value.replace(',', '.')) > 100)) return 'Procenat mora biti od 0 do 100';
  return '';
}
