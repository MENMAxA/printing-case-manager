'use strict';

const XLSX_LIMIT = 32 * 1024 * 1024;
const utf8 = new TextDecoder();

function xlsxEntries(buffer) {
  const view = new DataView(buffer);
  const bytes = new Uint8Array(buffer);
  const u16 = (offset) => view.getUint16(offset, true);
  const u32 = (offset) => view.getUint32(offset, true);
  const fail = () => { throw new Error('Excel ファイルの形式が不正です。標準の .xlsx 形式で保存し直してください。'); };
  let end = bytes.length - 22;
  const lowerBound = Math.max(0, end - 65535);
  // The ZIP comment can contain the signature itself, so check its length too.
  while (end >= lowerBound && (u32(end) !== 0x06054b50 || end + 22 + u16(end + 20) !== bytes.length)) end--;
  if (end < lowerBound || u16(end + 4) !== 0 || u16(end + 6) !== 0 || u16(end + 8) !== u16(end + 10)) fail();
  let offset = u32(end + 16);
  const entries = new Map();
  for (let index = 0; index < u16(end + 10); index++) {
    if (offset + 46 > end || u32(offset) !== 0x02014b50) fail();
    const flags = u16(offset + 8);
    const method = u16(offset + 10);
    const compressedSize = u32(offset + 20);
    const size = u32(offset + 24);
    const nameSize = u16(offset + 28);
    const nameStart = offset + 46;
    const local = u32(offset + 42);
    offset = nameStart + nameSize + u16(offset + 30) + u16(offset + 32);
    if (offset > end || local + 30 > end || u32(local) !== 0x04034b50) fail();
    const start = local + 30 + u16(local + 26) + u16(local + 28);
    if (start + compressedSize > end) fail();
    const name = utf8.decode(bytes.subarray(nameStart, nameStart + nameSize));
    if (entries.has(name)) fail();
    entries.set(name, { flags, method, size, bytes: bytes.subarray(start, start + compressedSize) });
  }
  return entries;
}

async function xlsxXml(entries, path) {
  const entry = entries.get(path);
  if (!entry || entry.flags & 1 || ![0, 8].includes(entry.method)) {
    throw new Error('Excel の読み取りに必要なデータがないか、ファイルが暗号化されています。');
  }
  if (entry.size > XLSX_LIMIT) throw new Error('Excel の読み込み上限を超えています。台帳を分けて取り込んでください。');
  let bytes = entry.bytes;
  if (entry.method === 8) {
    const reader = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
    bytes = new Uint8Array(entry.size);
    let offset = 0;
    try {
      for (;;) {
        const { value, done } = await reader.read();
        if (done) break;
        if (offset + value.length > bytes.length) throw new Error('Excel データのサイズが不正です。');
        bytes.set(value, offset);
        offset += value.length;
      }
      if (offset !== bytes.length) throw new Error('Excel データのサイズが不正です。');
    } finally {
      await reader.cancel();
    }
  }
  if (bytes.length !== entry.size) throw new Error('Excel データのサイズが不正です。');
  const document = new DOMParser().parseFromString(utf8.decode(bytes), 'application/xml');
  if (document.doctype || document.querySelector('parsererror')) throw new Error('Excel 内の XML を読み込めません。');
  return document;
}

const xmlNodes = (parent, name) => Array.from(parent?.getElementsByTagNameNS('*', name) ?? []);
const xmlFirst = (parent, name) => xmlNodes(parent, name)[0];

function xlsxPart(base, target) {
  return new URL(target, 'https://xlsx.invalid/' + base).pathname.slice(1);
}

function xlsxText(node) {
  return xmlNodes(node, 't').filter((text) => text.parentElement.localName !== 'rPh').map((text) => text.textContent).join('');
}

function xlsxCell(cell, strings, formats, styleIds, date1904) {
  const type = cell.getAttribute('t');
  const raw = xmlFirst(cell, 'v')?.textContent ?? '';
  if (type === 's') {
    if (!/^\d+$/.test(raw) || strings[Number(raw)] === undefined) throw new Error('Excel の文字列データが不正です。');
    return strings[Number(raw)];
  }
  if (type === 'inlineStr') return xlsxText(cell);
  if (type === 'e' || !raw && xmlFirst(cell, 'f')) return { error: true };
  if (type === 'b') return raw === '1' ? 'TRUE' : raw === '0' ? 'FALSE' : { error: true };
  if (type === 'd') return raw.replace(/T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?$/, '');
  if (type && type !== 'n') return raw;
  if (raw === '') return '';
  const value = Number(raw);
  if (!Number.isFinite(value)) return { error: true };
  const format = formats.get(styleIds[Number(cell.getAttribute('s') ?? 0)]);
  const mask = format?.split(';')[0];
  const display = /^0+$/.test(mask ?? '') && value >= 0 && Number.isSafeInteger(value)
    ? String(value).padStart(mask.length, '0') : String(value);
  return { value, display, date1904 };
}

async function readOrderWorkbook(file) {
  if (file.size > XLSX_LIMIT) throw new Error('Excel は 32 MB まで取り込めます。');
  if (typeof DecompressionStream !== 'function') throw new Error('最新版の Microsoft Edge または Google Chrome で開いてください。');
  const entries = xlsxEntries(await file.arrayBuffer());
  const root = await xlsxXml(entries, '_rels/.rels');
  const office = xmlNodes(root, 'Relationship').find((item) => item.getAttribute('Type')?.endsWith('/officeDocument'));
  if (!office || office.getAttribute('TargetMode') === 'External') throw new Error('Excel ブックが見つかりません。');
  const bookPath = xlsxPart('', office.getAttribute('Target'));
  const slash = bookPath.lastIndexOf('/') + 1;
  const [book, relationships] = await Promise.all([
    xlsxXml(entries, bookPath),
    xlsxXml(entries, bookPath.slice(0, slash) + '_rels/' + bookPath.slice(slash) + '.rels'),
  ]);
  const sheet = xmlNodes(book, 'sheet').find((item) => item.getAttribute('name') === '受注台帳');
  if (!sheet) throw new Error('「受注台帳」シートが見つかりません。シート名を確認してください。');
  const sheetId = Array.from(sheet.attributes).find((attribute) => attribute.localName === 'id')?.value;
  const parts = xmlNodes(relationships, 'Relationship').filter((item) => item.getAttribute('TargetMode') !== 'External');
  const sheetPart = parts.find((item) => item.getAttribute('Id') === sheetId);
  if (!sheetPart || !sheetPart.getAttribute('Type')?.endsWith('/worksheet')) throw new Error('受注台帳のシートを読み込めません。');
  const relatedXml = (type) => {
    const part = parts.find((item) => item.getAttribute('Type')?.endsWith('/' + type));
    return part ? xlsxXml(entries, xlsxPart(bookPath, part.getAttribute('Target'))) : null;
  };
  const [worksheet, shared, styles] = await Promise.all([
    xlsxXml(entries, xlsxPart(bookPath, sheetPart.getAttribute('Target'))),
    relatedXml('sharedStrings'),
    relatedXml('styles'),
  ]);
  const strings = xmlNodes(shared, 'si').map(xlsxText);
  const formatById = new Map(xmlNodes(styles, 'numFmt').map((node) => [node.getAttribute('numFmtId'), node.getAttribute('formatCode')]));
  const styleIds = xmlNodes(xmlFirst(styles, 'cellXfs'), 'xf').map((node) => node.getAttribute('numFmtId'));
  const date1904 = ['1', 'true'].includes(xmlFirst(book, 'workbookPr')?.getAttribute('date1904'));
  let rowNumber = 0;
  return xmlNodes(xmlFirst(worksheet, 'sheetData'), 'row').map((row) => {
    rowNumber = Number(row.getAttribute('r') ?? rowNumber + 1);
    const cells = [];
    let nextColumn = 0;
    for (const cell of xmlNodes(row, 'c')) {
      const reference = cell.getAttribute('r');
      const letters = reference?.match(/^([A-Z]{1,3})\d+$/)?.[1];
      const column = letters
        ? Array.from(letters).reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0) - 1
        : nextColumn;
      nextColumn = column + 1;
      if (column < 16384) cells[column] = xlsxCell(cell, strings, formatById, styleIds, date1904);
    }
    return { number: rowNumber, cells };
  });
}
