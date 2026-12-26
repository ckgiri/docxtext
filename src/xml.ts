export interface XmlHandler {
  open(name: string, attributes: () => Record<string, string>): void;
  close(name: string): void;
  text(text: string): void;
}

const NAMED: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };

function decode(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(/&(?:#(\d{1,7})|#x([\da-f]{1,6})|(\w{1,8}));/gi, (all, decimal, hex, name: string) => {
    if (name) return NAMED[name] ?? all;
    const code = decimal ? Number(decimal) : parseInt(hex, 16);
    return code <= 0x10ffff ? String.fromCodePoint(code) : all;
  });
}

function parseAttributes(source: string): Record<string, string> {
  const attributes: Record<string, string> = {};
  for (const match of source.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) {
    attributes[match[1]!] = decode(match[2] ?? match[3]!);
  }
  return attributes;
}

/** Finds the ">" of a tag that starts at a position. Values in quotes can contain one too. */
function findTagEnd(xml: string, start: number): number {
  let position = start;
  for (;;) {
    const end = xml.indexOf('>', position);
    if (end < 0) return -1;
    let quote = '';
    for (let i = position; i < end; i++) {
      const character = xml[i]!;
      if (quote) {
        if (character === quote) quote = '';
      } else if (character === '"' || character === "'") quote = character;
    }
    if (!quote) return end;
    const close = xml.indexOf(quote, end);
    if (close < 0) return -1;
    position = close + 1;
  }
}

/**
 * Goes through an XML file. It knows no document types, so it never loads other files,
 * and entities that a document defines itself are not expanded.
 */
export function readXml(xml: string, handler: XmlHandler): void {
  let position = 0;
  const skipTo = (mark: string, from: number): number => {
    const found = xml.indexOf(mark, from);
    if (found < 0) throw new Error('docxtext: the file is damaged.');
    return found;
  };
  while (position < xml.length) {
    const start = xml.indexOf('<', position);
    if (start < 0) return;
    if (start > position) handler.text(decode(xml.slice(position, start)));
    if (xml.startsWith('<!--', start)) position = skipTo('-->', start + 4) + 3;
    else if (xml.startsWith('<![CDATA[', start)) {
      const end = skipTo(']]>', start);
      handler.text(xml.slice(start + 9, end));
      position = end + 3;
    } else if (xml.startsWith('<?', start)) position = skipTo('?>', start) + 2;
    else {
      const end = findTagEnd(xml, start + 1);
      if (end < 0) throw new Error('docxtext: the file is damaged.');
      position = end + 1;
      if (xml[start + 1] === '!') continue;
      if (xml[start + 1] === '/') {
        handler.close(xml.slice(start + 2, end).trimEnd());
        continue;
      }
      const empty = xml[end - 1] === '/';
      const source = xml.slice(start + 1, empty ? end - 1 : end);
      const space = source.search(/\s/);
      const name = space < 0 ? source : source.slice(0, space);
      handler.open(name, () => (space < 0 ? {} : parseAttributes(source.slice(space))));
      if (empty) handler.close(name);
    }
  }
}

export function decodeXml(bytes: Uint8Array): string {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
  return new TextDecoder().decode(bytes);
}
