import { readXml } from './xml.js';

/** Short names for the namespaces. A file can choose other prefixes for them. */
const NAMESPACES: [RegExp, string][] = [
  [/\/wordprocessingml\/(?:2006\/)?main$/, 'w:'],
  [/\/officeDocument\/(?:2006\/)?math$/, 'm:'],
  [/\/markup-compatibility\/2006$/, 'mc:'],
];

const LATIN = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz';
const GREEK = 'ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖαβχδεφγηιϕκλμνοπθρστυϖωξψζ';
// prettier-ignore
const SYMBOL: Record<number, string> = {
  0xa3: '≤', 0xa5: '∞', 0xab: '↔', 0xac: '←', 0xad: '↑', 0xae: '→', 0xaf: '↓', 0xb0: '°', 0xb1: '±',
  0xb3: '≥', 0xb4: '×', 0xb7: '•', 0xb8: '÷', 0xb9: '≠', 0xbb: '≈', 0xd6: '√', 0xe5: '∑', 0xde: '⇒',
};
// prettier-ignore
const WINGDINGS: Record<number, string> = {
  0x6c: '●', 0x6e: '■', 0x6f: '□', 0x71: '❑', 0x76: '❖', 0x9f: '•', 0xa7: '▪', 0xa8: '◻', 0xd8: '➢',
  0xdf: '←', 0xe0: '→', 0xe8: '➔', 0xf0: '⇨', 0xfb: '✗', 0xfc: '✓', 0xfd: '☒', 0xfe: '☑',
};

/** Symbols are stored as a position in a font. Unknown ones become "�", so that a gap stays visible. */
function symbol(font: string, hex: string): string {
  const code = parseInt(hex, 16);
  if (Number.isNaN(code)) return '';
  if (code < 0xf000 || code > 0xf0ff) return code <= 0x10ffff ? String.fromCodePoint(code) : '';
  const position = code - 0xf000;
  if (/^wingdings$/i.test(font)) return WINGDINGS[position] ?? '\ufffd';
  if (!/^symbol$/i.test(font)) return '\ufffd';
  const letter = LATIN.indexOf(String.fromCharCode(position));
  if (letter >= 0) return [...GREEK][letter]!;
  return SYMBOL[position] ?? (position < 0x40 ? String.fromCharCode(position) : '\ufffd');
}

/** A place that holds paragraphs: the body, a table cell, a text box or a note. */
interface Block {
  lines: string[];
  /** The text of the open paragraph. */
  paragraph: string | undefined;
  /** Text boxes of the open paragraph. They follow after it. */
  boxes: string[];
  /** The start of the next paragraph, when the mark between two paragraphs is deleted. */
  carried: string;
  markDeleted: boolean;
}

interface Row {
  cells: string[];
  deleted: boolean;
}

export interface PartText {
  text: string;
  /** Relationship IDs of the headers and footers, in the order of the document. */
  headers: string[];
  footers: string[];
}

const newBlock = (): Block => ({ lines: [], paragraph: undefined, boxes: [], carried: '', markDeleted: false });
const NOTES = new Set(['w:footnote', 'w:endnote', 'w:comment']);
const BLOCKS = new Set(['w:tc', 'w:txbxContent', ...NOTES]);

/** Gets the text of one part of a Word file. */
export function partText(xml: string): PartText {
  const prefixes = new Map<string, string>();
  const names = new Map<string, string>();
  const path: string[] = [];
  const blocks: Block[] = [newBlock()];
  const rows: Row[] = [];
  /** For each open AlternateContent: true when one version was already read. */
  const alternatives: boolean[] = [];
  const headers: string[] = [];
  const footers: string[] = [];
  /** The depth of the element that is being skipped, or 0. */
  let skipFrom = 0;

  const readPrefixes = (attributes: Record<string, string>) => {
    for (const [name, value] of Object.entries(attributes)) {
      if (!name.startsWith('xmlns')) continue;
      const known = NAMESPACES.find(([pattern]) => pattern.test(value));
      prefixes.set(name === 'xmlns' ? '' : name.slice(6), known ? known[1] : `${name.slice(6)}?`);
      names.clear();
    }
  };
  const fullName = (raw: string): string => {
    let name = names.get(raw);
    if (name === undefined) {
      const colon = raw.indexOf(':');
      name = (prefixes.get(raw.slice(0, Math.max(0, colon))) ?? '?') + raw.slice(colon + 1);
      names.set(raw, name);
    }
    return name;
  };
  /** Reads an attribute with any prefix. */
  const attribute = (attributes: Record<string, string>, name: string): string =>
    Object.entries(attributes).find(([key]) => key.slice(key.indexOf(':') + 1) === name)?.[1] ?? '';
  const write = (text: string) => {
    const block = blocks[blocks.length - 1]!;
    if (block.paragraph !== undefined) block.paragraph += text;
  };

  const open = (name: string, parent: string, attributes: () => Record<string, string>): void => {
    const block = blocks[blocks.length - 1]!;
    const inRun = parent === 'w:r';
    if (BLOCKS.has(name)) {
      // Word stores the lines that separate notes from the text as notes too.
      if (NOTES.has(name) && /separator|continuation/i.test(attribute(attributes(), 'type'))) skipFrom = path.length;
      else blocks.push(newBlock());
      return;
    }
    switch (name) {
      case 'w:p':
        block.paragraph = block.carried;
        block.carried = '';
        block.markDeleted = false;
        break;
      case 'w:tr':
        rows.push({ cells: [], deleted: false });
        break;
      case 'w:tab':
      case 'w:ptab':
        // The same element also describes tab stops, outside of a run.
        if (inRun) write('\t');
        break;
      case 'w:br':
      case 'w:cr':
        if (inRun) write('\n');
        break;
      case 'w:noBreakHyphen':
        write('-');
        break;
      case 'w:sym': {
        const values = attributes();
        write(symbol(attribute(values, 'font'), attribute(values, 'char')));
        break;
      }
      case 'w:del':
      case 'w:moveFrom':
        // A deleted text, a deleted paragraph mark, or a deleted table row.
        if (parent === 'w:rPr') block.markDeleted = path[path.length - 3] === 'w:pPr';
        else if (parent === 'w:trPr') rows[rows.length - 1]!.deleted = true;
        else skipFrom = path.length;
        break;
      case 'w:rt':
        // Reading help above Chinese and Japanese characters.
        skipFrom = path.length;
        break;
      case 'mc:AlternateContent':
        alternatives.push(false);
        break;
      case 'mc:Choice':
      case 'mc:Fallback':
        // The versions hold the same content for different programs.
        if (alternatives[alternatives.length - 1]) skipFrom = path.length;
        else alternatives[alternatives.length - 1] = true;
        break;
      case 'w:headerReference':
        headers.push(attribute(attributes(), 'id'));
        break;
      case 'w:footerReference':
        footers.push(attribute(attributes(), 'id'));
        break;
    }
  };

  const close = (name: string): void => {
    if (BLOCKS.has(name) && blocks.length > 1) {
      const { lines, carried } = blocks.pop()!;
      if (carried) lines.push(carried);
      const text = lines.join('\n');
      const outer = blocks[blocks.length - 1]!;
      if (name === 'w:tc') rows[rows.length - 1]?.cells.push(text);
      else if (NOTES.has(name)) {
        if (text.trim()) outer.lines.push(text.trim());
      } else if (text.trim()) outer.boxes.push(text);
      return;
    }
    const block = blocks[blocks.length - 1]!;
    if (name === 'w:p' && block.paragraph !== undefined) {
      if (block.markDeleted) block.carried = block.paragraph;
      else block.lines.push(block.paragraph);
      block.lines.push(...block.boxes);
      block.boxes = [];
      block.paragraph = undefined;
    } else if (name === 'w:tr') {
      const row = rows.pop();
      if (row && !row.deleted) block.lines.push(row.cells.join('\t'));
    } else if (name === 'mc:AlternateContent') alternatives.pop();
  };

  readXml(xml, {
    open(raw, attributes) {
      if (path.length === 0 || prefixes.size === 0) readPrefixes(attributes());
      let name = fullName(raw);
      if (name.startsWith('?')) {
        // Some files declare a prefix on the element that uses it.
        readPrefixes(attributes());
        name = fullName(raw);
      }
      path.push(name);
      if (!skipFrom) open(name, path[path.length - 2] ?? '', attributes);
    },
    close() {
      const depth = path.length;
      const name = path.pop();
      if (name === undefined) return;
      if (!skipFrom) close(name);
      else if (depth === skipFrom) skipFrom = 0;
    },
    text(text) {
      const name = path[path.length - 1];
      if (!skipFrom && (name === 'w:t' || name === 'm:t')) write(text);
    },
  });
  const { lines, carried } = blocks[0]!;
  if (carried) lines.push(carried);
  return { text: lines.join('\n'), headers, footers };
}
