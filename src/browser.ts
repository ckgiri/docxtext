import { partText } from './text.js';
import { decodeXml, readXml } from './xml.js';
import { openZip, type Archive } from './zip.js';

/** The content of a Word file. */
export type DocxData = Uint8Array | ArrayBuffer | Blob;

export interface DocxOptions {
  /** Largest size of the unpacked text parts in bytes. It stops files that are made to fill the memory. Default: 100 MB. */
  maxSize?: number;
}

/** The text of each part. A part that the file does not have is an empty string. */
export interface DocxContent {
  body: string;
  headers: string;
  footers: string;
  footnotes: string;
  endnotes: string;
  comments: string;
}

async function toBytes(data: DocxData): Promise<Uint8Array<ArrayBuffer>> {
  if (data instanceof Blob) return new Uint8Array(await data.arrayBuffer());
  if (data instanceof Uint8Array) return data as Uint8Array<ArrayBuffer>;
  // ArrayBuffers of another window or test environment are no instances of the local class.
  if (Object.prototype.toString.call(data) === '[object ArrayBuffer]') return new Uint8Array(data);
  throw new TypeError('docxtext: the file must be a Uint8Array, an ArrayBuffer or a Blob.');
}

/** Old .doc files and files with a password share one container format. The names in it are UTF-16. */
function containerError(bytes: Uint8Array): Error {
  const names = new TextDecoder('latin1').decode(bytes).replaceAll('\0', '');
  if (names.includes('EncryptedPackage')) return new Error('docxtext: the file is protected with a password.');
  return new Error('docxtext: this is an old .doc file. Save it as .docx first.');
}

interface Relation {
  id: string;
  type: string;
  path: string;
}

/** Reads which other parts belong to a part. */
async function relations(zip: Archive, part: string): Promise<Relation[]> {
  const slash = part.lastIndexOf('/') + 1;
  const file = `${part.slice(0, slash)}_rels/${part.slice(slash)}.rels`;
  if (!zip.has(file)) return [];
  const list: Relation[] = [];
  readXml(decodeXml(await zip.read(file)), {
    open(name, attributes) {
      if (!/(?:^|:)Relationship$/.test(name)) return;
      const { Id = '', Type = '', Target = '', TargetMode } = attributes();
      if (TargetMode === 'External') return;
      // Targets are relative to the folder of the part, or start with "/".
      const path: string[] = [];
      for (const step of (Target.startsWith('/') ? Target : part.slice(0, slash) + Target).split('/')) {
        if (step === '..') path.pop();
        else if (step && step !== '.') path.push(step);
      }
      list.push({ id: Id, type: Type.slice(Type.lastIndexOf('/') + 1), path: path.join('/') });
    },
    close: () => undefined,
    text: () => undefined,
  });
  return list.filter(({ path }) => zip.has(path));
}

/** Gets the text of the body and of all other parts. */
export async function readDocx(data: DocxData, options: DocxOptions = {}): Promise<DocxContent> {
  const maxSize = options.maxSize ?? 100_000_000;
  if (typeof maxSize !== 'number' || !(maxSize > 0))
    throw new TypeError('docxtext: maxSize must be a positive number.');
  const bytes = await toBytes(data);
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) throw containerError(bytes);
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error('docxtext: this is not a .docx file.');

  const zip = openZip(bytes, maxSize);
  const main = (await relations(zip, '')).find(({ type }) => type === 'officeDocument');
  if (!main || !/\.xml$/i.test(main.path)) throw new Error('docxtext: this is not a .docx file.');
  const mainXml = decodeXml(await zip.read(main.path));
  if (!/<(?:[\w.-]+:)?document[\s>]/.test(mainXml.slice(0, 20_000)))
    throw new Error('docxtext: this is not a .docx file.');
  const body = partText(mainXml);
  const parts = await relations(zip, main.path);

  /** Reads parts one after another, each of them once. */
  const read = async (list: Relation[]): Promise<string> => {
    const texts: string[] = [];
    for (const path of new Set(list.map((part) => part.path))) {
      const { text } = partText(decodeXml(await zip.read(path)));
      if (text.trim()) texts.push(text);
    }
    return texts.join('\n');
  };
  const byId = (ids: string[]) => ids.flatMap((id) => parts.find((part) => part.id === id) ?? []);
  const byType = (name: string) => parts.filter(({ type }) => type === name);
  return {
    body: body.text,
    headers: await read(byId(body.headers)),
    footers: await read(byId(body.footers)),
    footnotes: await read(byType('footnotes')),
    endnotes: await read(byType('endnotes')),
    comments: await read(byType('comments')),
  };
}

/** Gets the text of the body. Paragraphs and table rows are lines, and a tab separates table cells. */
export async function docxText(data: DocxData, options?: DocxOptions): Promise<string> {
  return (await readDocx(data, options)).body;
}
