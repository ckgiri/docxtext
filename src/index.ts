import { readFile } from 'node:fs/promises';
import * as core from './browser.js';
import type { DocxContent, DocxData, DocxOptions } from './browser.js';

export type { DocxContent, DocxData, DocxOptions };

/** A path, or the content of a file. Browsers have no paths. */
export type DocxInput = string | URL | DocxData;

const load = async (input: DocxInput): Promise<DocxData> =>
  typeof input === 'string' || input instanceof URL ? readFile(input) : input;

/** Gets the text of the body and of all other parts. */
export async function readDocx(input: DocxInput, options?: DocxOptions): Promise<DocxContent> {
  return core.readDocx(await load(input), options);
}

/** Gets the text of the body. Paragraphs and table rows are lines, and a tab separates table cells. */
export async function docxText(input: DocxInput, options?: DocxOptions): Promise<string> {
  return core.docxText(await load(input), options);
}
