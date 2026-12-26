# docxtext

Gets the text out of Word files (`.docx`).

[![npm version](https://img.shields.io/npm/v/docxtext?color=cb3837&logo=npm)](https://www.npmjs.com/package/docxtext)
[![CI](https://github.com/ckgiri/docxtext/actions/workflows/ci.yml/badge.svg)](https://github.com/ckgiri/docxtext/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)

- It reads the body, tables, text boxes, headers, footers, footnotes, endnotes and comments.
- It works in Node.js, in browsers and on the command line.
- It has TypeScript types and zero dependencies, and needs Node.js 20.12 or newer.

```sh
npm install docxtext
```

## Use

```js
import { docxText } from 'docxtext';

const text = await docxText('report.docx');
```

Paragraphs and table rows are lines. A tab separates the cells of a row.

`docxText` takes a path, a `Uint8Array`, an `ArrayBuffer` or a `Blob`. In a browser, pass the file from an input field:

```js
input.addEventListener('change', async () => {
  console.log(await docxText(input.files[0]));
});
```

`readDocx` gives every part:

```js
import { readDocx } from 'docxtext';

const { body, headers, footers, footnotes, endnotes, comments } = await readDocx('report.docx');
```

A part that the file does not have is an empty string.

## Command line

```sh
npx docxtext report.docx > report.txt
npx docxtext report.docx --all
npx docxtext *.docx --json
```

`--all` adds headers, footers, notes and comments. `--json` prints one line for each file.

## Good to know

- Tracked changes count as accepted: new text is included, and deleted text is left out.
- Numbers and bullets of automatic lists are left out, because Word does not store them as text.
- Text with the format "hidden" is included.
- Old `.doc` files and files with a password give an error that says so.
- Unpacked text parts may have 100 MB in total. Change the limit with `docxText(file, { maxSize: 20_000_000 })`.

## Moving from word-extractor

| word-extractor                              | docxtext                         |
| ------------------------------------------- | -------------------------------- |
| `(await extractor.extract(file)).getBody()` | `await docxText(file)`           |
| `getHeaders({ includeFooters: false })`     | `(await readDocx(file)).headers` |
| `getFooters()`                              | `(await readDocx(file)).footers` |
| `getFootnotes()`, `getEndnotes()`           | `.footnotes`, `.endnotes`        |
| `getAnnotations()`                          | `.comments`                      |
| `getTextboxes()`                            | Part of `.body` and `.headers`   |

Stay with word-extractor if you need old `.doc` files.

docxtext is an ES module. CommonJS can `require()` it with Node.js 20.19, 22.12 or newer.

## License

[MIT](LICENSE)
