# Contributing to docxtext

`npm install`, then `npm run check` for lint, formatting, types, tests and package checks.

- `src/zip.ts` unpacks files, `src/xml.ts` reads XML, and `src/text.ts` turns the XML of Word into text.
- `src/browser.ts` finds the parts of a document. `src/index.ts` adds file paths for Node.js.
- `fixtures/docx.js` builds small Word files for the tests. `fixtures/sample.docx` comes from python-docx.

A file that gives wrong text is a good bug report. Please remove private content from it first.

A release needs a new version in `package.json`, a section in `CHANGELOG.md`, and a tag such as `v1.0.1`. The release workflow publishes to npm.
