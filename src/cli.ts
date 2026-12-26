#!/usr/bin/env node
import { parseArgs } from 'node:util';
import { readDocx } from './index.js';

const HELP = `Usage: docxtext <file.docx...> [options]

Prints the text of Word files.

  -a, --all    Also print headers, footers, notes and comments
  -j, --json   Print all parts as JSON, one line per file
  -h, --help   Show this help`;

function fail(message: string): never {
  console.error(message);
  process.exit(2);
}

function readArguments() {
  try {
    return parseArgs({
      allowPositionals: true,
      options: {
        all: { type: 'boolean', short: 'a' },
        json: { type: 'boolean', short: 'j' },
        help: { type: 'boolean', short: 'h' },
      },
    });
  } catch (error) {
    return fail(`docxtext: ${(error as Error).message}`);
  }
}

const { values, positionals } = readArguments();
if (values.help) console.log(HELP);
else if (positionals.length === 0) fail(HELP);
else {
  for (const file of positionals) {
    try {
      const content = await readDocx(file);
      if (values.json) console.log(JSON.stringify({ file, ...content }));
      else if (!values.all) console.log(content.body);
      else {
        const { body, headers, footers, footnotes, endnotes, comments } = content;
        console.log([headers, body, footnotes, endnotes, comments, footers].filter(Boolean).join('\n\n'));
      }
    } catch (error) {
      console.error(`${file}: ${(error as Error).message.replace('docxtext: ', '')}`);
      process.exitCode = 1;
    }
  }
}
