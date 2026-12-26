import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { docxText, readDocx } from 'docxtext';
import * as browser from '../dist/browser.js';
import { docx, files, paragraph as p, run, zip } from '../fixtures/docx.js';

const sample = fileURLToPath(new URL('../fixtures/sample.docx', import.meta.url));
const SAMPLE_BODY = 'Report\nFirst bold words\nOne\nr1c1\tr1c2\nr2c1\tr2c2';
const text = (body) => docxText(docx(body));

test('reads a file from another program, in every form', async () => {
  assert.deepEqual(await readDocx(sample), {
    body: SAMPLE_BODY,
    headers: 'Page header',
    footers: 'Page footer',
    footnotes: '',
    endnotes: '',
    comments: '',
  });
  const buffer = await readFile(sample);
  const arrayBuffer = new Uint8Array(buffer).buffer;
  const inside = new Uint8Array([9, 9, ...buffer, 9]).subarray(2, -1);
  for (const input of [
    new URL('../fixtures/sample.docx', import.meta.url),
    buffer,
    arrayBuffer,
    inside,
    new Blob([buffer]),
  ]) {
    assert.equal(await docxText(input), SAMPLE_BODY);
  }
  assert.equal(await browser.docxText(new Blob([buffer])), SAMPLE_BODY);
});

test('paragraphs, tabs, line breaks and special characters', async () => {
  assert.equal(await text(p('a', ' b ', 'c') + '<w:p/>' + p('d')), 'a b c\n\nd');
  assert.equal(await text(p('&lt;1 &amp; 2&gt; &quot;&apos; &#233;&#x1F600; &unknown;')), '<1 & 2> "\' é😀 &unknown;');
  assert.equal(
    await text(p('a', '<w:r><w:tab/><w:t>b</w:t><w:br/><w:t>c</w:t><w:cr/><w:t>d</w:t></w:r>')),
    'a\tb\nc\nd',
  );
  assert.equal(await text(p('<w:pPr><w:tabs><w:tab w:val="left" w:pos="1"/></w:tabs></w:pPr>', 'x')), 'x');
  assert.equal(
    await text(p('<w:r><w:t>co</w:t><w:noBreakHyphen/><w:t>op so</w:t><w:softHyphen/><w:t>ft</w:t></w:r>')),
    'co-op soft',
  );
  assert.equal(await text(p('<w:r><w:t><![CDATA[a < b]]></w:t></w:r><!-- <w:t>no</w:t> -->')), 'a < b');
});

test('symbol fonts', async () => {
  const symbol = (font, char) => `<w:r><w:sym w:font="${font}" w:char="${char}"/></w:r>`;
  const symbols = [
    symbol('Symbol', 'F061'),
    symbol('Symbol', 'F0B3'),
    symbol('Wingdings', 'F0FC'),
    symbol('Arial', '20AC'),
    symbol('Webdings', 'F061'),
  ];
  assert.equal(await text(p(...symbols)), 'α≥✓€�');
});

test('tables, also inside of tables', async () => {
  const cell = (...content) => `<w:tc>${content.join('')}</w:tc>`;
  const table = (...rows) => `<w:tbl>${rows.map((cells) => `<w:tr>${cells.join('')}</w:tr>`).join('')}</w:tbl>`;
  const inner = table([cell(p('x')), cell(p('y'))]);
  const body =
    p('before') + table([cell(p('a')), cell(p('b1') + p('b2'))], [cell('<w:p/>'), cell(inner + p('end'))]) + p('after');
  assert.equal(await text(body), 'before\na\tb1\nb2\n\tx\ty\nend\nafter');
});

test('tracked changes count as accepted', async () => {
  assert.equal(
    await text(
      p(
        'keep ',
        `<w:ins>${run('new')}</w:ins>`,
        '<w:del><w:r><w:delText>old</w:delText><w:tab/></w:r></w:del>',
        `<w:moveFrom>${run('moved')}</w:moveFrom>`,
      ) + p(`<w:moveTo>${run('moved')}</w:moveTo>`),
    ),
    'keep new\nmoved',
  );
  // Without its mark, a paragraph continues in the next one.
  assert.equal(
    await text(p('<w:pPr><w:rPr><w:del/></w:rPr></w:pPr>', 'one ') + p('two') + p('three')),
    'one two\nthree',
  );
  assert.equal(await text(p('<w:pPr><w:rPr><w:del/></w:rPr></w:pPr>', 'last')), 'last');
  const row = (properties, cell) => `<w:tr>${properties}<w:tc>${p(cell)}</w:tc></w:tr>`;
  assert.equal(await text(`<w:tbl>${row('<w:trPr><w:del/></w:trPr>', 'gone')}${row('', 'here')}</w:tbl>`), 'here');
});

test('text boxes appear once, after their paragraph', async () => {
  const box = (content) => `<w:txbxContent>${content}</w:txbxContent>`;
  const shape = `<w:r><mc:AlternateContent><mc:Choice Requires="wps">${box(p('box') + p('line'))}</mc:Choice><mc:Fallback>${box(p('box') + p('line'))}</mc:Fallback></mc:AlternateContent></w:r>`;
  assert.equal(await text(p('start ', shape, 'end') + p('next')), 'start end\nbox\nline\nnext');
  assert.equal(await text(p(shape, shape)), '\nbox\nline\nbox\nline');
});

test('fields, links, form controls, formulas and reading help', async () => {
  assert.equal(
    await text(p('<w:r><w:instrText>PAGE</w:instrText></w:r>', '7', `<w:hyperlink>${run(' link')}</w:hyperlink>`)),
    '7 link',
  );
  assert.equal(await text(`<w:sdt><w:sdtContent>${p('control')}</w:sdtContent></w:sdt>`), 'control');
  assert.equal(await text(p('<m:oMath><m:r><m:t>x+1</m:t></m:r></m:oMath>', '<w:r><a:t>chart</a:t></w:r>')), 'x+1');
  assert.equal(
    await text(p(`<w:r><w:ruby><w:rt>${run('とう')}</w:rt><w:rubyBase>${run('東')}</w:rubyBase></w:ruby></w:r>`)),
    '東',
  );
});

test('headers, footers, notes and comments', async () => {
  const note = (id, content, type = '') => `<w:footnote w:id="${id}"${type}>${content}</w:footnote>`;
  const section =
    '<w:sectPr><w:headerReference r:id="header2"/><w:headerReference r:id="header1"/><w:headerReference r:id="header2"/><w:footerReference r:id="missing"/></w:sectPr>';
  const content = await readDocx(
    docx(p('body', '<w:r><w:footnoteReference w:id="1"/></w:r>') + section, {
      header1: p('one'),
      header2: p('two'),
      header3: p('not used'),
      footnotes: note(0, p('line'), ' w:type="separator"') + note(1, p(' first')) + note(2, p('second') + p('part')),
      comments: `<w:comment w:id="1" w:author="A">${p('remark')}</w:comment>`,
    }),
  );
  assert.deepEqual(content, {
    body: 'body',
    headers: 'two\none',
    footers: '',
    footnotes: 'first\nsecond\npart',
    endnotes: '',
    comments: 'remark',
  });
});

test('other prefixes, encodings and ZIP variants', async () => {
  const main = 'word/document.xml';
  const all = files(p('Grüße'));
  const other = all[main].replaceAll('w:', 'x:').replace('xmlns:w=', 'xmlns:x=');
  assert.equal(await docxText(zip({ ...all, [main]: other })), 'Grüße');
  const none = all[main].replaceAll('xmlns:w=', 'xmlns=').replaceAll('<w:', '<').replaceAll('</w:', '</');
  assert.equal(await docxText(zip({ ...all, [main]: none })), 'Grüße');
  const strict = all[main].replace(
    'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'http://purl.oclc.org/ooxml/wordprocessingml/main',
  );
  assert.equal(await docxText(zip({ ...all, [main]: strict })), 'Grüße');
  assert.equal(await docxText(zip({ ...all, [main]: Buffer.from(`\ufeff${all[main]}`, 'utf16le') })), 'Grüße');
  assert.equal(await docxText(zip(all, { method: 0, comment: 'made by a test' })), 'Grüße');
});

test('files that cannot be read', async () => {
  const doc = Buffer.from('d0cf11e0a1b11ae1', 'hex');
  await assert.rejects(docxText(doc), /old \.doc file/);
  await assert.rejects(
    docxText(Buffer.concat([doc, Buffer.from('EncryptedPackage', 'utf16le')])),
    /protected with a password/,
  );
  await assert.rejects(docxText(Buffer.from('hello')), /not a \.docx file/);
  await assert.rejects(docxText(Buffer.alloc(0)), /not a \.docx file/);
  await assert.rejects(docxText(zip({ 'a.txt': 'a' })), /not a \.docx file/);
  await assert.rejects(docxText(zip({ ...files(''), 'word/document.xml': '<worksheet/>' })), /not a \.docx file/);
  await assert.rejects(docxText(zip({ ...files(''), 'word/document.xml': '<w:document xmlns:w="' })), /damaged/);
  await assert.rejects(docxText('missing.docx'), { code: 'ENOENT' });
  await assert.rejects(docxText(5), TypeError);

  const buffer = await readFile(sample);
  for (let length = 4; length < buffer.length; length += 997) {
    await assert.rejects(docxText(buffer.subarray(0, length)), /damaged/);
  }
});

test('damaged bytes give an error or text, and never hang', async () => {
  const buffer = await readFile(sample);
  for (let i = 0; i < 400; i++) {
    const copy = Buffer.from(buffer);
    for (let j = 0; j < 5; j++) copy[(i * 7919 + j * 104729) % copy.length] = (i * 31 + j) % 256;
    await docxText(copy).catch((error) => assert.match(error.message, /^docxtext: /, error.stack));
  }
});

test('files made to use up memory or time', async () => {
  const bomb = docx(p('a'.repeat(5_000_000)));
  assert.ok(bomb.length < 20_000);
  await assert.rejects(docxText(bomb, { maxSize: 1_000_000 }), /larger than maxSize/);
  assert.equal((await docxText(bomb)).length, 5_000_000);
  await assert.rejects(docxText(bomb, { maxSize: 0 }), TypeError);

  const start = performance.now();
  await text('<w:tbl><w:tr><w:tc>'.repeat(20_000) + p('deep') + '</w:tc></w:tr></w:tbl>'.repeat(20_000));
  await text(p('x').repeat(50_000));
  await docxText(zip({ ...files(''), 'word/document.xml': `<w:document ${'a="'.repeat(200_000)}` })).catch(() => {});
  assert.ok(performance.now() - start < 10_000);
});

test('command line', () => {
  const cli = (...args) => {
    const { status, stdout, stderr } = spawnSync(process.execPath, ['dist/cli.js', ...args], { encoding: 'utf8' });
    return [status, stdout, stderr];
  };
  assert.deepEqual(cli(sample), [0, `${SAMPLE_BODY}\n`, '']);
  assert.deepEqual(cli(sample, '--all'), [0, `Page header\n\n${SAMPLE_BODY}\n\nPage footer\n`, '']);
  assert.equal(JSON.parse(cli(sample, '-j')[1]).footers, 'Page footer');
  const [status, stdout, stderr] = cli('package.json', sample);
  assert.deepEqual([status, stdout, stderr], [1, `${SAMPLE_BODY}\n`, 'package.json: this is not a .docx file.\n']);
  assert.equal(cli()[0], 2);
  assert.equal(cli('--nope')[0], 2);
  assert.match(cli('--help')[1], /Usage/);
});
