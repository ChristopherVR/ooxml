// Writes the Word source documents of the paragraph and list cleanliness fixtures (generic English
// text). `export-word.ps1 -Names <name>` (Word 16) exports them to PDF; the tests read the PDFs.
// Run from `src/core`: bun docx/pdf-import/__fixtures__/generate-paragraphs.mjs [name...]
import { writeFile } from 'node:fs/promises';
import JSZip from 'jszip';

const out = new URL('./source/', import.meta.url);
const only = process.argv.slice(2);
const pending = [];
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const SECT = (extra = '') => `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>${extra}</w:sectPr>`;
const escapeText = (t) => t.replace(/&/g, '&amp;').replace(/</g, '&lt;');
const run = (t, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${escapeText(t)}</w:t></w:r>`;
const para = (runs, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${Array.isArray(runs) ? runs.join('') : run(runs)}</w:p>`;
function write(name, body, { font = 'Calibri', size = 22, after = 0, numbering } = {}) {
  if (only.length && !only.includes(name)) return;
  const files = {
    '[Content_Types].xml': `${X}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>${numbering ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' : ''}</Types>`,
    '_rels/.rels': `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `${X}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${numbering ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' : ''}</Relationships>`,
    'word/styles.xml': `${X}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="${size}"/><w:lang w:val="en-US" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="${after}" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`,
    'word/document.xml': `${X}<w:document ${NS}><w:body>${body}</w:body></w:document>`,
    ...(numbering ? { 'word/numbering.xml': `${X}<w:numbering ${NS}>${numbering}</w:numbering>` } : {}),
  };
  const zip = new JSZip();
  for (const [path, xml] of Object.entries(files)) zip.file(path, xml, { date: new Date('2026-12-02T00:00:00Z') });
  pending.push(zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }).then((bytes) => writeFile(new URL(`${name}.docx`, out), bytes)));
}
const FILL =
  'Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor incididunt ut labore et dolore magna aliqua, ut enim ad minim veniam, quis nostrud exercitation ullamco laboris nisi ut aliquip ex ea commodo consequat.';

const JUST = '<w:jc w:val="both"/>';

// A justified paragraph with a long bold name: at least one of its lines is bold from end to end.
{
  const p = para([
    run('Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor, as named by '),
    run('Example Sample Name for Generic Testing Purposes and Placeholder Text Limited, item number 000 000 000 of the sample list, ', '<w:b/>'),
    run('and the rest of the paragraph after the bold words goes on with ut enim ad minim veniam, quis nostrud exercitation, then ends here at last.'),
  ], JUST);
  write('bold-line-in-paragraph', para('Heading', '<w:spacing w:after="120"/>') + p + para('Next paragraph after the bold one.', '<w:spacing w:before="120"/>') + SECT());
}
// Hanging paragraphs: a typed label, a tab, the text wrapping under the text (not under the label).
{
  const item = (label, text) => para([run(label), '<w:r><w:tab/></w:r>', run(text)], `<w:tabs><w:tab w:val="left" w:pos="1418"/></w:tabs><w:ind w:left="1418" w:hanging="1418"/>${JUST}<w:spacing w:after="120"/>`);
  // Full-width paragraphs between the items: the labels do not make a column of their own.
  const full = (text) => para(text, `${JUST}<w:spacing w:after="120"/>`);
  write('hanging-label-paragraph', full(FILL) + item('Item 1:', FILL + ' ' + FILL) + full('Duis aute irure dolor in reprehenderit in voluptate velit esse cillum dolore eu fugiat nulla pariatur, excepteur sint occaecat.') + item('Item 2:', FILL) + full(FILL) + SECT());
}
// Typed numbers and dashes followed by a space; the lines of each item wrap back under the number.
{
  const typed = (label) => para(`${label} ${FILL}`, `${JUST}<w:spacing w:after="120"/>`);
  const body = para('First list:', '<w:spacing w:after="120"/>') + typed('1.') + typed('2.') + typed('3.')
    + para('Second list:', '<w:spacing w:after="120"/>') + typed('-') + typed('-')
    + para('Third list:', '<w:spacing w:after="120"/>') + typed('1°') + para('A paragraph of explanation between the two items of the third list, which goes on.', `${JUST}<w:spacing w:after="120"/>`) + typed('2°');
  write('typed-labels-wrapping', body + SECT());
}
// Numbers and dashes typed in running text: some lines of the justified paragraph start with them.
{
  const words = [];
  for (let n = 1; n <= 9; n++) words.push(`see item ${n}° of the list, then step ${n}. of the series - and part (${n}) of the group,`);
  write('labels-in-running-text', para(`Lorem ipsum dolor ${words.join(' ')} all of which follow.`, JUST) + para('Next paragraph.', '<w:spacing w:before="120"/>') + SECT());
}

await Promise.all(pending);
