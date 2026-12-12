// Complex fields whose result spans blocks, written the way Word saves them: `begin`, the
// instruction and `separate` in one paragraph, the result in the blocks after it, `end` in a
// later paragraph. One field's result is a 2x2 table (a merge field filled with a table), the
// other's runs over three paragraphs, text before `begin` and after `end` included, with a field
// nested in its result (a TOC entry holds its page number that way).
import JSZip from 'jszip';
import { createDocument } from '../model';
import { saveDocx } from '../save';
import { WORD_NS } from '../xml';

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const paragraph = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`;
const cell = (value: string) => `<w:tc>${paragraph(text(value))}</w:tc>`;
const char = (type: 'begin' | 'separate' | 'end') =>
	`<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const begin = (instruction: string) =>
	`${char('begin')}<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>${char('separate')}`;

/** `before`, a field `MERGEFIELD Summary` whose result is the table A B / 1 2, `after`. */
export const TABLE_FIELD_BODY = [
	paragraph(text('before')),
	paragraph(begin('MERGEFIELD Summary')),
	`<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell('A')}${cell('B')}</w:tr><w:tr>${cell('1')}${cell('2')}</w:tr></w:tbl>`,
	paragraph(char('end')),
	paragraph(text('after')),
].join('');

/**
 * `before`, then `Lead ` and a field `TOC \o "1-1"` whose result is `One`, `Two` and `Three 4`
 * (4 from a nested `PAGE`) over three paragraphs, ` tail` after its `end`, then `after`.
 */
export const PARAGRAPHS_FIELD_BODY = [
	paragraph(text('before')),
	paragraph(text('Lead '), begin('TOC \\o "1-1"'), text('One')),
	paragraph(text('Two')),
	paragraph(text('Three '), begin('PAGE'), text('4'), char('end'), char('end'), text(' tail')),
	paragraph(text('after')),
].join('');

/**
 * `count` fields `QUOTE x` nested in each other's result, one paragraph each holding its `begin`,
 * `separate` and `text here`, then one paragraph with all their `end` markers.
 */
export const nestedSpanningFieldsBody = (count: number): string =>
	paragraph(begin('QUOTE x'), text('text here')).repeat(count) +
	paragraph(char('end').repeat(count));

/** A document whose body is `body`. */
export async function spanningFieldDocx(body: string): Promise<Uint8Array> {
	const zip = await JSZip.loadAsync(await saveDocx(createDocument()));
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}
