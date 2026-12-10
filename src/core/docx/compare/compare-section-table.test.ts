import { describe, expect, it } from 'vitest';
import type { DocumentModel } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, rejectAllRevisions } from '../revision-commands';
import { COMPARE_OPTIONS, docx, p, tbl, texts } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

/** An empty paragraph (or one of `text`) ending a landscape section. */
const sectionEnd = (text = '') =>
	`<w:p><w:pPr><w:sectPr><w:pgSz w:w="15840" w:h="12240"/></w:sectPr></w:pPr>${
		text ? `<w:r><w:t>${text}</w:t></w:r>` : ''
	}</w:p>`;

/** Each section as the text it ends on and its page width. */
const sections = (model: DocumentModel) =>
	(model.sections ?? []).map((section, index, all) => {
		if (index === all.length - 1) return ['final', section.pageWidthTwips];
		const at = model.blocks.findIndex((block) => block.id === section.endsAtBlockId);
		return [texts(model.blocks.slice(0, at + 1)).join('|'), section.pageWidthTwips];
	});

async function resolve(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const model =
		mode === 'accept' ? acceptAllRevisions(loaded.model) : rejectAllRevisions(loaded.model);
	return (await loadDocx(await loaded.save(model))).model;
}

// Each was checked against Word 16: accepting and rejecting the result there gives the revised
// and the original document, sections included.
const CASES: [name: string, original: string, revised: string][] = [
	[
		'a break after a table removed',
		p('one') + tbl(['a', 'b']) + sectionEnd() + p('two'),
		p('one') + tbl(['a', 'b']) + p('two'),
	],
	[
		'a break after a table added',
		p('one') + tbl(['a', 'b']) + p('two'),
		p('one') + tbl(['a', 'b']) + sectionEnd() + p('two'),
	],
	[
		'a section holding only a table deleted',
		p('one') + sectionEnd() + tbl(['a', 'b']) + sectionEnd() + p('two'),
		p('one') + sectionEnd() + p('two'),
	],
	[
		'a section holding only a table added',
		p('one') + sectionEnd() + p('two'),
		p('one') + sectionEnd() + tbl(['a', 'b']) + sectionEnd() + p('two'),
	],
	[
		'a table before a break deleted',
		p('one') + tbl(['a', 'b']) + sectionEnd() + p('two'),
		p('one') + sectionEnd() + p('two'),
	],
	[
		'a table moved across a break',
		p('one') + tbl(['a', 'b']) + sectionEnd('x') + p('two'),
		p('one') + sectionEnd('x') + tbl(['a', 'b']) + p('two'),
	],
	[
		'a changed table between two sections',
		tbl(['a', 'b']) + sectionEnd() + tbl(['c', 'd']) + p('two'),
		tbl(['a', 'b']) + sectionEnd() + tbl(['c', 'e']) + p('two'),
	],
];

describe('compareDocuments section breaks next to tables', () => {
	it.each(CASES)('%s', async (_name, before, after) => {
		const original = await docx(before);
		const revised = await docx(after);
		const result = await compareDocuments(original, revised, COMPARE_OPTIONS);
		expect(result.notCompared).toEqual([]);
		for (const [mode, expected] of [
			['accept', revised],
			['reject', original],
		] as const) {
			const resolved = await resolve(result.bytes, mode);
			const wanted = (await loadDocx(expected)).model;
			expect(texts(resolved.blocks)).toEqual(texts(wanted.blocks));
			expect(sections(resolved)).toEqual(sections(wanted));
		}
	});
});
