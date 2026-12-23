// @vitest-environment jsdom
import { describe, expect, it } from 'vitest';
import {
	createDocument,
	ensureListDefinition,
	type DocumentModel,
	type NumberingCatalog,
	type Paragraph,
} from 'ooxml-core/docx';
import { knownLists } from './known-lists';
import { modelToDoc } from './model-adapter';
import { withoutUnknownLists } from './word-paste';

const item = (numId: number): Paragraph => ({
	type: 'paragraph',
	id: `p${numId}`,
	runs: [{ text: `item ${numId}` }],
	numbering: { numId, level: 1 },
});
/** A document with a list 1, whose text also names the list 7 that it does not define. */
function documentWith(shared?: NumberingCatalog['shared']): DocumentModel {
	const { catalog } = ensureListDefinition(undefined, 'bullet');
	return {
		...createDocument(),
		numberingCatalog: { ...catalog, ...(shared && { shared }) },
		blocks: [item(1), item(7)],
	};
}

describe('the lists that text put into a document can name', () => {
	it('are its own, and the undefined ones that its text names', () => {
		const model = documentWith();
		const isKnown = knownLists(model, modelToDoc(model));
		expect([null, 0, 1, 7, 2, 1_500_000_001].map(isKnown)).toEqual([
			true,
			true,
			true,
			true,
			false,
			false,
		]);
	});

	it('are in a shared document only those that the opened file had', () => {
		// Somebody else wrote the 7.
		const model = documentWith(['9']);
		const isKnown = knownLists(model, modelToDoc(model));
		expect([1, 9, 7, 2].map(isKnown)).toEqual([true, true, false, false]);
	});

	it('are the ones a paste keeps, whatever their numbers', () => {
		const model = documentWith([]);
		const { content } = modelToDoc({ ...createDocument(), blocks: [1, 7, 2 ** 30].map(item) });
		const copied = modelToDoc(model).copy(content).slice(0, content.size);
		const pasted = withoutUnknownLists(copied, model, modelToDoc(model));
		const lists: unknown[] = [];
		pasted.content.forEach(({ attrs, textContent }) =>
			lists.push([textContent, attrs.numId, attrs.ilvl]),
		);
		expect(lists).toEqual([
			['item 1', 1, 1],
			['item 7', null, null],
			[`item ${2 ** 30}`, null, null],
		]);
	});
});
