import { describe, expect, it } from 'vitest';
import { createDocument, ensureListDefinition } from '../index';
import type { DocumentModel, Paragraph } from '../model';
import { WORD_NS } from '../xml';
import { isRoomList, undefinedListsOf } from './file-lists';

const item = (numId: number, fields: Partial<Paragraph> = {}): Paragraph => ({
	type: 'paragraph',
	id: `p${numId}`,
	runs: [],
	numbering: { numId, level: 0 },
	...fields,
});

describe('the lists that a file names and does not define', () => {
	it('are found in every story, in styles and in what is kept of an earlier format', () => {
		const { catalog, numId } = ensureListDefinition(undefined, 'bullet');
		const kept = `<w:pPr xmlns:w="${WORD_NS}"><w:numPr><w:numId w:val="7"/></w:numPr></w:pPr>`;
		const file: DocumentModel = {
			...createDocument(),
			numberingCatalog: catalog,
			blocks: [
				item(numId),
				item(0),
				item(5),
				item(6, { formatRevision: { previousParagraphPropertiesXml: kept } as never }),
			],
			footnotes: [{ id: '1', blocks: [item(8)] }],
			paragraphStyles: {
				docDefaults: {},
				styles: { A: { id: 'A', name: 'A', formatting: {}, numbering: { numId: 9, level: 0 } } },
				warnings: [],
			},
		};
		expect([...undefinedListsOf(file)].sort()).toEqual(['5', '6', '7', '8', '9']);
		expect(undefinedListsOf(file)).toBe(undefinedListsOf(file));
		expect(undefinedListsOf(undefined).size).toBe(0);
	});

	it('are not those of its building blocks and of imported content, which have their own', () => {
		const entry = { name: 'A', gallery: 'docParts', category: 'General' };
		const file: DocumentModel = {
			...createDocument(),
			glossary: [{ ...entry, blocks: [item(5)], loaded: true }],
			importedContent: [{ blocks: [item(1_000_000_000)] } as never],
		};
		expect(undefinedListsOf(file).size).toBe(0);
	});
});

it.each([
	['1073741823', false],
	['1073741824', true],
	['2147483647', true],
	['2147483648', false],
	['01500000000', false],
	['__proto__', false],
])('takes %s for the id of a list of a room: %s', (id, expected) => {
	expect(isRoomList(undefined, id)).toBe(expected);
});

it('takes no id that the file defines or names for one of a list of a room', () => {
	const file: DocumentModel = {
		...createDocument(),
		numberingCatalog: {
			abstractNums: { 0: { id: '0', levels: {} } },
			nums: { 1500000001: { id: '1500000001', abstractNumId: '0' } },
			warnings: [],
		},
		blocks: [item(1_500_000_002)],
	};
	const ids = ['1500000001', '1500000002', '1500000003'];
	expect(ids.map((id) => isRoomList(file, id))).toEqual([false, false, true]);
	// What it only names is one when the room defines it.
	const nums = Object.fromEntries(ids.map((id) => [id, { id, abstractNumId: '0' }]));
	const catalog = { ...file.numberingCatalog!, nums };
	expect(ids.map((id) => isRoomList(file, id, catalog))).toEqual([false, true, true]);
});
