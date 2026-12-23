import { describe, expect, it } from 'vitest';
import { createDocument, ensureListDefinition } from '../index';
import type { DocumentModel, Paragraph } from '../model';
import type { NumberingCatalog } from '../numbering-model';
import { WORD_NS } from '../xml';
import { withKnownLists, withRoomNumbers, withSavedNumbers } from './numbers';

const LEVELS = { 0: { level: 0, start: 1, numFmt: 'decimal' as const, lvlText: '%1.' } };
const EARLY = '1500000001';
const LATE = '1500000002';
/** The file has list 3 and definition 5; the lists of the room come in the order of `ids`. */
function catalogWith(...ids: string[]): NumberingCatalog {
	const catalog: NumberingCatalog = {
		abstractNums: { 5: { id: '5', levels: LEVELS } },
		nums: { 3: { id: '3', abstractNumId: '5' } },
		warnings: [],
	};
	ids.forEach((id, index) => {
		const abstractNumId = String(6 + index);
		catalog.abstractNums[abstractNumId] = {
			id: abstractNumId,
			levels: { 0: { ...LEVELS[0], lvlText: `${id}.` } },
		};
		catalog.nums[id] = { id, abstractNumId };
	});
	return { ...catalog, shared: [] };
}
/** The same as a file has it. */
function fileWith(...ids: string[]): { numberingCatalog: NumberingCatalog } {
	const { shared: _shared, ...numberingCatalog } = catalogWith(...ids);
	return { numberingCatalog };
}
const file = fileWith();
const item = (numId: string | number, fields: Partial<Paragraph> = {}): Paragraph => ({
	type: 'paragraph',
	id: `p${numId}`,
	runs: [],
	numbering: { numId: Number(numId), level: 0 },
	...fields,
});
const document = (catalog: NumberingCatalog, ...blocks: Paragraph[]): DocumentModel => ({
	...createDocument(),
	numberingCatalog: catalog,
	blocks,
});
const listOf = (block: unknown) => (block as Paragraph).numbering?.numId;
const kept = (numId: string | number) =>
	`<w:pPr xmlns:w="${WORD_NS}"><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr>`;

describe('the numbers of a saved model', () => {
	it('are small, the same for everybody and in the order of the ids', () => {
		const [ada, bob] = [
			withSavedNumbers(document(catalogWith(LATE, EARLY), item(LATE), item(EARLY), item(3)), file),
			withSavedNumbers(document(catalogWith(EARLY, LATE), item(LATE), item(EARLY), item(3)), file),
		];
		expect(ada.blocks.map(listOf)).toEqual([5, 4, 3]);
		expect([ada.blocks, ada.numberingCatalog]).toEqual([bob.blocks, bob.numberingCatalog]);
		expect(ada.numberingCatalog).not.toHaveProperty('shared');
		expect(ada.numberingCatalog!.nums['3']).toEqual(file.numberingCatalog.nums['3']);
		expect(ada.numberingCatalog!.nums['4']).toEqual({
			id: '4',
			abstractNumId: '6',
			roomId: EARLY,
		});
		expect(ada.numberingCatalog!.abstractNums['6']).toEqual({
			id: '6',
			levels: { 0: { ...LEVELS[0], lvlText: `${EARLY}.` } },
		});
	});

	it('are in every story, in styles, and in what is kept of an earlier format', () => {
		const model: DocumentModel = {
			...document(
				catalogWith(EARLY),
				item(3, {
					formatRevision: {
						kind: 'paragraphChange',
						author: 'Ada',
						id: '1',
						previousParagraphPropertiesXml: kept(EARLY),
					} as NonNullable<Paragraph['formatRevision']>,
				}),
			),
			footnotes: [{ id: '1', blocks: [item(EARLY, { id: 'note' })] }],
			paragraphStyles: {
				docDefaults: {},
				styles: {
					A: { id: 'A', name: 'A', formatting: {}, numbering: { numId: Number(EARLY), level: 0 } },
				},
				warnings: [],
			},
		};
		const saved = withSavedNumbers(model, file);
		expect(JSON.stringify({ ...saved, numberingCatalog: undefined })).not.toContain(EARLY);
		expect((saved.blocks[0] as Paragraph).formatRevision!.previousParagraphPropertiesXml).toBe(
			kept(4),
		);
		expect(listOf(saved.footnotes![0]!.blocks[0])).toBe(4);
		expect(saved.paragraphStyles!.styles.A!.numbering!.numId).toBe(4);
	});

	it('leave out a list that nobody defined, and touch no other text', () => {
		const text = `<w:numId w:val="${EARLY}"/>`;
		const runs = [{ text }] as Paragraph['runs'];
		const model = document(
			catalogWith(),
			item(LATE, { runs, formatRevision: { previousParagraphPropertiesXml: kept(LATE) } as never }),
		);
		const [saved] = withSavedNumbers(model, file).blocks as Paragraph[];
		expect(saved!.numbering).toEqual({ numId: 0, level: 0 });
		expect(saved!.formatRevision!.previousParagraphPropertiesXml).toBe(kept(0));
		expect(saved!.runs).toBe(runs);
	});

	it('leave out a small number that nobody defined, which could become that of a list', () => {
		const text = { formatRevision: { previousParagraphPropertiesXml: kept(4) } as never };
		const model = document(catalogWith(EARLY), item(4, text), item(EARLY), item(3), item(0));
		const saved = withSavedNumbers(model, file);
		expect(saved.blocks.map(listOf)).toEqual([0, 4, 3, 0]);
		expect((saved.blocks[0] as Paragraph).formatRevision!.previousParagraphPropertiesXml).toBe(
			kept(0),
		);
		// Also while the room has no list.
		const { numberingCatalog: _none, ...plain } = model;
		expect(withSavedNumbers(plain, undefined).blocks.map(listOf)).toEqual([0, 0, 0, 0]);
	});

	it('are not one that the file names without a definition, which stays there', () => {
		const opened = document(file.numberingCatalog, item(3), item(4), item(6));
		const model = document(catalogWith(EARLY, LATE), ...(opened.blocks as Paragraph[]));
		model.blocks.push(item(LATE), item(EARLY), item(5));
		const saved = withSavedNumbers(model, opened);
		expect(saved.blocks.map(listOf)).toEqual([3, 4, 6, 8, 7, 0]);
		expect(Object.keys(saved.numberingCatalog!.nums)).toEqual(['3', '7', '8']);
		// Whoever deleted that text has the same numbers.
		const [, ...others] = model.blocks.slice(2);
		expect(withSavedNumbers({ ...model, blocks: others }, opened).blocks.map(listOf)).toEqual([
			8, 7, 0,
		]);
	});

	it('are given to a list that the file only names once the room defines it', () => {
		const opened = document(file.numberingCatalog, item(3), item(EARLY));
		const model = document(catalogWith(EARLY, LATE), item(3), item(EARLY), item(LATE));
		const saved = withSavedNumbers(model, opened);
		expect(saved.blocks.map(listOf)).toEqual([3, 4, 5]);
		expect(saved.numberingCatalog!.nums['4']!.roomId).toBe(EARLY);
		const back = withKnownLists(saved, model.numberingCatalog, opened);
		expect(back.blocks.map(listOf)).toEqual([3, Number(EARLY), Number(LATE)]);
	});

	it('leave the building blocks of the file and imported content alone, which have own lists', () => {
		const entry = { name: 'A', gallery: 'docParts', category: 'General' };
		const model: DocumentModel = {
			...document(catalogWith(EARLY), item(EARLY)),
			glossary: [
				{ ...entry, blocks: [item(1)], loaded: true },
				{ ...entry, name: 'B', blocks: [item(1), item(EARLY)] },
			],
			importedContent: [{ blocks: [item(1_000_000_000)] } as never],
		};
		const saved = withSavedNumbers(model, file);
		expect(saved.glossary![0]).toBe(model.glossary![0]);
		// Made here: its lists are those of the document.
		expect(saved.glossary![1]!.blocks.map(listOf)).toEqual([0, 4]);
		expect(saved.importedContent).toBe(model.importedContent);
	});

	it('leave the lists of a file alone, whatever their numbers', () => {
		const own = fileWith(EARLY);
		const model = document(own.numberingCatalog, item(EARLY));
		expect(withSavedNumbers(model, own)).toBe(model);
	});

	it('are worked out again only for what changed', () => {
		const model = document(catalogWith(EARLY), item(EARLY), item(3));
		const first = withSavedNumbers(model, file);
		const typed = { ...model, blocks: [model.blocks[0]!, item(3, { id: 'typed' })] };
		const second = withSavedNumbers(typed, file);
		expect(second.blocks[0]).toBe(first.blocks[0]);
		expect(second.numberingCatalog).toBe(first.numberingCatalog);
		expect(withSavedNumbers(model, file).blocks).toBe(first.blocks);
	});
});

it('gives the lists made before a document is shared ids of the room, but not those of the file', () => {
	const { catalog, numId } = ensureListDefinition(fileWith(EARLY).numberingCatalog, 'bullet');
	expect(numId).toBeGreaterThan(3);
	const own = { ...catalog, nums: { ...catalog.nums, 4: { ...catalog.nums[numId]!, id: '4' } } };
	const model = document(
		own,
		item(4, { formatRevision: { previousParagraphPropertiesXml: kept(4) } as never }),
		item(3),
		item(EARLY),
	);
	const shared = withRoomNumbers(model, fileWith(EARLY));
	const [list, ...others] = shared.blocks.map(listOf);
	expect(list).toBeGreaterThanOrEqual(2 ** 30);
	expect(others).toEqual([3, Number(EARLY)]);
	expect((shared.blocks[0] as Paragraph).formatRevision!.previousParagraphPropertiesXml).toBe(
		kept(list!),
	);
	const { nums } = shared.numberingCatalog!;
	expect(nums).not.toHaveProperty('4');
	// Counted on from the file's list, as a document that is not shared does: no id of a room either.
	expect(nums).not.toHaveProperty(String(numId));
	expect(nums[String(list)]).toEqual({ ...own.nums[4], id: String(list) });
	expect(withRoomNumbers(shared, fileWith(EARLY))).toBe(shared);
});

describe('a model that comes back from the host', () => {
	it('has the lists of the document again, with those the host made', () => {
		const model = document(catalogWith(EARLY, LATE), item(LATE), item(EARLY), item(3));
		const out: DocumentModel = JSON.parse(JSON.stringify(withSavedNumbers(model, file)));
		const own = ensureListDefinition(out.numberingCatalog, 'bullet');
		out.numberingCatalog = own.catalog;
		out.blocks.push(item(own.numId));
		const back = withKnownLists(out, model.numberingCatalog);
		expect(back.blocks.map(listOf)).toEqual([Number(LATE), Number(EARLY), 3, own.numId]);
		expect(Object.keys(back.numberingCatalog!.nums).sort()).toEqual(
			['3', String(own.numId), EARLY, LATE].sort(),
		);
		expect(back.numberingCatalog!.nums[LATE]).toEqual({ id: LATE, abstractNumId: '7' });
		expect(back.numberingCatalog!.shared).toEqual([]);
	});

	it('stays as it is in a document that has none of its lists', () => {
		const model = withSavedNumbers(document(catalogWith(EARLY), item(EARLY)), file);
		expect(withKnownLists(model, file.numberingCatalog)).toBe(model);
		expect(withKnownLists(model, undefined)).toBe(model);
	});
});
