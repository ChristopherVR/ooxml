/**
 * One person's second change arrives before the first. Yjs then takes out what the second replaced,
 * and holds back what it put there. The smallest sequences of the random sessions
 * (collaboration-fuzz.test.ts) in which this pushed a change, a table or a chart out.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import {
	createRoomBaseline,
	LOCAL_SYNC_ORIGIN,
	reconcileSlidesInYDoc,
} from '../collaboration-reconcile';
import { observeYDocSlides, readSlidesFromYDoc } from '../collaboration-sync';
import { factories } from './collaboration-fuzz.test-support';
import { createCollaborationHistory } from './collaboration-history';

interface Page {
	warnings?: { code: string; elementId?: string }[];
	elements: [
		{ altText?: string },
		{ tableData: { rows: { cells: { text: string }[] }[] } },
		{ chartData: { categories: string[]; series: { values: number[] }[] } },
	];
}
type Edit = (page: Page) => void;

const deck = () =>
	[
		{
			id: 's',
			slideNumber: 1,
			elements: [
				{ id: 'a', type: 'shape' },
				{
					id: 't',
					type: 'table',
					tableData: {
						columnWidths: [0.5, 0.5],
						rows: ['h', 'r1', 'r2'].map((name) => ({ cells: [{ text: name }, { text: '' }] })),
					},
				},
				{
					id: 'c',
					type: 'chart',
					chartData: {
						categories: ['0', '1', '2'],
						series: [{ name: 'S', values: [0, 0, 0] }],
					},
				},
			],
		},
	] as unknown as PptxSlide[];

/** What a binding does with the room. */
function join(clientID: number, seed: Uint8Array) {
	const doc = new Y.Doc();
	doc.clientID = clientID;
	Y.applyUpdate(doc, seed, 'remote');
	const baseline = createRoomBaseline();
	let shown = readSlidesFromYDoc(doc);
	baseline.adopt(shown);
	const history = createCollaborationHistory(doc, Y.UndoManager, LOCAL_SYNC_ORIGIN, factories);
	observeYDocSlides(doc, (_events, transaction) => {
		if (transaction?.origin !== LOCAL_SYNC_ORIGIN) {
			shown = baseline.adopt(readSlidesFromYDoc(doc))(shown);
		}
	});
	const sent: Uint8Array[] = [];
	doc.on('update', (update: Uint8Array, origin: unknown) => {
		if (origin !== 'remote') {
			sent.push(update);
		}
	});
	return {
		doc,
		history,
		sent,
		shown: () => shown,
		editDeck(change: (pages: Page[]) => void) {
			shown = structuredClone(shown);
			change(shown as unknown as Page[]);
		},
		edit(change: Edit) {
			shown = structuredClone(shown);
			change((shown as unknown as Page[])[0]!);
		},
		publish() {
			baseline.publish(shown, () => reconcileSlidesInYDoc(shown, doc, factories));
		},
	};
}

/** Two people of one room, and what each reads once everything has arrived. */
function room(ids: readonly [number, number]) {
	const first = new Y.Doc();
	first.clientID = 1;
	reconcileSlidesInYDoc(deck(), first, factories);
	const seed = Y.encodeStateAsUpdate(first);
	const [author, other] = ids.map((id) => join(id, seed)) as [
		ReturnType<typeof join>,
		ReturnType<typeof join>,
	];
	const settle = () => {
		for (let round = 0; round < 3; round++) {
			for (const [to, from] of [
				[author, other],
				[other, author],
			] as const) {
				Y.applyUpdate(to.doc, Y.encodeStateAsUpdate(from.doc), 'remote');
				to.publish();
			}
		}
		const seen = [author, other].map(({ doc }) => readSlidesFromYDoc(doc) as unknown as Page[]);
		const [mine, theirs] = seen.map(([page]) => {
			const { warnings = [], ...slide } = page!;
			return { slide, notices: warnings };
		}) as [{ slide: Page; notices: object[] }, { slide: Page; notices: object[] }];
		expect(mine.slide).toStrictEqual(theirs.slide);
		return { slide: mine.slide, author: mine.notices, other: theirs.notices };
	};
	return { author, other, settle };
}

/** Which text or value of one moment Yjs keeps goes by the higher id. */
const ORDERS: [number, number][] = [
	[10, 11],
	[11, 10],
];
const setValue =
	(at: number, value: number): Edit =>
	({ elements }) => {
		elements[2].chartData.series[0]!.values[at] = value;
	};
const setCell: Edit = ({ elements }) => {
	elements[1].tableData.rows[1]!.cells[1]!.text = 'typed';
};
const addRow: Edit = ({ elements }) => {
	elements[1].tableData.rows.splice(1, 0, { cells: [{ text: 'new' }, { text: '' }] });
};
const addCategory: Edit = ({ elements }) => {
	elements[2].chartData.categories.splice(1, 0, 'new');
	elements[2].chartData.series[0]!.values.splice(1, 0, 0);
};

describe('a change that arrives before the one it follows', () => {
	// `expected` makes the same two edits in an order in which their places are still right.
	it.each<[string, Edit, Edit, Edit[]]>([
		['a cell and a new row (seed 275)', setCell, addRow, [setCell, addRow]],
		[
			'two values of a chart (seed 39)',
			setValue(0, 11),
			setValue(2, 23),
			[setValue(0, 11), setValue(2, 23)],
		],
		[
			'a new category and a value (seed 39)',
			addCategory,
			setValue(2, 23),
			[setValue(2, 23), addCategory],
		],
	])('keeps both changes: %s', (_name, change, unshared, expected) => {
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			author.edit(({ elements }) => (elements[0].altText = 'first'));
			author.publish();
			author.edit(change);
			author.publish();
			other.edit(unshared);
			Y.applyUpdate(other.doc, author.sent[1]!, 'remote');
			other.publish();
			const end = settle();
			const [page] = structuredClone(deck()) as unknown as Page[];
			expected.forEach((edit) => edit(page!));
			expect(end.slide.elements.slice(1)).toMatchObject(page!.elements.slice(1));
			expect([end.author, end.other]).toStrictEqual([[], []]);
		}
	});

	it('takes back only the unshared value when that is undone (seed 126)', () => {
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			author.edit(({ elements }) => (elements[0].altText = 'first'));
			author.publish();
			author.edit(setValue(2, 46));
			author.publish();
			other.edit(setValue(1, 43));
			Y.applyUpdate(other.doc, author.sent[1]!, 'remote');
			other.publish();
			other.history.undo();
			const end = settle();
			expect(end.slide.elements[2].chartData.series[0]!.values).toStrictEqual([0, 0, 46]);
			expect([end.author, end.other]).toStrictEqual([[], []]);
		}
	});

	it('shows the table from before, so that a copy of the slide has one (seed 74)', () => {
		const { author, other } = room([10, 11]);
		author.edit(({ elements }) => (elements[0].altText = 'first'));
		author.publish();
		author.edit(setCell);
		author.publish();
		Y.applyUpdate(other.doc, author.sent[1]!, 'remote');
		const [page] = other.shown() as unknown as Page[];
		expect(page!.elements[1].tableData.rows).toHaveLength(3);
		const [read] = readSlidesFromYDoc(other.doc) as unknown as Page[];
		expect(read!.elements[1].tableData.rows).toHaveLength(3);
	});

	it('shows a table that came after the change which replaces it (seed 20348)', () => {
		const { author, other, settle } = room([10, 11]);
		author.editDeck((pages) => pages.push({ ...structuredClone(pages[0]!), id: 'new' } as Page));
		author.publish();
		author.edit(({ elements }) => (elements[0].altText = 'first'));
		author.publish();
		author.editDeck((pages) => setCell(pages[1]!));
		author.publish();
		Y.applyUpdate(other.doc, author.sent[2]!, 'remote');
		Y.applyUpdate(other.doc, author.sent[0]!, 'remote');
		// Also when the page reads the room later than that.
		const [, page] = readSlidesFromYDoc(other.doc) as unknown as Page[];
		expect(page!.elements[1].tableData.rows).toHaveLength(3);
		other.editDeck((pages) => pages.push({ ...structuredClone(pages[1]!), id: 'copy' } as Page));
		other.publish();
		settle();
		const [, first, copy] = readSlidesFromYDoc(author.doc) as unknown as Page[];
		expect(first!.elements[1].tableData.rows[1]!.cells[1]!.text).toBe('typed');
		expect(copy!.elements[1].tableData.rows).toHaveLength(3);
	});

	it('brings the table back with a shape deleted at that moment (seed 70)', () => {
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			author.edit(({ elements }) => (elements[0].altText = 'first'));
			author.publish();
			author.edit(setCell);
			author.publish();
			Y.applyUpdate(other.doc, author.sent[1]!, 'remote');
			other.edit((page) => (page.elements as unknown[]).splice(1, 1));
			other.publish();
			other.history.undo();
			expect(settle().slide.elements[1].tableData.rows[1]!.cells[1]!.text).toBe('typed');
		}
	});
});

describe('a shape deleted while somebody else changes it', () => {
	it.each<[string, Edit, (page: Page) => unknown, unknown]>([
		['a table (seed 812)', setCell, (page) => page.elements[1].tableData.rows[1], 'typed'],
		['a chart', setValue(1, 7), (page) => page.elements[2].chartData, '7'],
	])('comes back whole with undo, and with that change: %s', (_name, change, read, holds) => {
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			author.edit(change);
			author.publish();
			other.edit((page) => (page.elements as unknown[]).splice(1, 2));
			other.publish();
			Y.applyUpdate(other.doc, author.sent[0]!, 'remote');
			other.history.undo();
			expect(JSON.stringify(read(settle().slide))).toContain(holds);
		}
	});

	it('comes back with its slide, and the slide with its own fields (seed 350)', () => {
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			other.edit((page) => Object.assign(page, { name: 'before' }));
			other.publish();
			settle();
			other.history.stopCapturing();
			author.edit((page) => {
				Object.assign(page, { name: 'after' });
				setCell(page);
			});
			author.publish();
			other.editDeck((pages) => pages.splice(0, 1));
			other.publish();
			Y.applyUpdate(other.doc, author.sent.at(-1)!, 'remote');
			other.history.undo();
			const { slide } = settle();
			expect(slide).toMatchObject({ name: 'before' });
			expect(slide.elements[1].tableData.rows[1]!.cells[1]!.text).toBe('typed');
		}
	});

	it('comes back on the notes page, also under the id of a shape of the slide', () => {
		const tableOf = (page: Page) =>
			(page as unknown as { notesShapes: Page['elements'][1][] }).notesShapes[0]!.tableData;
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			other.edit((page) => Object.assign(page, { notesShapes: [{ ...page.elements[1] }] }));
			other.publish();
			settle();
			other.history.stopCapturing();
			author.edit((page) => (tableOf(page).rows[1]!.cells[1]!.text = 'typed'));
			author.publish();
			other.edit((page) => Object.assign(page, { notesShapes: [] }));
			other.publish();
			Y.applyUpdate(other.doc, author.sent.at(-1)!, 'remote');
			other.history.undo();
			expect(tableOf(settle().slide).rows).toHaveLength(3);
		}
	});

	it('comes back as it was before its step, without what the step itself wrote', () => {
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			other.edit(({ elements }) => (elements[0].altText = 'new'));
			other.publish();
			other.edit((page) => (page.elements as unknown[]).splice(0, 1));
			other.publish();
			other.history.undo();
			expect(settle().slide.elements[0]).not.toHaveProperty('altText');
			// Not of a shape that had one before either.
			author.edit(({ elements }) => (elements[0].altText = 'old'));
			author.publish();
			settle();
			other.history.stopCapturing();
			other.edit(({ elements }) => (elements[0].altText = 'newer'));
			other.publish();
			other.edit((page) => (page.elements as unknown[]).splice(0, 1));
			other.publish();
			other.history.undo();
			expect(settle().slide.elements[0].altText).toBe('old');
		}
	});

	it('leaves a table out that somebody took out of its shape', () => {
		const { author, other } = room([10, 11]);
		const [slide] = author.doc.getArray<Y.Map<unknown>>('pptx:slides').toArray();
		(slide!.get('elements') as Y.Array<Y.Map<unknown>>).get(1).delete('_td');
		Y.applyUpdate(other.doc, Y.encodeStateAsUpdate(author.doc), 'remote');
		const [page] = readSlidesFromYDoc(other.doc) as unknown as Page[];
		expect(page!.elements[1]).not.toHaveProperty('tableData');
	});

	it('comes back with the fields it had, also when it is deleted and restored again', () => {
		for (const ids of ORDERS) {
			const { author, other, settle } = room(ids);
			other.edit(({ elements }) => (elements[0].altText = 'before'));
			other.publish();
			settle();
			other.history.stopCapturing();
			author.edit(({ elements }) => (elements[0].altText = 'after'));
			author.publish();
			other.edit((page) => (page.elements as unknown[]).splice(0, 1));
			other.publish();
			Y.applyUpdate(other.doc, author.sent.at(-1)!, 'remote');
			other.history.undo();
			expect(settle().slide.elements[0].altText).toBe('before');
			other.history.redo();
			expect(settle().slide.elements).toHaveLength(2);
			other.history.undo();
			expect(settle().slide.elements[0].altText).toBe('before');
		}
	});
});
