/** Undo and redo in table cells, chart values and grouped shapes that somebody else changes too. */
import type { PptxSlide } from 'ooxml-core/pptx';
import { REMOTE_EDIT_DROPPED } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { LOCAL_SYNC_ORIGIN, reconcileSlidesInYDoc } from '../collaboration-reconcile';
import { readSlidesFromYDoc, YDOC_EDIT_STEPS_KEY } from '../collaboration-sync';
import { createCollaborationHistory } from './collaboration-history';

const factories = {
	createArray: () => new Y.Array(),
	createMap: () => new Y.Map(),
	createText: () => new Y.Text(),
};

interface Page {
	id: string;
	warnings?: { code: string; elementId?: string }[];
	elements: [
		{ tableData: { columnWidths: number[]; rows: { cells: { text: string }[] }[] } },
		{ chartData: { categories: string[]; series: { name: string; values: number[] }[] } },
		{ children: { id: string; x: number }[] },
	];
}
type Change = (page: Page) => void;

const rowsOf = (rows: readonly (readonly string[])[]) =>
	rows.map((cells) => ({ cells: cells.map((text) => ({ text })) }));
const LABELLED = [
	['', 'one', 'two'],
	['r1', '', ''],
	['r2', '', ''],
	['r3', '', ''],
];
const slideOf = (rows: readonly (readonly string[])[]) => ({
	id: 's1',
	slideNumber: 1,
	elements: [
		{
			id: 't',
			type: 'table',
			tableData: { columnWidths: rows[0]!.map(() => 1 / rows[0]!.length), rows: rowsOf(rows) },
		},
		{
			id: 'c',
			type: 'chart',
			chartData: {
				categories: ['x', 'y', 'z'],
				series: ['A', 'B'].map((name) => ({ name, values: [0, 0, 0] })),
			},
		},
		{
			id: 'g',
			type: 'group',
			children: ['k1', 'k2'].map((id) => ({ id, type: 'shape', x: 0, y: 0, width: 9, height: 9 })),
		},
	],
});

const read = (doc: Y.Doc): Page => readSlidesFromYDoc(doc)[0] as unknown as Page;
const historyOf = (doc: Y.Doc, origin: unknown = LOCAL_SYNC_ORIGIN) =>
	createCollaborationHistory(doc, Y.UndoManager, origin, factories);
const edit = (doc: Y.Doc, change: Change, origin?: unknown): void => {
	const page = structuredClone(read(doc));
	change(page);
	reconcileSlidesInYDoc([page] as unknown as PptxSlide[], doc, factories, origin);
};
const send = (from: Y.Doc, to: Y.Doc): void =>
	Y.applyUpdate(to, Y.encodeStateAsUpdate(from, Y.encodeStateVector(to)), 'remote');
const sync = (...docs: Y.Doc[]): void => {
	for (let round = 0; round < 2; round++) {
		docs.forEach((from) => docs.forEach((to) => from !== to && send(from, to)));
	}
};
/** A room of `ids.length` people with a history each. */
function roomOf(ids: readonly number[], rows: readonly (readonly string[])[] = LABELLED) {
	const seed = new Y.Doc();
	seed.clientID = 1;
	reconcileSlidesInYDoc([slideOf(rows)] as unknown as PptxSlide[], seed, factories);
	const docs = ids.map((id) => {
		const doc = new Y.Doc();
		doc.clientID = id;
		send(seed, doc);
		return doc;
	});
	return { docs, histories: docs.map((doc) => historyOf(doc)) };
}

const cell = (doc: Y.Doc, row: number, column: number): string =>
	read(doc).elements[0].tableData.rows[row]!.cells[column]!.text;
const setCell =
	(row: number, column: number, text: string): Change =>
	(page) =>
		(page.elements[0].tableData.rows[row]!.cells[column]!.text = text);
const notices = (doc: Y.Doc) =>
	(read(doc).warnings ?? []).filter(({ code }) => code === REMOTE_EDIT_DROPPED);

const ORDERS = [
	[10, 11],
	[11, 10],
] as const;

describe.each(ORDERS)('undo beside somebody else (client ids %i, %i)', (...ids) => {
	it.each<[string, (value: number) => Change, (page: Page) => unknown, number]>([
		[
			'a table cell',
			(value) => setCell(1, 1, value === 0 ? '' : String(value)),
			({ elements }) => Number(elements[0].tableData.rows[1]!.cells[1]!.text),
			0,
		],
		[
			'a chart value',
			(value) => (page) => (page.elements[1].chartData.series[0]!.values[1] = value),
			({ elements }) => elements[1].chartData.series[0]!.values[1],
			0,
		],
		[
			'the position of a shape in a group',
			(value) => (page) => (page.elements[2].children[0]!.x = value),
			({ elements }) => elements[2].children[0]!.x,
			0,
		],
	])('leaves %s that they changed again', (_name, set, valueOf, before) => {
		const { docs, histories } = roomOf(ids);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		const [mine, theirs] = histories as [(typeof histories)[0], (typeof histories)[0]];
		const expectBoth = (value: number): void => {
			sync(alice, bob);
			docs.forEach((doc) => expect(valueOf(read(doc))).toBe(value));
		};
		edit(alice, set(5));
		expectBoth(5);
		edit(bob, set(7));
		expectBoth(7);
		mine.undo();
		expectBoth(7);
		mine.redo();
		expectBoth(7);
		theirs.undo();
		expectBoth(5);
		mine.undo();
		expectBoth(before);
		docs.forEach((doc) => expect(notices(doc)).toStrictEqual([]));
		histories.forEach((history) => history.destroy());
	});

	it('undoes a cell edited at the same moment as another one', () => {
		const { docs, histories } = roomOf(ids);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		edit(alice, setCell(1, 1, 'mine'));
		edit(bob, setCell(2, 2, 'theirs'));
		sync(alice, bob);
		histories[0]!.undo();
		sync(alice, bob);
		docs.forEach((doc) => {
			expect(cell(doc, 1, 1)).toBe('');
			expect(cell(doc, 2, 2)).toBe('theirs');
		});
		histories.forEach((history) => history.destroy());
	});

	it('undoes a comment that was deleted, after they deleted the last one', () => {
		const { docs, histories } = roomOf(ids);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		const setComments =
			(...said: string[]): Change =>
			(page) =>
				Object.assign(page, { comments: said.map((id) => ({ id, text: id })) });
		edit(alice, setComments('one', 'two'));
		histories[0]!.stopCapturing();
		edit(alice, setComments('two'));
		sync(alice, bob);
		edit(bob, (page) => delete (page as { comments?: unknown }).comments);
		sync(alice, bob);
		histories[0]!.undo();
		sync(alice, bob);
		docs.forEach((doc) =>
			expect((read(doc) as { comments?: unknown }).comments).toMatchObject([{ id: 'one' }]),
		);
		histories.forEach((history) => history.destroy());
	});

	it('never takes their edit back with thirty-four of its own, all undone', () => {
		const names = Array.from({ length: 36 }, (_, index) => `n${index}`);
		const rows = [['', 'one', 'two'], ...names.map((name) => [name, '', ''])];
		const { docs, histories } = roomOf(ids, rows);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		edit(bob, setCell(36, 2, 'theirs'));
		for (let index = 1; index <= 34; index++) {
			histories[0]!.stopCapturing();
			edit(alice, setCell(index, 1, `mine ${index}`));
			if (index === 1) sync(alice, bob);
		}
		sync(alice, bob);
		for (let index = 34; index >= 1; index--) {
			histories[0]!.undo();
			sync(alice, bob);
			docs.forEach((doc) => expect(cell(doc, 36, 2)).toBe('theirs'));
		}
		const left = names.map((_, index) => cell(alice, index + 1, 1)).filter(Boolean);
		// The notes of the very first ones are gone by then. Those stay, and the person is told.
		expect(left.length).toBeLessThanOrEqual(3);
		expect(notices(alice).length).toBe(left.length > 0 ? 1 : 0);
		expect(notices(bob)).toStrictEqual([]);
		histories.forEach((history) => history.destroy());
	});

	it('undoes a cell of a blank row in which they filled another one', () => {
		const { docs, histories } = roomOf(ids, [
			['one', 'two'],
			['', ''],
			['', ''],
		]);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		edit(alice, setCell(1, 0, 'mine'));
		sync(alice, bob);
		edit(bob, setCell(1, 1, 'theirs'));
		sync(alice, bob);
		histories[0]!.undo();
		sync(alice, bob);
		docs.forEach((doc) => {
			expect([cell(doc, 1, 0), cell(doc, 1, 1)]).toStrictEqual(['', 'theirs']);
			expect(notices(doc)).toStrictEqual([]);
		});
		histories.forEach((history) => history.destroy());
	});

	const setCommentText =
		(id: string, text: string): Change =>
		(page) => {
			const { comments } = page as unknown as { comments: { id: string; text: string }[] };
			comments.find((comment) => comment.id === id)!.text = text;
		};
	const said = (doc: Y.Doc) =>
		(read(doc) as unknown as { comments?: { text: string }[] }).comments?.map(({ text }) => text) ??
		[];
	const labels = (doc: Y.Doc) =>
		read(doc).elements[0].tableData.rows.map(({ cells }) =>
			cells.map(({ text }) => text).join('|'),
		);
	const addRow =
		(...texts: string[]): Change =>
		(page) =>
			void page.elements[0].tableData.rows.push({ cells: texts.map((text) => ({ text })) });

	it.each<[string, Change, Change, (doc: Y.Doc) => unknown]>([
		['a blank row they typed in', addRow('', '', ''), setCell(4, 1, 'theirs'), labels],
		['a labelled row they typed in', addRow('r4', '', ''), setCell(4, 1, 'theirs'), labels],
		[
			'a column they typed in',
			(page) =>
				page.elements[0].tableData.rows.forEach(({ cells }, row) =>
					cells.push({ text: row === 0 ? 'three' : '' }),
				),
			setCell(2, 3, 'theirs'),
			labels,
		],
		[
			'a series whose value they changed',
			(page) => void page.elements[1].chartData.series.push({ name: 'C', values: [1, 2, 3] }),
			(page) => (page.elements[1].chartData.series[2]!.values[1] = 9),
			(doc) => read(doc).elements[1].chartData.series,
		],
		[
			'a comment they edited',
			(page) => Object.assign(page, { comments: [{ id: 'one', text: 'mine' }] }),
			setCommentText('one', 'theirs'),
			said,
		],
		[
			'a shape in a group that they moved',
			(page) =>
				void page.elements[2].children.push({
					...page.elements[2].children[0]!,
					id: 'k3',
				}),
			(page) => (page.elements[2].children[2]!.x = 77),
			(doc) => read(doc).elements[2].children,
		],
	])(
		'keeps %s when its author undoes adding it, and redo adds nothing',
		(_name, add, fill, seen) => {
			const { docs, histories } = roomOf(ids);
			const [alice, bob] = docs as [Y.Doc, Y.Doc];
			edit(alice, add);
			sync(alice, bob);
			edit(bob, fill);
			sync(alice, bob);
			const kept = structuredClone(seen(bob));
			histories[0]!.undo();
			sync(alice, bob);
			docs.forEach((doc) => expect(seen(doc)).toStrictEqual(kept));
			expect(notices(alice)).toHaveLength(1);
			expect(notices(bob)).toStrictEqual([]);
			histories[0]!.redo();
			sync(alice, bob);
			docs.forEach((doc) => expect(seen(doc)).toStrictEqual(kept));
			expect(notices(alice)).toStrictEqual([]);
			// Once they take theirs back, it goes with the next undo.
			histories[1]!.undo();
			sync(alice, bob);
			histories[0]!.undo();
			sync(alice, bob);
			docs.forEach((doc) => expect(seen(doc)).not.toStrictEqual(kept));
			expect(notices(alice)).toStrictEqual([]);
			histories.forEach((history) => history.destroy());
		},
	);

	it('takes out a row of its own beside one they changed', () => {
		const { docs, histories } = roomOf(ids);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		edit(alice, addRow('r4', 'x', ''));
		sync(alice, bob);
		edit(bob, setCell(1, 1, 'theirs'));
		sync(alice, bob);
		histories[0]!.undo();
		sync(alice, bob);
		docs.forEach((doc) => {
			expect(labels(doc)).toStrictEqual(['|one|two', 'r1|theirs|', 'r2||', 'r3||']);
			expect(notices(doc)).toStrictEqual([]);
		});
		histories.forEach((history) => history.destroy());
	});

	it('clears no equal value in another row after they took one out and put one in', () => {
		const { docs, histories } = roomOf(ids, [
			['one', 'two'],
			['', ''],
			['x', ''],
			['', ''],
		]);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		edit(alice, setCell(1, 0, 'x'));
		sync(alice, bob);
		edit(bob, (page) => {
			page.elements[0].tableData.rows.splice(1, 1);
			addRow('x', 'new')(page);
		});
		sync(alice, bob);
		const kept = labels(bob);
		histories[0]!.undo();
		sync(alice, bob);
		docs.forEach((doc) => expect(labels(doc)).toStrictEqual(kept));
		histories.forEach((history) => history.destroy());
	});

	it('says so when an undo finds no place, until the next edit', () => {
		const { docs, histories } = roomOf(ids, [
			['one', 'two'],
			['', ''],
			['', ''],
		]);
		const [alice, bob] = docs as [Y.Doc, Y.Doc];
		edit(alice, setCell(1, 0, 'mine'));
		sync(alice, bob);
		edit(bob, (page) => {
			setCell(1, 1, 'theirs')(page);
			page.elements[0].tableData.rows.push({ cells: [{ text: 'x' }, { text: 'y' }] });
		});
		sync(alice, bob);
		histories[0]!.undo();
		sync(alice, bob);
		docs.forEach((doc) => expect(cell(doc, 1, 0)).toBe('mine'));
		expect(notices(alice)).toMatchObject([{ elementId: 't' }]);
		expect(notices(bob)).toStrictEqual([]);
		edit(alice, setCell(0, 0, 'new'));
		expect(notices(alice)).toStrictEqual([]);
		histories.forEach((history) => history.destroy());
	});
});

it('two editors of one document each have an undo step of their own', () => {
	const { docs, histories } = roomOf([10]);
	const [doc] = docs as [Y.Doc];
	histories[0]!.destroy();
	const [first, second] = [Symbol('first'), Symbol('second')];
	const [one, two] = [historyOf(doc, first), historyOf(doc, second)];
	edit(doc, setCell(1, 1, 'first'), first);
	edit(doc, setCell(2, 1, 'second'), second);
	expect(doc.getMap(YDOC_EDIT_STEPS_KEY).size).toBe(2);
	one.undo();
	expect([cell(doc, 1, 1), cell(doc, 2, 1)]).toStrictEqual(['', 'second']);
	two.undo();
	expect([cell(doc, 1, 1), cell(doc, 2, 1)]).toStrictEqual(['', '']);
	one.redo();
	expect([cell(doc, 1, 1), cell(doc, 2, 1)]).toStrictEqual(['first', '']);
	[one, two].forEach((history) => history.destroy());
});

/** A value in the table (0 to 5) or the chart (6 to 11); 0 is an empty one. */
const PLACES = 12;
const valueAt = ({ elements }: Page, place: number): number =>
	place < 6
		? Number(elements[0].tableData.rows[1 + (place % 3)]!.cells[1 + Math.floor(place / 3)]!.text)
		: elements[1].chartData.series[place % 2]!.values[Math.floor((place - 6) / 2)]!;
const setAt =
	(place: number, value: number): Change =>
	(page) => {
		if (place < 6) {
			setCell(1 + (place % 3), 1 + Math.floor(place / 3), value ? String(value) : '')(page);
		} else {
			page.elements[1].chartData.series[place % 2]!.values[Math.floor((place - 6) / 2)] = value;
		}
	};
const valuesOf = (doc: Y.Doc): number[] => {
	const page = read(doc);
	return Array.from({ length: PLACES }, (_, place) => valueAt(page, place));
};

interface Edit {
	place: number;
	before: number;
	after: number;
}

/** Forty random turns of three people; `isSerial`: everyone sees each before the next. */
function playSession(seed: number, isSerial: boolean) {
	let state = seed * 7919;
	const random = (below: number): number => {
		state = (Math.imul(state, 1_103_515_245) + 12_345) >>> 0;
		return (state >>> 16) % below;
	};
	const ids = [
		[10, 11, 12],
		[12, 11, 10],
		[11, 12, 10],
	][seed % 3]!;
	const { docs, histories } = roomOf(ids);
	const expected = Array.from({ length: PLACES }, () => 0);
	const written = new Set([0]);
	const [undoable, redoable]: Edit[][][] = [
		[[], [], []],
		[[], [], []],
	];
	for (let turn = 1; turn <= 40; turn++) {
		const at = random(3);
		const pick = random(10);
		if (pick < 3) {
			histories[at]!.undo();
			const last = undoable![at]!.pop();
			if (last) {
				redoable![at]!.push(last);
				// Only what is still as this person left it goes back.
				if (expected[last.place] === last.after) expected[last.place] = last.before;
			}
		} else if (pick < 4) {
			histories[at]!.redo();
			const last = redoable![at]!.pop();
			if (last) {
				undoable![at]!.push(last);
				if (expected[last.place] === last.before) expected[last.place] = last.after;
			}
		} else {
			const place = random(PLACES);
			histories[at]!.stopCapturing();
			edit(docs[at]!, setAt(place, turn));
			written.add(turn);
			undoable![at]!.push({ place, before: expected[place]!, after: turn });
			redoable![at] = [];
			expected[place] = turn;
		}
		if (isSerial) {
			sync(...docs);
			docs.forEach((doc) => expect(valuesOf(doc), `turn ${turn}`).toStrictEqual(expected));
		} else if (random(2) === 0) {
			send(docs[(at + 1 + random(2)) % 3]!, docs[at]!);
		}
	}
	sync(...docs);
	histories.forEach((history) => history.destroy());
	return { docs, written };
}

describe('three people edit, undo and redo the same cells and values', () => {
	const SEEDS = Array.from({ length: 12 }, (_, index) => index + 1);

	it.each(SEEDS)('an undo takes back what is still its own, and only that (%i)', (seed) => {
		playSession(seed, true);
	});

	it.each(SEEDS)('everyone sees the same when changes arrive late (%i)', (seed) => {
		const { docs, written } = playSession(seed, false);
		const seen = valuesOf(docs[0]!);
		docs.forEach((doc) => expect(valuesOf(doc)).toStrictEqual(seen));
		expect(seen.filter((value) => !written.has(value))).toStrictEqual([]);
	});
});
