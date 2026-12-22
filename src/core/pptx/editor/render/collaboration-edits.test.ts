import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import type { PptxSlide } from '../../index';
import { YDOC_EDITS_KEY } from './collaboration-edits';
import { reconcileSlidesInYDoc } from './collaboration-reconcile';
import { REMOTE_EDIT_DROPPED } from './collaboration-remote-values';
import { observeYDocSlides, readSlidesFromYDoc, type YDocLike } from './collaboration-sync';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};

interface Shape {
	id: string;
	type: string;
	children?: Shape[];
	altText?: string;
	tableData?: { columnWidths: number[]; rows: { cells: { text: string }[] }[] };
	chartData?: {
		title?: string;
		categories: string[];
		series: { name: string; values: number[] }[];
	};
}
interface Page {
	id: string;
	notes?: string;
	notesSegments?: { text: string; style: object }[];
	comments?: { id: string; text: string }[];
	warnings?: { code: string; elementId?: string }[];
	elements: Shape[];
}
type Edit = (deck: Page[]) => void;

const deck = (): Page[] => [
	{
		id: 's1',
		notes: 'Hello',
		notesSegments: [{ text: 'Hello', style: {} }],
		elements: [
			{
				id: 't',
				type: 'table',
				tableData: {
					columnWidths: [0.5, 0.5],
					rows: ['h', 'a', 'b', 'd'].map((name) => ({
						cells: [{ text: name }, { text: `${name}1` }],
					})),
				},
			},
			{
				id: 'c',
				type: 'chart',
				chartData: { categories: ['x', 'y'], series: [{ name: 'S', values: [1, 2] }] },
			},
			{
				id: 'g',
				type: 'group',
				children: [
					{ id: 'k1', type: 'shape' },
					{ id: 'k2', type: 'shape' },
				],
			},
		],
	},
	{ id: 's2', elements: [] },
];

const asDoc = (doc: Y.Doc): YDocLike => doc as unknown as YDocLike;
const read = (doc: Y.Doc): Page[] => readSlidesFromYDoc(asDoc(doc)) as unknown as Page[];
const write = (doc: Y.Doc, slides: Page[]): void =>
	reconcileSlidesInYDoc(slides as unknown as PptxSlide[], asDoc(doc), factories);
const edit = (doc: Y.Doc, change: Edit): void => {
	const slides = structuredClone(read(doc));
	change(slides);
	write(doc, slides);
};
const sync = (...docs: Y.Doc[]): void => {
	for (const from of docs) {
		for (const to of docs) {
			Y.applyUpdate(to, Y.encodeStateAsUpdate(from, Y.encodeStateVector(to)), 'remote');
		}
	}
};

function room(count = 2, start: Page[] = deck()): Y.Doc[] {
	const first = new Y.Doc();
	first.clientID = 1;
	write(first, start);
	return Array.from({ length: count }, (_, index) => {
		const doc = new Y.Doc();
		doc.clientID = 10 + index;
		sync(first, doc);
		return doc;
	});
}

/** Yjs keeps the text of the higher client id, so both orders are different cases. */
const ORDERS = [
	[10, 11],
	[11, 10],
] as const;
function roomOf(ids: readonly number[]): [Y.Doc, Y.Doc] {
	const docs = room(ids.length) as [Y.Doc, Y.Doc];
	docs.forEach((doc, index) => (doc.clientID = ids[index]!));
	return docs;
}

/** What both people see after they made their edits at the same moment, whoever Yjs lets win. */
function together(mine: Edit, theirs: Edit): Page {
	const results = [
		[mine, theirs],
		[theirs, mine],
	].map(([first, second]) => {
		const [a, b] = room() as [Y.Doc, Y.Doc];
		edit(a, first!);
		edit(b, second!);
		sync(a, b);
		const seen = read(a);
		expect(read(b)).toStrictEqual(seen);
		// Any later write puts the merged value in the room, and nothing changes for anyone.
		edit(a, (slides) => (slides[1]!.elements = [{ id: 'later', type: 'shape' }]));
		edit(b, (slides) => (slides[0]!.elements[1]!.altText = 'later'));
		sync(a, b);
		expect(read(b)).toStrictEqual(read(a));
		expect(read(a)[0]!.elements[0]).toStrictEqual(seen[0]!.elements[0]);
		expect(read(a)[0]!.comments).toStrictEqual(seen[0]!.comments);
		expect(read(a)[0]!.notes).toBe(seen[0]!.notes);
		return seen[0]!;
	});
	return results[0]!;
}

const cell = (slide: Page, row: number, column: number): string =>
	slide.elements.find((item) => item.id === 't')!.tableData!.rows[row]!.cells[column]!.text;
const setCell =
	(row: number, column: number, text: string): Edit =>
	(slides) => {
		slides[0]!.elements[0]!.tableData!.rows[row]!.cells[column]!.text = text;
	};
const comment =
	(id: string): Edit =>
	([slide]) => {
		slide!.comments = [...(slide!.comments ?? []), { id, text: id }];
	};
const notes =
	(text: string): Edit =>
	([slide]) => {
		slide!.notes = text;
		slide!.notesSegments = [{ text, style: {} }];
	};

describe('two people change one value at the same moment', () => {
	it('keeps both cells of a table', () => {
		const slide = together(setCell(1, 1, 'mine'), setCell(2, 1, 'theirs'));
		expect([cell(slide, 1, 1), cell(slide, 2, 1)]).toStrictEqual(['mine', 'theirs']);
	});

	it('keeps a row added while someone types in another one', () => {
		const slide = together(
			(slides) =>
				slides[0]!.elements[0]!.tableData!.rows.push({ cells: [{ text: 'n' }, { text: 'n1' }] }),
			setCell(1, 1, 'typed'),
		);
		expect(cell(slide, 1, 1)).toBe('typed');
		expect(cell(slide, 4, 0)).toBe('n');
		expect(slide.elements[0]!.tableData!.rows).toHaveLength(5);
	});

	it('keeps both values of a chart, both shapes of a group and both comments', () => {
		const slide = together(
			(slides) => {
				slides[0]!.elements[1]!.chartData!.series[0]!.values[0] = 10;
				slides[0]!.elements[2]!.children![0]!.altText = 'mine';
				comment('one')(slides);
			},
			(slides) => {
				slides[0]!.elements[1]!.chartData!.series[0]!.values[1] = 20;
				slides[0]!.elements[2]!.children![1]!.altText = 'theirs';
				comment('two')(slides);
			},
		);
		expect(slide.elements[1]!.chartData!.series[0]!.values).toStrictEqual([10, 20]);
		expect(slide.elements[2]!.children!.map((item) => item.altText)).toStrictEqual([
			'mine',
			'theirs',
		]);
		expect(slide.comments!.map((item) => item.id).sort()).toStrictEqual(['one', 'two']);
	});

	it('merges speaker notes word by word', () => {
		const slide = together(notes('Hello there'), notes('Oh Hello'));
		expect(slide.notes).toBe('Oh Hello there');
		expect(slide.notesSegments!.map((item) => item.text).join('')).toBe('Oh Hello there');
	});

	it.each([
		['Hallo', 'Hullo', ['Hallo', 'Hullo'], true],
		['', 'Hello more', ['Hello more'], false],
		['Hello and Bob', 'Hello and Bob today', ['Hello and Bob today'], false],
	])('keeps whole words of notes: %s and %s', (mine, theirs, allowed, isTold) => {
		for (const ids of ORDERS) {
			const [a, b] = roomOf(ids);
			edit(a, notes(mine));
			edit(b, notes(theirs));
			sync(a, b);
			const [seenByA, seenByB] = [read(a)[0]!, read(b)[0]!];
			expect(seenByA.notesSegments).toStrictEqual(seenByB.notesSegments);
			expect(allowed).toContain(seenByA.notes);
			// Only the person whose word went is told.
			const [kept, lost] = seenByA.notes === mine ? [seenByA, seenByB] : [seenByB, seenByA];
			expect(kept.warnings).toBeUndefined();
			if (isTold) {
				expect(lost.warnings).toMatchObject([{ code: REMOTE_EDIT_DROPPED, scope: 'slide' }]);
			} else {
				expect(lost.warnings).toBeUndefined();
			}
		}
	});

	it('keeps a comment on a slide that someone moves', () => {
		const [a, b] = room() as [Y.Doc, Y.Doc];
		// Either slide may be the one that is written again.
		edit(a, (slides) => {
			comment('one')(slides);
			comment('two')(slides.slice(1));
		});
		edit(b, (slides) => slides.reverse());
		sync(a, b);
		for (const doc of [a, b]) {
			expect(read(doc).map(({ id, comments }) => [id, comments?.[0]?.id])).toStrictEqual([
				['s2', 'two'],
				['s1', 'one'],
			]);
		}
	});

	it('merges three people, and several edits of one while offline', () => {
		const docs = room(3) as [Y.Doc, Y.Doc, Y.Doc];
		const [a, b, c] = docs;
		edit(a, setCell(1, 1, 'a'));
		edit(b, setCell(2, 1, 'b'));
		sync(a, b);
		edit(a, setCell(1, 1, 'a again'));
		edit(c, setCell(3, 1, 'c'));
		edit(c, setCell(3, 1, 'c again'));
		sync(...docs);
		for (const doc of docs) {
			const [slide] = read(doc);
			expect([1, 2, 3].map((row) => cell(slide!, row, 1))).toStrictEqual([
				'a again',
				'b',
				'c again',
			]);
		}
	});
});

/** Applies the updates each person made and has not sent yet, one to another. */
const send = (from: Y.Doc, to: Y.Doc): void =>
	Y.applyUpdate(to, Y.encodeStateAsUpdate(from, Y.encodeStateVector(to)), 'remote');

describe('a change made to a state that the kept value already holds', () => {
	/**
	 * A edits, B edits at the same moment and again once A's first edit arrived, and A, who has seen
	 * nothing, builds on the first edit. Whoever has the higher client id has the kept text.
	 */
	const chained = (first: Edit, theirs: Edit, again: Edit, second: Edit): Page[] =>
		ORDERS.map((ids) => {
			const [a, b] = roomOf(ids);
			edit(a, first);
			edit(b, theirs);
			send(a, b);
			edit(b, again);
			edit(a, second);
			sync(a, b);
			const seen = read(a);
			expect(read(b)).toStrictEqual(seen);
			// What the next write puts in the room is the same.
			edit(b, (slides) => (slides[1]!.elements = [{ id: 'later', type: 'shape' }]));
			sync(a, b);
			expect(read(a)[0]).toStrictEqual(seen[0]);
			return seen[0]!;
		});

	it('keeps notes word by word, each once', () => {
		const pages = chained(
			notes('Hello A'),
			notes('B Hello'),
			notes('B! Hello A'),
			notes('Hello A2'),
		);
		expect(pages.map((slide) => slide.notes)).toStrictEqual(['B! Hello A2', 'B! Hello A2']);
	});

	it('keeps one row that was added and then filled', () => {
		const pages = chained(
			(slides) =>
				slides[0]!.elements[0]!.tableData!.rows.push({ cells: [{ text: 'n' }, { text: '' }] }),
			setCell(1, 1, 'theirs'),
			setCell(2, 1, 'again'),
			setCell(4, 1, 'filled'),
		);
		for (const slide of pages) {
			expect(slide.elements[0]!.tableData!.rows).toHaveLength(5);
			expect([1, 2, 4].map((row) => cell(slide, row, 1))).toStrictEqual([
				'theirs',
				'again',
				'filled',
			]);
		}
	});

	it('keeps one category that was added and then given a value', () => {
		const chartOf = ([slide]: Page[]) => slide!.elements[1]!.chartData!;
		const pages = chained(
			(slides) => {
				chartOf(slides).categories.push('z');
				chartOf(slides).series[0]!.values.push(0);
			},
			(slides) => (chartOf(slides).series[0]!.values[0] = 10),
			(slides) => (chartOf(slides).series[0]!.values[1] = 20),
			(slides) => (chartOf(slides).series[0]!.values[2] = 30),
		);
		for (const slide of pages) {
			expect(chartOf([slide])).toMatchObject({
				categories: ['x', 'y', 'z'],
				series: [{ values: [10, 20, 30] }],
			});
		}
	});

	it('keeps one shape that was put into a group and then changed', () => {
		const groupOf = ([slide]: Page[]): Shape[] => slide!.elements[2]!.children!;
		const pages = chained(
			(slides) => groupOf(slides).push({ id: 'k3', type: 'shape' }),
			(slides) => (groupOf(slides)[0]!.altText = 'theirs'),
			(slides) => (groupOf(slides)[1]!.altText = 'again'),
			(slides) => (groupOf(slides)[2]!.altText = 'mine'),
		);
		for (const slide of pages) {
			expect(groupOf([slide]).map((item) => [item.id, item.altText])).toStrictEqual([
				['k1', 'theirs'],
				['k2', 'again'],
				['k3', 'mine'],
			]);
		}
	});

	it('takes in three open changes at once, and then a late one to two of them', () => {
		const docs = room(5) as [Y.Doc, Y.Doc, Y.Doc, Y.Doc, Y.Doc];
		const [a, b, c, d, e] = docs;
		edit(a, setCell(1, 1, 'a'));
		edit(b, setCell(2, 1, 'b'));
		edit(c, setCell(3, 1, 'c'));
		for (const from of [a, b, c]) {
			send(from, d);
		}
		edit(d, setCell(0, 1, 'd'));
		// E merged A and then C, one after the other.
		send(a, e);
		edit(e, setCell(1, 0, 'e'));
		send(c, e);
		edit(e, setCell(3, 0, 'e too'));
		sync(...docs);
		for (const doc of docs) {
			const [slide] = read(doc);
			expect([0, 1, 2, 3].map((row) => cell(slide!, row, 1))).toStrictEqual(['d', 'a', 'b', 'c']);
			expect([1, 3].map((row) => cell(slide!, row, 0))).toStrictEqual(['e', 'e too']);
			expect(slide!.warnings).toBeUndefined();
		}
	});

	it.each([1, 2, 3, 4, 5, 6, 7, 8])(
		'keeps every word once in any order of delivery (%i)',
		(seed) => {
			let state = seed * 7919;
			const random = (below: number): number => {
				state = (Math.imul(state, 1_103_515_245) + 12_345) >>> 0;
				return (state >>> 16) % below;
			};
			const docs = room(3);
			const words: string[] = [];
			for (let turn = 0; turn < 24; turn++) {
				const at = random(3);
				if (random(2) === 0) {
					send(docs[(at + 1 + random(2)) % 3]!, docs[at]!);
					continue;
				}
				const word = `w${words.length}x`;
				words.push(word);
				edit(docs[at]!, (slides) => {
					const text = slides[0]!.notes ?? '';
					notes(at === 0 ? `${word} ${text}` : `${text} ${word}`)(slides);
					slides[0]!.elements[0]!.tableData!.rows.push({ cells: [{ text: word }, { text: word }] });
					comment(word)(slides);
				});
			}
			sync(...docs);
			for (const doc of docs) {
				const [slide] = read(doc);
				expect(slide).toStrictEqual(read(docs[0]!)[0]);
				for (const word of words) {
					expect(slide!.notes!.split(word)).toHaveLength(2);
					expect(
						slide!.elements[0]!.tableData!.rows.filter((row) => row.cells[0]!.text === word),
					).toHaveLength(1);
					expect(slide!.comments!.filter(({ id }) => id === word)).toHaveLength(1);
				}
			}
		},
	);

	it('merges forty edits made offline with one of somebody else', () => {
		for (const ids of ORDERS) {
			const [a, b] = roomOf(ids);
			for (let index = 0; index < 40; index++) {
				edit(a, setCell(1 + (index % 2), 1, `v${index}`));
			}
			edit(b, setCell(3, 1, 'theirs'));
			sync(a, b);
			for (const doc of [a, b]) {
				const [slide] = read(doc);
				expect([1, 2, 3].map((row) => cell(slide!, row, 1))).toStrictEqual([
					'v38',
					'v39',
					'theirs',
				]);
				expect(slide!.warnings).toBeUndefined();
			}
		}
	});

	it('tells somebody with one edit when the many of two others push it out', () => {
		const docs = room(3);
		const [a, b, c] = docs as [Y.Doc, Y.Doc, Y.Doc];
		edit(a, setCell(1, 1, 'mine'));
		for (let index = 0; index < 70; index++) {
			edit(b, setCell(2, 1, `b${index}`));
			edit(c, setCell(3, 1, `c${index}`));
		}
		sync(...docs);
		sync(...docs);
		const seen = docs.map((doc) => read(doc)[0]!);
		seen.forEach((slide) =>
			expect(slide.elements[0]!.tableData).toStrictEqual(seen[0]!.elements[0]!.tableData),
		);
		expect(cell(seen[0]!, 1, 1)).toBe('a1');
		expect(seen[0]!.warnings).toMatchObject([{ code: REMOTE_EDIT_DROPPED, elementId: 't' }]);
	});

	it('keeps one side whole and tells the other after seventy edits made offline', () => {
		for (const ids of ORDERS) {
			const [a, b] = roomOf(ids);
			for (let index = 0; index < 70; index++) {
				edit(a, notes(`Hello ${index}`));
			}
			edit(b, notes('Theirs'));
			sync(a, b);
			const [seenByA, seenByB] = [read(a)[0]!, read(b)[0]!];
			expect(seenByA.notesSegments).toStrictEqual(seenByB.notesSegments);
			expect(['Hello 69', 'Theirs']).toContain(seenByA.notes);
			const [kept, lost] = seenByA.notes === 'Theirs' ? [seenByB, seenByA] : [seenByA, seenByB];
			expect(kept.warnings).toBeUndefined();
			expect(lost.warnings).toMatchObject([{ code: REMOTE_EDIT_DROPPED, scope: 'slide' }]);
			expect(lost.warnings![0]!.elementId).toBeUndefined();
		}
	});

	it('adds nothing twice when two people take out old notes at the same moment', () => {
		const words = (count: number): string =>
			Array.from({ length: count }, (_, index) => `w${index}x`).join(' ');
		for (const ids of ORDERS) {
			const [a, b] = roomOf(ids);
			for (let index = 1; index <= 64; index++) {
				edit(a, (slides) => {
					notes(words(index))(slides);
					const row = { cells: [{ text: `n${index}` }, { text: `n${index}` }] };
					slides[0]!.elements[0]!.tableData!.rows.push(row);
					comment(`c${index}`)(slides);
				});
			}
			edit(a, ([slide]) => {
				slide!.comments = slide!.comments!.filter(({ id }) => id !== 'c1');
			});
			sync(a, b);
			for (const [doc, name] of [
				[a, 'a1'],
				[a, 'a2'],
				[b, 'b1'],
			] as const) {
				edit(doc, (slides) => {
					notes(`${slides[0]!.notes} ${name}`)(slides);
					const row = { cells: [{ text: name }, { text: name }] };
					slides[0]!.elements[0]!.tableData!.rows.push(row);
					comment(name)(slides);
				});
			}
			sync(a, b);
			const [slide] = read(a);
			expect(read(b)[0]).toStrictEqual(slide);
			const rows = slide!.elements[0]!.tableData!.rows.map((row) => row.cells[0]!.text);
			const comments = slide!.comments!.map(({ id }) => id);
			for (const name of ['w0x', 'w1x', 'w2x', 'w63x', 'a1', 'a2', 'b1']) {
				expect(slide!.notes!.split(name)).toHaveLength(2);
			}
			for (const name of ['n1', 'n2', 'n3', 'n64', 'a1', 'a2', 'b1']) {
				expect(rows.filter((row) => row === name)).toHaveLength(1);
			}
			expect(comments).not.toContain('c1');
			expect(new Set(comments).size).toBe(comments.length);
			expect(comments).toEqual(expect.arrayContaining(['c2', 'c64', 'a1', 'a2', 'b1']));
		}
	});
});

describe('changes that cannot be put together', () => {
	const addColumn =
		(name: string): Edit =>
		(slides) => {
			const table = slides[0]!.elements[0]!.tableData!;
			table.columnWidths = [0.4, 0.3, 0.3];
			table.rows.forEach((row) => row.cells.push({ text: name }));
		};

	it('keeps one table and tells the person whose change it is not', () => {
		const [a, b] = room() as [Y.Doc, Y.Doc];
		edit(a, addColumn('mine'));
		edit(b, addColumn('theirs'));
		sync(a, b);
		const [seenByA, seenByB] = [read(a)[0]!, read(b)[0]!];
		expect(seenByA.elements).toStrictEqual(seenByB.elements);
		const winner = cell(seenByA, 0, 2);
		const [kept, lost] = winner === 'mine' ? [seenByA, seenByB] : [seenByB, seenByA];
		expect(kept.warnings).toBeUndefined();
		expect(lost.warnings).toMatchObject([{ code: REMOTE_EDIT_DROPPED, elementId: 't' }]);
		// The next change settles it: the other column does not come back later.
		edit(a, setCell(1, 0, 'next'));
		sync(a, b);
		expect(read(b)[0]!.warnings).toBeUndefined();
		expect(read(a)[0]!.warnings).toBeUndefined();
		expect(cell(read(b)[0]!, 0, 2)).toBe(winner);
	});
});

describe('editors that keep no notes', () => {
	/** What an earlier version does: it sets the whole text and knows nothing else. */
	const setWhole = (doc: Y.Doc, row: number, text: string): void => {
		const map = (doc.getArray('pptx:slides').get(0) as Y.Map<Y.Array<Y.Map<string>>>)
			.get('elements')!
			.get(0);
		const table = JSON.parse(map.get('_td')!);
		table.rows[row].cells[1].text = text;
		doc.transact(() => map.set('_td', JSON.stringify(table)));
	};

	it('leaves the table such an editor wrote as it is', () => {
		const [a, old] = room() as [Y.Doc, Y.Doc];
		edit(a, setCell(1, 1, 'mine'));
		sync(a, old);
		setWhole(old, 1, 'a1');
		sync(a, old);
		expect(cell(read(a)[0]!, 1, 1)).toBe('a1');
		edit(a, setCell(2, 1, 'after'));
		sync(a, old);
		expect(cell(read(old)[0]!, 1, 1)).toBe('a1');
		expect(cell(read(old)[0]!, 2, 1)).toBe('after');
	});

	it('takes a table such an editor moved and changed as it is, without a notice', () => {
		const [a, old] = room() as [Y.Doc, Y.Doc];
		edit(a, setCell(1, 1, 'mine'));
		sync(a, old);
		const elements = (old.getArray('pptx:slides').get(0) as Y.Map<Y.Array<Y.Map<unknown>>>).get(
			'elements',
		)!;
		old.transact(() => {
			// It writes the item again, without the mark it knows nothing of.
			const copy = new Y.Map<unknown>();
			elements.get(0).forEach((value, key) => key !== '_td~' && copy.set(key, value));
			const table = JSON.parse(elements.get(0).get('_td') as string);
			table.rows[1].cells[1].text = 'theirs';
			copy.set('_td', JSON.stringify(table));
			elements.delete(0, 1);
			elements.push([copy]);
		});
		sync(a, old);
		const [slide] = read(a);
		expect(cell(slide!, 1, 1)).toBe('theirs');
		expect(slide!.warnings).toBeUndefined();
	});

	it('merges two edits made right after one of theirs', () => {
		const [a, b, old] = room(3) as [Y.Doc, Y.Doc, Y.Doc];
		edit(a, setCell(3, 1, 'first'));
		sync(a, b, old);
		setWhole(old, 3, 'old');
		sync(a, b, old);
		edit(a, setCell(1, 1, 'mine'));
		edit(b, setCell(2, 1, 'theirs'));
		sync(a, b, old);
		for (const doc of [a, b]) {
			expect([1, 2, 3].map((row) => cell(read(doc)[0]!, row, 1))).toStrictEqual([
				'mine',
				'theirs',
				'old',
			]);
		}
		// The earlier version reads the text alone, which holds both once someone writes again.
		edit(a, (slides) => (slides[1]!.elements = [{ id: 'x', type: 'shape' }]));
		sync(a, b, old);
		const text = (old.getArray('pptx:slides').get(0) as Y.Map<Y.Array<Y.Map<string>>>)
			.get('elements')!
			.get(0)
			.get('_td')!;
		expect(text).toContain('mine');
		expect(text).toContain('theirs');
		expect([1, 2, 3].map((row) => cell(read(old)[0]!, row, 1))).toStrictEqual([
			'mine',
			'theirs',
			'old',
		]);
	});

	it('writes no notes and no marks for what nobody changed', () => {
		const [a] = room() as [Y.Doc];
		edit(a, (slides) => (slides[1]!.elements = [{ id: 'x', type: 'shape' }]));
		expect(a.getMap(YDOC_EDITS_KEY).size).toBe(0);
	});
});

describe('the notes of a peer', () => {
	it.each([
		null,
		7,
		'text',
		{},
		{ k: '["s1","t","_td"]', n: 1, p: ['~0'], d: [0, '', 'x'], h: '' },
		{ k: '["s1","t","_td"]', n: 1, p: ['self'], d: [-1, '', 'x'], h: '' },
		{ k: '["s1","t","_td"]', n: 1e300, p: ['self'], d: [0, '', 'x'], h: '' },
		{ k: '["s1","t","_td"]', n: 2, p: ['self'], d: [0, '', '['], h: '' },
	])('ignores one that does not fit: %j', (value) => {
		const [a] = room() as [Y.Doc];
		a.getMap(YDOC_EDITS_KEY).set('self', value);
		expect(read(a)).toStrictEqual(deck());
		edit(a, setCell(1, 1, 'mine'));
		expect(cell(read(a)[0]!, 1, 1)).toBe('mine');
	});

	it('takes unusable ones out with the next edit, and still notes it', () => {
		const [a, b] = room() as [Y.Doc, Y.Doc];
		const map = a.getMap(YDOC_EDITS_KEY);
		map.set('bad', { k: 7 });
		map.set('last', { k: '["s1","t","_td"]', n: 1_000_000_000, p: ['x'], d: [0, '', ''], h: '' });
		sync(a, b);
		edit(a, setCell(1, 1, 'mine'));
		edit(b, setCell(2, 1, 'theirs'));
		sync(a, b);
		expect(map.has('bad')).toBe(false);
		expect([1, 2].map((row) => cell(read(a)[0]!, row, 1))).toStrictEqual(['mine', 'theirs']);
	});

	it('keeps the number of notes small', () => {
		const [a] = room() as [Y.Doc];
		for (let index = 0; index < 100; index++) {
			edit(a, setCell(1, 1, `v${index}`));
		}
		expect(a.getMap(YDOC_EDITS_KEY).size).toBeLessThanOrEqual(64);
		expect(cell(read(a)[0]!, 1, 1)).toBe('v99');
	});
});

it('tells readers once about a change, also one that only its note still holds', () => {
	const [a, b] = room() as [Y.Doc, Y.Doc];
	let calls = 0;
	const stop = observeYDocSlides(asDoc(b), (_events, transaction) => {
		calls += transaction?.origin === 'remote' ? 1 : 0;
	});
	edit(a, comment('one'));
	sync(a, b);
	expect(calls).toBe(1);
	edit(b, (slides) => slides.reverse());
	edit(a, comment('two'));
	sync(a, b);
	expect(calls).toBe(2);
	stop();
	expect(read(b)[1]!.comments).toHaveLength(2);
});
