/**
 * One person's second change arrives before the first. Yjs then takes out what the second replaced,
 * and holds back what it put there: somebody who edits that value just then sees none. The smallest
 * sequences of the random sessions (collaboration-fuzz.test.ts) in which this pushed a change out.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import { REMOTE_EDIT_DROPPED } from 'ooxml-core/pptx/editor/render/collaboration-sync';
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
	it.each<[string, Edit, Edit, 't' | 'c']>([
		['a cell and a new row (seed 275)', setCell, addRow, 't'],
		['two values of a chart (seed 39)', setValue(0, 11), setValue(2, 23), 'c'],
		['a new category and a value (seed 39)', addCategory, setValue(2, 23), 'c'],
	])('leaves everyone with one deck: %s', (_name, change, unshared, elementId) => {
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
			// One of the two changes is there, whole, and only the author of the other one is told.
			const holds = (edit: Edit) => {
				const page = structuredClone(deck()) as unknown as Page[];
				edit(page[0]!);
				const at = elementId === 't' ? 1 : 2;
				return JSON.stringify(end.slide.elements[at]) === JSON.stringify(page[0]!.elements[at]);
			};
			expect(holds(change)).toBe(!holds(unshared));
			const [told, untold] = holds(change) ? [end.other, end.author] : [end.author, end.other];
			expect(told).toMatchObject([{ code: REMOTE_EDIT_DROPPED, elementId }]);
			expect(untold).toStrictEqual([]);
		}
	});

	it('leaves everyone with one deck when the unshared value is undone (seed 126)', () => {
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
			// There is no chart to go back to where the value was written: undo must not take it out.
			const { values } = end.slide.elements[2].chartData.series[0]!;
			expect([ids, values, end.author.length, end.other.length]).toStrictEqual(
				ids[1] > ids[0] ? [ids, [0, 43, 0], 1, 1] : [ids, [0, 0, 46], 0, 1],
			);
		}
	});
});
