/**
 * Two and three people editing one deck: a change that reached the room but not yet the other
 * person's editor, edits made while apart, and undo and redo in either order. Nobody's edit may be
 * lost or reverted unless someone else changed the same thing.
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';

import { LOCAL_SYNC_ORIGIN, reconcileSlidesInYDoc } from '../collaboration-reconcile';
import { readSlidesFromYDoc } from '../collaboration-sync';
import { createCollaborationHistory } from './collaboration-history';

const factories = {
	createMap: () => new Y.Map(),
	createArray: () => new Y.Array(),
	createText: () => new Y.Text(),
};

const shape = (id: string, text = id): PptxElement =>
	({
		id,
		type: 'text',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text,
		textSegments: [{ text, style: {} }],
	}) as PptxElement;

const slide = (id: string, ...elements: PptxElement[]): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements }) as PptxSlide;

const cleanup: (() => void)[] = [];
afterEach(() => {
	for (const dispose of cleanup.splice(0).reverse()) {
		dispose();
	}
});

function peer(seed?: Y.Doc) {
	const doc = new Y.Doc();
	if (seed) {
		Y.applyUpdate(doc, Y.encodeStateAsUpdate(seed), 'remote');
	}
	const history = createCollaborationHistory(doc, Y.UndoManager, LOCAL_SYNC_ORIGIN, factories);
	cleanup.push(() => {
		history.destroy();
		doc.destroy();
	});
	const read = (): PptxSlide[] => readSlidesFromYDoc(doc);
	const edit = (change: (slides: PptxSlide[]) => PptxSlide[] | void): void => {
		const slides = read();
		history.stopCapturing();
		reconcileSlidesInYDoc(change(slides) ?? slides, doc, factories);
	};
	return { doc, history, read, edit };
}
type Peer = ReturnType<typeof peer>;

function sync(...peers: Peer[]): void {
	for (const from of peers) {
		for (const to of peers) {
			if (from !== to) {
				const update = Y.encodeStateAsUpdate(from.doc, Y.encodeStateVector(to.doc));
				Y.applyUpdate(to.doc, update, 'remote');
			}
		}
	}
}

function room(count: 2 | 3 = 2): Peer[] {
	const first = peer();
	first.edit(() =>
		['s1', 's2', 's3'].map((id) => slide(id, ...['a', 'b', 'c'].map((part) => shape(id + part)))),
	);
	first.history.clear();
	return [first, ...Array.from({ length: count - 1 }, () => peer(first.doc))];
}

const ids = (p: Peer): string[] => p.read().map((item) => item.id);
const element = (p: Peer, id: string) =>
	p
		.read()
		.flatMap((item) => item.elements)
		.find((item) => item.id === id) as (PptxElement & { text?: string }) | undefined;
const toEnd =
	(id: string) =>
	(slides: PptxSlide[]): PptxSlide[] => [
		...slides.filter((item) => item.id !== id),
		...slides.filter((item) => item.id === id),
	];
const setText = (id: string, text: string) => (slides: PptxSlide[]) => {
	const target = slides.flatMap((item) => item.elements).find((item) => item.id === id);
	Object.assign(target!, { text, textSegments: [{ text, style: {} }] });
};
const same = (...peers: Peer[]): void => {
	for (const other of peers.slice(1)) {
		expect(other.read()).toStrictEqual(peers[0].read());
	}
};

describe('moving one slide or shape while others are edited', () => {
	it('keeps an edit made at the same time on a slide that was not moved', () => {
		const [a, b] = room();
		a.edit(toEnd('s1'));
		b.edit(setText('s2a', 'Bob'));
		sync(a, b);
		same(a, b);
		expect(ids(a)).toStrictEqual(['s2', 's3', 's1']);
		expect(element(a, 's2a')?.text).toBe('Bob');
	});

	it('keeps an edit made at the same time on a shape that was not restacked', () => {
		const [a, b] = room();
		a.edit((slides) => {
			slides[0].elements.push(slides[0].elements.shift()!);
		});
		b.edit(setText('s1b', 'Bob'));
		sync(a, b);
		same(a, b);
		expect(a.read()[0].elements.map((item) => item.id)).toStrictEqual(['s1b', 's1c', 's1a']);
		expect(element(a, 's1b')?.text).toBe('Bob');
	});
});

describe('undo and redo of a move', () => {
	it('keeps what others changed on the slide since it was moved', () => {
		const [a, b, c] = room(3);
		a.edit(toEnd('s1'));
		sync(a, b, c);
		b.edit(setText('s1a', 'Bob'));
		c.edit((slides) => {
			slides[2].notes = 'Cleo';
			slides[2].elements.push(shape('added'));
		});
		sync(a, b, c);
		a.history.undo();
		sync(a, b, c);
		same(a, b, c);
		expect(ids(a)).toStrictEqual(['s1', 's2', 's3']);
		expect(a.read()[0]).toMatchObject({ notes: 'Cleo' });
		expect(element(a, 's1a')?.text).toBe('Bob');
		expect(element(a, 'added')).toBeDefined();

		b.edit(setText('s1b', 'Bob again'));
		sync(a, b, c);
		a.history.redo();
		sync(a, b, c);
		same(a, b, c);
		expect(ids(a)).toStrictEqual(['s2', 's3', 's1']);
		expect(element(a, 's1a')?.text).toBe('Bob');
		expect(element(a, 's1b')?.text).toBe('Bob again');
		expect(a.read()[2]).toMatchObject({ notes: 'Cleo' });
		expect(element(a, 'added')).toBeDefined();
	});

	it('keeps what others changed on a shape since it was restacked', () => {
		const [a, b] = room();
		a.edit((slides) => {
			slides[0].elements.push(slides[0].elements.shift()!);
		});
		sync(a, b);
		b.edit(setText('s1a', 'Bob'));
		sync(a, b);
		a.history.undo();
		sync(a, b);
		same(a, b);
		expect(a.read()[0].elements.map((item) => item.id)).toStrictEqual(['s1a', 's1b', 's1c']);
		expect(element(a, 's1a')?.text).toBe('Bob');
	});

	it('does not bring back a slide someone deleted after it was moved', () => {
		const [a, b] = room();
		a.edit(toEnd('s1'));
		sync(a, b);
		b.edit((slides) => slides.filter((item) => item.id !== 's1'));
		sync(a, b);
		a.history.undo();
		sync(a, b);
		same(a, b);
		expect(ids(a)).toStrictEqual(['s2', 's3']);
	});

	it('keeps the place and the edits of someone who moved the slide again', () => {
		const [a, b] = room();
		a.edit(toEnd('s1'));
		sync(a, b);
		b.edit((slides) => [slides[0], slides[2], slides[1]]);
		sync(a, b);
		b.edit(setText('s1a', 'Bob'));
		sync(a, b);
		a.history.undo();
		sync(a, b);
		same(a, b);
		expect(ids(a).filter((id) => id === 's1')).toHaveLength(1);
		expect(a.doc.getArray('pptx:slides')).toHaveLength(3);
		expect(element(a, 's1a')?.text).toBe('Bob');
	});
});

describe('undo of a move that others edited before the next edit', () => {
	const joined = (person: Peer, change: (slides: PptxSlide[]) => void): void => {
		// Within half a second of the last edit, so both are one undo step.
		const slides = person.read();
		change(slides);
		reconcileSlidesInYDoc(slides, person.doc, factories);
	};

	it('keeps an edit that arrived between two edits of one undo step', () => {
		const [ann, bob] = room();
		ann!.edit(toEnd('s1'));
		sync(ann!, bob!);
		bob!.edit(setText('s1a', 'Bob'));
		sync(ann!, bob!);
		joined(ann!, (slides) => {
			slides.at(-1)!.notes = 'Ann';
		});
		while (ann!.history.getSnapshot().canUndo) {
			ann!.history.undo();
		}
		sync(ann!, bob!);
		same(ann!, bob!);
		expect(ids(ann!)).toStrictEqual(['s1', 's2', 's3']);
		expect(ann!.read()[0]!.notes).toBeUndefined();
		expect(element(ann!, 's1a')?.text).toBe('Bob');
	});

	it('keeps an edit that arrived between two moves when both are undone and redone', () => {
		const [ann, bob] = room();
		ann!.edit(toEnd('s1'));
		sync(ann!, bob!);
		bob!.edit(setText('s1a', 'Bob'));
		sync(ann!, bob!);
		ann!.edit((slides) => [slides[0]!, slides[2]!, slides[1]!]);
		for (const expected of [
			['s2', 's3', 's1'],
			['s1', 's2', 's3'],
		]) {
			ann!.history.undo();
			expect(ids(ann!)).toStrictEqual(expected);
			expect(element(ann!, 's1a')?.text).toBe('Bob');
		}
		sync(ann!, bob!);
		bob!.edit(setText('s1b', 'Bob too'));
		sync(ann!, bob!);
		for (let step = 0; step < 2; step++) {
			ann!.history.redo();
			expect(element(ann!, 's1a')?.text).toBe('Bob');
			expect(element(ann!, 's1b')?.text).toBe('Bob too');
		}
		sync(ann!, bob!);
		same(ann!, bob!);
		expect(ids(ann!)).toStrictEqual(['s2', 's1', 's3']);
	});
});

describe('undo and redo in a long session', () => {
	it('never takes back what someone else did, however the steps fall together', () => {
		for (let seed = 1; seed <= 40; seed++) {
			let state = seed;
			const below = (count: number): number => {
				state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
				return (state >> 8) % count;
			};
			const [ann, bob] = room();
			const theirs = new Map<string, string>();
			for (let step = 0; step < 40; step++) {
				const pick = below(10);
				if (pick < 3) {
					const id = `s${1 + below(3)}${'abc'[below(3)]}`;
					theirs.set(id, `Bob ${step}`);
					bob!.edit(setText(id, `Bob ${step}`));
				} else if (pick < 5) {
					ann!.history.undo();
				} else if (pick < 6) {
					ann!.history.redo();
				} else {
					if (below(2)) {
						ann!.history.stopCapturing();
					}
					const slides = ann!.read();
					const list: { id: string }[] = pick < 8 ? slides : slides[below(3)]!.elements;
					if (pick < 9) {
						list.splice(below(3), 0, ...list.splice(below(3), 1));
					} else {
						slides[below(3)]!.notes = `Ann ${step}`;
					}
					reconcileSlidesInYDoc(slides, ann!.doc, factories);
				}
				sync(ann!, bob!);
				same(ann!, bob!);
				expect(ids(ann!).toSorted(), `seed ${seed}, step ${step}`).toStrictEqual([
					's1',
					's2',
					's3',
				]);
				for (const [id, text] of theirs) {
					expect(element(ann!, id)?.text, `seed ${seed}, step ${step}, ${id}`).toBe(text);
				}
			}
		}
	});
});

describe('undo of deletions and edits in either order', () => {
	const remove = (id: string) => (slides: PptxSlide[]) => {
		for (const item of slides) {
			item.elements = item.elements.filter((entry) => entry.id !== id);
		}
	};
	it.each([
		['the first person first', [0, 1]],
		['the second person first', [1, 0]],
	])('restores both deleted shapes, %s', (_name, order) => {
		const [a, b, c] = room(3);
		a.edit(remove('s1a'));
		b.edit(remove('s1b'));
		sync(a, b, c);
		expect(c.read()[0].elements.map((item) => item.id)).toStrictEqual(['s1c']);
		for (const index of order) {
			[a, b][index].history.undo();
			sync(a, b, c);
		}
		same(a, b, c);
		expect(c.read()[0].elements.map((item) => item.id)).toStrictEqual(['s1a', 's1b', 's1c']);
		for (const index of order) {
			[a, b][index].history.redo();
			sync(a, b, c);
		}
		same(a, b, c);
		expect(c.read()[0].elements.map((item) => item.id)).toStrictEqual(['s1c']);
	});

	it('restores only the undone values of slide fields, notes and comments', () => {
		const [a, b] = room();
		a.edit((slides) => {
			slides[0].notes = 'Ada';
			slides[0].layoutPath = 'ppt/slideLayouts/slideLayout2.xml';
		});
		b.edit((slides) => {
			slides[0].comments = [{ id: 'c1', text: 'Bob' }] as PptxSlide['comments'];
			slides[0].hidden = true;
		});
		sync(a, b);
		a.history.undo();
		sync(a, b);
		same(a, b);
		expect(a.read()[0]).toMatchObject({ hidden: true, comments: [{ id: 'c1', text: 'Bob' }] });
		expect(a.read()[0].notes).toBeUndefined();
		expect(a.read()[0].layoutPath).toBeUndefined();
	});
});

describe('a move and a deletion that are one undo step', () => {
	it('undo restores the slide the same step moved and then deleted', () => {
		const [ann] = room();
		ann!.edit(toEnd('s1'));
		// Within half a second, so it joins the move's undo step.
		reconcileSlidesInYDoc(
			ann!.read().filter((item) => item.id !== 's1'),
			ann!.doc,
			factories,
		);
		expect(ids(ann!)).toStrictEqual(['s2', 's3']);
		ann!.history.undo();
		expect(ids(ann!)).toStrictEqual(['s1', 's2', 's3']);
		ann!.history.redo();
		expect(ids(ann!)).toStrictEqual(['s2', 's3']);
	});

	it('does not restore a slide someone else deleted between the two', () => {
		const [ann, bob] = room();
		ann!.edit(toEnd('s1'));
		sync(ann!, bob!);
		bob!.edit((slides) => slides.filter((item) => item.id !== 's1'));
		sync(ann!, bob!);
		const slides = ann!.read();
		slides[0]!.notes = 'joined';
		reconcileSlidesInYDoc(slides, ann!.doc, factories);
		ann!.history.undo();
		expect(ids(ann!)).toStrictEqual(['s2', 's3']);
	});
});

it('shows a shape once after two people undo the same deletion', () => {
	const [ann, bob] = room();
	for (const person of [ann!, bob!]) {
		person.edit((slides) => {
			slides[0]!.elements.splice(0, 1);
		});
	}
	sync(ann!, bob!);
	ann!.history.undo();
	bob!.history.undo();
	sync(ann!, bob!);
	for (const person of [ann!, bob!]) {
		expect(person.read()[0]!.elements.map((item) => item.id)).toStrictEqual(['s1a', 's1b', 's1c']);
	}
});
