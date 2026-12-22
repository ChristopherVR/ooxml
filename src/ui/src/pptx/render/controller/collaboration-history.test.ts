import { describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';

import { YDOC_ASSETS_KEY } from '../collaboration-assets';
import { LOCAL_SYNC_ORIGIN, reconcileSlidesInYDoc } from '../collaboration-reconcile';
import { readSlidesFromYDoc, YDOC_EDIT_STEPS_KEY, YDOC_SLIDES_KEY } from '../collaboration-sync';
import {
	bindCollaborationHistory,
	collaborationHistoryReady,
	createCollaborationHistory,
} from './collaboration-history';

describe('collaboration history', () => {
	it('distinguishes editors that share a host-owned document', () => {
		const doc = new Y.Doc();
		const shape = new Y.Map<string>();
		doc.getArray(YDOC_SLIDES_KEY).push([shape]);
		const alice = {};
		const bob = {};
		const history = createCollaborationHistory(doc, Y.UndoManager, alice);
		try {
			doc.transact(() => shape.set('alice', 'one'), alice);
			doc.transact(() => shape.set('bob', 'two'), bob);
			history.undo();
			expect(shape.get('alice')).toBeUndefined();
			expect(shape.get('bob')).toBe('two');
		} finally {
			history.destroy();
			doc.destroy();
		}
	});
	it('does not record the initial local room seed', () => {
		const doc = new Y.Doc();
		const history = createCollaborationHistory(doc, Y.UndoManager, LOCAL_SYNC_ORIGIN);
		try {
			const slide = new Y.Map<string>();
			doc.transact(() => doc.getArray(YDOC_SLIDES_KEY).push([slide]), LOCAL_SYNC_ORIGIN);
			expect(history.getSnapshot().canUndo).toBe(false);
			doc.transact(() => slide.set('name', 'Edit'), LOCAL_SYNC_ORIGIN);
			expect(history.getSnapshot().canUndo).toBe(true);
			history.undo();
			expect(slide.get('name')).toBeUndefined();
			expect(doc.getArray(YDOC_SLIDES_KEY).length).toBe(1);
		} finally {
			history.destroy();
			doc.destroy();
		}
	});
	it('preserves a peer shape change when undoing a reconciled slide edit', () => {
		const alice = new Y.Doc();
		const bob = new Y.Doc();
		const factories = {
			createArray: () => new Y.Array(),
			createMap: () => new Y.Map(),
			createText: () => new Y.Text(),
		};
		const slide = {
			id: 's1',
			slideNumber: 1,
			elements: [
				{ id: 'a', type: 'text' as const, x: 0, y: 0, width: 100, height: 50, text: 'Alpha' },
				{ id: 'b', type: 'text' as const, x: 0, y: 60, width: 100, height: 50, text: 'Beta' },
			],
		};
		try {
			reconcileSlidesInYDoc([slide], alice, factories);
			Y.applyUpdate(bob, Y.encodeStateAsUpdate(alice));
			const history = createCollaborationHistory(alice, Y.UndoManager, LOCAL_SYNC_ORIGIN);
			try {
				const local = readSlidesFromYDoc(alice);
				local[0].elements[0].x = 20;
				reconcileSlidesInYDoc(local, alice, factories);
				const remote = readSlidesFromYDoc(bob);
				remote[0].elements[1].y = 90;
				reconcileSlidesInYDoc(remote, bob, factories);
				Y.applyUpdate(alice, Y.encodeStateAsUpdate(bob), 'remote');
				history.undo();
				const result = readSlidesFromYDoc(alice)[0];
				expect(result.elements[0].x).toBe(0);
				expect(result.elements[1].y).toBe(90);
			} finally {
				history.destroy();
			}
		} finally {
			alice.destroy();
			bob.destroy();
		}
	});
	it('undoes local text without deleting a peer insertion in the same text', () => {
		const alice = new Y.Doc();
		const bob = new Y.Doc();
		try {
			const text = new Y.Text('Alpha');
			alice.getArray(YDOC_SLIDES_KEY).push([text]);
			Y.applyUpdate(bob, Y.encodeStateAsUpdate(alice));
			const history = createCollaborationHistory(alice, Y.UndoManager, LOCAL_SYNC_ORIGIN);
			try {
				alice.transact(() => text.insert(5, ' Alice'), LOCAL_SYNC_ORIGIN);
				const remote = bob.getArray<Y.Text>(YDOC_SLIDES_KEY).get(0);
				bob.transact(() => remote.insert(0, 'Bob '), LOCAL_SYNC_ORIGIN);
				Y.applyUpdate(alice, Y.encodeStateAsUpdate(bob), 'remote');
				history.undo();
				expect(text.toString()).toBe('Bob Alpha');
				history.redo();
				expect(text.toString()).toBe('Bob Alpha Alice');
			} finally {
				history.destroy();
			}
		} finally {
			alice.destroy();
			bob.destroy();
		}
	});

	it('undoes only local edits and preserves a peer edit on another shape', () => {
		const alice = new Y.Doc();
		const bob = new Y.Doc();
		try {
			const a = new Y.Map<string>();
			const b = new Y.Map<string>();
			a.set('text', 'Alpha');
			b.set('text', 'Beta');
			alice.getArray(YDOC_SLIDES_KEY).push([a, b]);
			Y.applyUpdate(bob, Y.encodeStateAsUpdate(alice));
			const history = createCollaborationHistory(alice, Y.UndoManager, LOCAL_SYNC_ORIGIN);
			try {
				alice.transact(() => a.set('text', 'Alpha Alice'), LOCAL_SYNC_ORIGIN);
				Y.applyUpdate(bob, Y.encodeStateAsUpdate(alice));
				const peerB = bob.getArray<Y.Map<string>>(YDOC_SLIDES_KEY).get(1);
				bob.transact(() => peerB.set('text', 'Beta Bob'), LOCAL_SYNC_ORIGIN);
				Y.applyUpdate(alice, Y.encodeStateAsUpdate(bob), 'remote');
				expect(history.getSnapshot().canUndo).toBe(true);
				history.undo();
				expect(a.get('text')).toBe('Alpha');
				expect(b.get('text')).toBe('Beta Bob');
				history.redo();
				expect(a.get('text')).toBe('Alpha Alice');
				expect(b.get('text')).toBe('Beta Bob');
			} finally {
				history.destroy();
			}
		} finally {
			alice.destroy();
			bob.destroy();
		}
	});

	it('keeps asset changes in the same undo step and respects explicit boundaries', () => {
		const doc = new Y.Doc();
		try {
			const shape = new Y.Map<string>();
			doc.getArray(YDOC_SLIDES_KEY).push([shape]);
			const assets = doc.getMap<string>(YDOC_ASSETS_KEY);
			const history = createCollaborationHistory(doc, Y.UndoManager, LOCAL_SYNC_ORIGIN);
			try {
				doc.transact(() => {
					shape.set('ref', 'image');
					assets.set('image', 'one');
				}, LOCAL_SYNC_ORIGIN);
				history.stopCapturing();
				doc.transact(() => assets.set('image', 'two'), LOCAL_SYNC_ORIGIN);
				history.undo();
				expect(assets.get('image')).toBe('one');
				history.undo();
				expect(shape.get('ref')).toBeUndefined();
				expect(assets.get('image')).toBeUndefined();
				expect(history.getSnapshot()).toEqual({ canUndo: false, canRedo: true });
			} finally {
				history.destroy();
			}
		} finally {
			doc.destroy();
		}
	});

	describe('with someone else in the room', () => {
		const factories = {
			createArray: () => new Y.Array(),
			createMap: () => new Y.Map(),
			createText: () => new Y.Text(),
		};
		const shape = (id: string, x: number) => ({
			id,
			type: 'shape' as const,
			x,
			y: 0,
			width: 10,
			height: 10,
		});
		type Slides = ReturnType<typeof readSlidesFromYDoc>;
		function pair(ids?: readonly [number, number]) {
			const [alice, bob] = [new Y.Doc(), new Y.Doc()];
			if (ids) [alice.clientID, bob.clientID] = ids;
			const slide = { id: 's1', slideNumber: 1, elements: [shape('a', 5), shape('b', 20)] };
			reconcileSlidesInYDoc([slide] as unknown as Slides, alice, factories);
			Y.applyUpdate(bob, Y.encodeStateAsUpdate(alice), 'remote');
			const history = createCollaborationHistory(
				alice,
				Y.UndoManager,
				LOCAL_SYNC_ORIGIN,
				factories,
			);
			const edit = (doc: Y.Doc, change: (slides: Slides) => void): void => {
				const slides = structuredClone(readSlidesFromYDoc(doc));
				change(slides);
				reconcileSlidesInYDoc(slides, doc, factories);
			};
			const sync = (): void => {
				Y.applyUpdate(bob, Y.encodeStateAsUpdate(alice), 'remote');
				Y.applyUpdate(alice, Y.encodeStateAsUpdate(bob), 'remote');
			};
			return { alice, bob, history, edit, sync };
		}

		it('undoes a grouping and keeps what they changed in its shapes', () => {
			const { alice, bob, history, edit, sync } = pair();
			edit(alice, ([slide]) => {
				const children = slide!.elements.map((item) => ({ ...item, x: item.x - 5 }));
				slide!.elements = [
					{ ...shape('g', 5), type: 'group', width: 25, children },
				] as unknown as typeof slide.elements;
			});
			sync();
			edit(bob, ([slide]) => {
				const [group] = slide!.elements as unknown as { children: { altText?: string }[] }[];
				group!.children[1]!.altText = 'theirs';
			});
			sync();
			history.undo();
			sync();
			for (const doc of [alice, bob]) {
				expect(readSlidesFromYDoc(doc)[0]!.elements).toMatchObject([
					{ id: 'a', x: 5 },
					{ id: 'b', x: 20, altText: 'theirs' },
				]);
			}
			history.redo();
			const [group] = readSlidesFromYDoc(alice)[0]!.elements as unknown as {
				children: object[];
			}[];
			expect(group!.children).toMatchObject([
				{ id: 'a', x: 0 },
				{ id: 'b', x: 15, altText: 'theirs' },
			]);
			history.destroy();
		});

		type Commented = { id: string; text: string }[];
		const say =
			(id: string, text = id) =>
			([slide]: Slides): void => {
				const list = ((slide!.comments ?? []) as unknown as Commented).filter(
					(item) => item.id !== id,
				);
				slide!.comments = [...list, { id, text }] as unknown as typeof slide.comments;
			};
		const said = (doc: Y.Doc): string[] =>
			((readSlidesFromYDoc(doc)[0]!.comments ?? []) as unknown as Commented)
				.map(({ id, text }) => `${id}:${text}`)
				.sort();

		it('undoes an edit that somebody else built on since, without a false notice', () => {
			const { alice, bob, history, edit, sync } = pair();
			edit(alice, say('first'));
			history.stopCapturing();
			edit(alice, say('second'));
			sync();
			edit(bob, say('theirs'));
			sync();
			history.undo();
			sync();
			for (const doc of [alice, bob]) {
				expect(said(doc)).toStrictEqual(['first:first', 'theirs:theirs']);
				expect(readSlidesFromYDoc(doc)[0]!.warnings).toBeUndefined();
			}
			history.redo();
			sync();
			for (const doc of [alice, bob]) {
				expect(said(doc)).toStrictEqual(['first:first', 'second:second', 'theirs:theirs']);
			}
			history.destroy();
		});

		it.each([
			[10, 11],
			[11, 10],
		])('undoes and redoes an edit while theirs is still on its way (ids %i, %i)', (...ids) => {
			const { alice, bob, history, edit, sync } = pair(ids as [number, number]);
			edit(alice, say('mine'));
			sync();
			edit(bob, say('theirs'));
			history.undo();
			sync();
			for (const doc of [alice, bob]) {
				expect(said(doc)).toStrictEqual(['theirs:theirs']);
			}
			history.redo();
			sync();
			for (const doc of [alice, bob]) {
				expect(said(doc)).toStrictEqual(['mine:mine', 'theirs:theirs']);
			}
			history.destroy();
		});

		it.each([
			[10, 11],
			[11, 10],
		] as const)(
			'undoing a shape move that also wrote the merged comments keeps them all (%i, %i)',
			(...ids) => {
				const { alice, bob, history, edit, sync } = pair(ids);
				edit(alice, say('mine'));
				edit(bob, say('theirs'));
				sync();
				history.stopCapturing();
				edit(alice, ([slide]) => {
					slide!.elements[0]!.x = 50;
				});
				sync();
				const xOf = (doc: Y.Doc) => readSlidesFromYDoc(doc)[0]!.elements[0]!.x;
				const expectBoth = (x: number, comments: string[]): void => {
					sync();
					for (const doc of [alice, bob]) {
						expect(xOf(doc)).toBe(x);
						expect(said(doc)).toStrictEqual(comments);
						expect(readSlidesFromYDoc(doc)[0]!.warnings).toBeUndefined();
					}
				};
				history.undo();
				expectBoth(5, ['mine:mine', 'theirs:theirs']);
				history.redo();
				expectBoth(50, ['mine:mine', 'theirs:theirs']);
				history.undo();
				history.undo();
				expectBoth(5, ['theirs:theirs']);
				history.redo();
				expectBoth(5, ['mine:mine', 'theirs:theirs']);
				history.destroy();
			},
		);

		it('leaves what an earlier editor wrote since as it is', () => {
			const { alice, bob, history, edit, sync } = pair();
			edit(alice, say('mine'));
			sync();
			const slide = bob.getArray<Y.Map<unknown>>(YDOC_SLIDES_KEY).get(0);
			// It sets the whole text and keeps no notes.
			slide.set('_cm', JSON.stringify([{ id: 'old', text: 'old' }]));
			sync();
			history.undo();
			sync();
			for (const doc of [alice, bob]) {
				expect(said(doc)).toStrictEqual(['old:old']);
			}
			history.destroy();
		});

		it('names its edits for the undo history in one entry, however many there are', () => {
			const { alice, history, edit } = pair();
			for (let index = 0; index < 200; index++) {
				history.stopCapturing();
				edit(alice, say('mine', `v${index}`));
				if (index % 3 === 0) history.undo();
			}
			expect(alice.getMap(YDOC_EDIT_STEPS_KEY).size).toBe(1);
			history.destroy();
		});

		it.each([1, 2, 3, 4, 5, 6, 7, 8])(
			'keeps every comment three people did not undo once, in any order of delivery (%i)',
			(seed) => {
				let state = seed * 7919;
				const random = (below: number): number => {
					state = (Math.imul(state, 1_103_515_245) + 12_345) >>> 0;
					return (state >>> 16) % below;
				};
				const { alice, bob, history, edit } = pair([10, 11]);
				const carol = new Y.Doc();
				carol.clientID = 12;
				Y.applyUpdate(carol, Y.encodeStateAsUpdate(alice), 'remote');
				const docs = [alice, bob, carol];
				const histories = [
					history,
					...[bob, carol].map((doc) =>
						createCollaborationHistory(doc, Y.UndoManager, LOCAL_SYNC_ORIGIN, factories),
					),
				];
				const send = (from: Y.Doc, to: Y.Doc): void =>
					Y.applyUpdate(to, Y.encodeStateAsUpdate(from, Y.encodeStateVector(to)), 'remote');
				const undoable: string[][] = [[], [], []];
				const redoable: string[][] = [[], [], []];
				for (let turn = 0; turn < 40; turn++) {
					const at = random(3);
					const pick = random(10);
					if (pick < 4) {
						send(docs[(at + 1 + random(2)) % 3]!, docs[at]!);
					} else if (pick < 6) {
						histories[at]!.undo();
						redoable[at]!.push(...undoable[at]!.splice(-1));
					} else if (pick < 7) {
						histories[at]!.redo();
						undoable[at]!.push(...redoable[at]!.splice(-1));
					} else {
						histories[at]!.stopCapturing();
						edit(docs[at]!, say(`w${turn}`));
						undoable[at]!.push(`w${turn}:w${turn}`);
						redoable[at] = [];
					}
				}
				for (const from of docs) docs.forEach((to) => to !== from && send(from, to));
				for (const from of docs) docs.forEach((to) => to !== from && send(from, to));
				for (const doc of docs) {
					expect(said(doc)).toStrictEqual(undoable.flat().sort());
				}
				histories.forEach((item) => item.destroy());
			},
		);

		it('undoes an edit made together with a move, and keeps their comment', () => {
			const { alice, bob, history, edit, sync } = pair();
			edit(alice, (slides) => {
				say('mine')(slides);
				slides[0]!.elements.reverse();
			});
			edit(bob, say('theirs'));
			sync();
			history.undo();
			sync();
			for (const doc of [alice, bob]) {
				expect(said(doc)).toStrictEqual(['theirs:theirs']);
				expect(readSlidesFromYDoc(doc)[0]!.elements.map(({ id }) => id)).toStrictEqual(['a', 'b']);
			}
			history.destroy();
		});

		it('undoes a comment written at the same moment as theirs, and only that', () => {
			const { alice, bob, history, edit, sync } = pair();
			const add =
				(id: string) =>
				([slide]: Slides): void => {
					slide!.comments = [...(slide!.comments ?? []), { id, text: id }];
				};
			edit(alice, add('mine'));
			edit(bob, add('theirs'));
			sync();
			expect(readSlidesFromYDoc(alice)[0]!.comments).toHaveLength(2);
			history.undo();
			sync();
			for (const doc of [alice, bob]) {
				expect(readSlidesFromYDoc(doc)[0]!.comments?.map((item) => item.id)).toStrictEqual([
					'theirs',
				]);
			}
			history.destroy();
		});
	});
});

describe('bindCollaborationHistory', () => {
	it('attaches a room history once yjs loads and detaches on release', async () => {
		const doc = new Y.Doc();
		const attach = vi.fn((history: unknown) => (history ? () => detach() : () => {}));
		const detach = vi.fn();
		const release = bindCollaborationHistory({ attachCollaboration: attach }, doc, async () => Y);
		await Promise.resolve();
		await Promise.resolve();
		expect(attach).toHaveBeenCalledTimes(1);
		release();
		expect(detach).toHaveBeenCalledTimes(1);
		doc.destroy();
	});

	it('does nothing when released before yjs resolves or without an UndoManager', async () => {
		const doc = new Y.Doc();
		const attach = vi.fn(() => () => {});
		bindCollaborationHistory({ attachCollaboration: attach }, doc, async () => ({}));
		const early = bindCollaborationHistory({ attachCollaboration: attach }, doc, async () => Y);
		early();
		await Promise.resolve();
		await Promise.resolve();
		expect(attach).not.toHaveBeenCalled();
		doc.destroy();
	});
});

describe('collaborationHistoryReady', () => {
	const base = { hasDoc: true, external: false, connected: true, synced: true, viewer: false };
	it('needs a writable, synchronized room unless the host owns the document', () => {
		expect(collaborationHistoryReady(base)).toBe(true);
		expect(collaborationHistoryReady({ ...base, synced: false })).toBe(false);
		expect(collaborationHistoryReady({ ...base, connected: false })).toBe(false);
		expect(collaborationHistoryReady({ ...base, viewer: true })).toBe(false);
		expect(collaborationHistoryReady({ ...base, hasDoc: false })).toBe(false);
		expect(
			collaborationHistoryReady({ ...base, external: true, connected: false, synced: false }),
		).toBe(true);
	});
});
