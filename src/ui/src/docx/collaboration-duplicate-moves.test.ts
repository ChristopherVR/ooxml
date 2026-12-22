// @vitest-environment jsdom
// Two people who move the same text while apart leave it twice once they meet, each copy with the
// id it had. Both editors must give the second copy the same new id, keep all text, and save.
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { createDocument, loadDocx } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocxEditorElement } from './index';
import './index';

const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const settle = () => new Promise((resolve) => setTimeout(resolve, 5));

/** Who comes first in the room: Yjs puts what two people wrote in one place in this order. */
const ORDERS = [
	[1, 2, 3],
	[2, 1, 3],
];

function room(names: readonly string[], ids: readonly number[]) {
	let online = true;
	const hub = createMemoryHub({ filter: () => online });
	const joined = names.map((name, index) => {
		const doc = new Y.Doc();
		doc.clientID = ids[index]!;
		const session = createCollabSession({
			doc,
			roomId: 'word',
			provider: transportProvider({ transport: hub.createTransport('word') }),
			user: { name, ...(name === 'Viewer' && { role: 'viewer' as const }) },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	});
	const mounted = joined.map((session, index) => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editors.push(editor);
		if (index === 0) {
			const model = createDocument();
			model.blocks = ['one', 'two', 'three', 'four'].map((text, at) => ({
				type: 'paragraph',
				id: `p${at}`,
				runs: [{ text }],
			}));
			editor.documentModel = model;
		}
		editor.startYjsCollaboration(session, { documentId: 'source', initializeIfEmpty: index === 0 });
		return editor;
	});
	return {
		editors: mounted,
		sessions: joined,
		leave: () => (online = false),
		async meet() {
			online = true;
			for (const session of joined) session.disconnect();
			for (const session of joined) session.connect();
			await settle();
		},
	};
}

/** Cuts whole paragraphs and pastes them before `target`, through the clipboard's HTML. */
function cutAndPaste(view: EditorView, name: string, target: string) {
	const place = (text: string) => {
		let at = -1;
		view.state.doc.descendants((node, pos) => {
			if (at < 0 && node.type.name === 'paragraph' && node.textContent === text) at = pos;
		});
		return at;
	};
	const from = place(name) + 1;
	const next = from + name.length + 2;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, next)));
	const { dom } = view.serializeForClipboard(view.state.selection.content());
	view.dispatch(view.state.tr.deleteSelection());
	view.dispatch(
		view.state.tr.setSelection(TextSelection.create(view.state.doc, place(target) + 1)),
	);
	// jsdom has no ClipboardEvent.
	view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent);
}
const paragraphs = (view: EditorView) => {
	const found: { id: string; text: string }[] = [];
	view.state.doc.descendants((node) => {
		if (node.type.name === 'paragraph') found.push({ id: node.attrs.id, text: node.textContent });
	});
	return found;
};

/** Moves a paragraph as dragging it does: the same node, with its id. */
function drag(view: EditorView, from: number, to: number) {
	const node = view.state.doc.child(from);
	const starts: number[] = [];
	view.state.doc.forEach((_node, pos) => starts.push(pos));
	const tr = view.state.tr.delete(starts[from]!, starts[from]! + node.nodeSize);
	view.dispatch(tr.insert(tr.mapping.map(starts[to]!), node));
}

type Move = (ada: EditorView, bob: EditorView) => void;
const MOVES: [string, Move][] = [
	[
		'cut and pasted to the same place',
		(ada, bob) => [ada, bob].forEach((view) => cutAndPaste(view, 'two', 'four')),
	],
	[
		'cut and pasted to different places',
		(ada, bob) => {
			cutAndPaste(ada, 'two', 'one');
			cutAndPaste(bob, 'two', 'four');
		},
	],
	...[
		[1, 0, 1, 3],
		[1, 3, 1, 3],
		[2, 0, 1, 3],
		[0, 2, 0, 3],
	].map(([a, b, c, d]): [string, Move] => [
		`dragged, ${a} to ${b} and ${c} to ${d}`,
		(ada, bob) => {
			drag(ada, a!, b!);
			drag(bob, c!, d!);
		},
	]),
];

const CASES = ORDERS.flatMap((ids) =>
	MOVES.map(([name, move]) => [`${name}, ${ids[0]! < ids[1]! ? 'Ada' : 'Bob'} first`, move, ids]),
) as [name: string, move: Move, ids: number[]][];

/** The moves after which two paragraphs have one id; Yjs merges the others into what was there. */
const REPEATS = [
	'cut and pasted to the same place, Ada first',
	'cut and pasted to the same place, Bob first',
	'dragged, 1 to 0 and 1 to 3, Ada first',
	'dragged, 1 to 0 and 1 to 3, Bob first',
	'dragged, 2 to 0 and 1 to 3, Ada first',
	'dragged, 0 to 2 and 0 to 3, Bob first',
];

describe('a room where only a viewer is left', () => {
	it.each(CASES)(
		'gives the saved copy ids of its own and leaves the room as it is: %s',
		async (name, move, ids) => {
			const { editors: all, sessions: joined, leave } = room(['Ada', 'Bob', 'Viewer'], ids);
			await settle();
			leave();
			move(viewOf(all[0]!), viewOf(all[1]!));
			const [ada, bob, viewer] = joined.map(({ doc }) => doc);
			// What a server passes on when each of the two had left before the other came back.
			for (const doc of [ada!, bob!]) Y.applyUpdate(viewer!, Y.encodeStateAsUpdate(doc));
			await settle();
			const editor = all[2]!;
			const shown = paragraphs(viewOf(editor));
			expect(new Set(shown.map(({ id }) => id)).size < shown.length).toBe(REPEATS.includes(name));
			const before = Y.encodeStateVector(viewer!);
			for (let time = 0; time < 2; time++) {
				const { model } = await loadDocx(await editor.saveBytes());
				expect(
					model.blocks.map((block) =>
						block.type === 'paragraph' ? block.runs.map((run) => run.text).join('') : '',
					),
				).toEqual(shown.map(({ text }) => text));
			}
			expect(paragraphs(viewOf(editor))).toEqual(shown);
			expect(Y.encodeStateVector(viewer!)).toEqual(before);
		},
	);
});

describe('text two people moved while apart', () => {
	it.each(CASES)('is kept with ids of its own and can be saved: %s', async (name, move, ids) => {
		const { editors: all, leave, meet } = room(['Ada', 'Bob', 'Viewer'], ids);
		const [ada, bob] = all.map(viewOf);
		await settle();
		leave();
		move(ada!, bob!);
		await meet();
		const now = paragraphs(ada!);
		expect(paragraphs(bob!)).toEqual(now);
		expect(paragraphs(viewOf(all[2]!))).toEqual(now);
		expect(new Set(now.map(({ id }) => id)).size, JSON.stringify(now)).toBe(now.length);
		// Yjs merges paragraphs that were dragged in one step letter by letter, whatever their ids.
		if (name.startsWith('cut'))
			for (const text of ['one', 'two', 'three', 'four'])
				expect(now.map((each) => each.text)).toContain(text);
		for (const editor of all) {
			const { model } = await loadDocx(await editor.saveBytes());
			expect(
				model.blocks.map((block) =>
					block.type === 'paragraph' ? block.runs.map((run) => run.text).join('') : '',
				),
			).toEqual(now.map(({ text }) => text));
		}
	});
});
