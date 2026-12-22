// @vitest-environment jsdom
// Two people who move the same text while apart leave it twice once they meet, each copy with the
// id it had. Both editors must give the second copy the same new id, keep all text, and save.
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { createDocument, loadDocx } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { wordYjsPluginKey } from 'ooxml-core/docx/ui';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocxEditorElement } from './index';
import './index';

// ProseMirror's focus() calls execCommand, which jsdom does not have: a drop then ends in an error
// before it changes the document.
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
});
afterAll(() => void Reflect.deleteProperty(document, 'execCommand'));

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

function room(
	names: readonly string[],
	ids: readonly number[],
	texts: readonly string[] = ['one', 'two', 'three', 'four'],
) {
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
			model.blocks = texts.map((text, at) => ({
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

/** Drops the paragraph `name` with its mark at the start of `target`, as the browser's drag does. */
function drop(view: EditorView, name: string, target: string, move: boolean) {
	const starts = new Map<string, number>();
	view.state.doc.forEach((node, pos) => starts.set(node.textContent, pos + 1));
	const from = starts.get(name)!;
	view.dispatch(
		view.state.tr.setSelection(TextSelection.create(view.state.doc, from, from + name.length + 2)),
	);
	view.dragging = { slice: view.state.selection.content(), move };
	// jsdom has no layout and no DragEvent.
	view.posAtCoords = () => ({ pos: starts.get(target)!, inside: -1, affinity: 0 });
	const event = new Event('drop', { bubbles: true, cancelable: true });
	Object.assign(event, { dataTransfer: { getData: () => '' }, ctrlKey: !move, altKey: !move });
	const before = view.state.doc;
	view.dom.dispatchEvent(event);
	expect(view.state.doc.eq(before)).toBe(false);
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

/** The moves of one paragraph by both, after which two have one id; a pasted one gets its own. */
const REPEATS = [
	'dragged, 1 to 0 and 1 to 3',
	'dragged, 1 to 3 and 1 to 3',
	'dragged, 0 to 2 and 0 to 3',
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
			expect(new Set(shown.map(({ id }) => id)).size < shown.length).toBe(
				REPEATS.some((repeat) => name.startsWith(repeat)),
			);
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
	it.each(CASES)('is kept with ids of its own and can be saved: %s', async (_name, move, ids) => {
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
		// Every paragraph is whole: none is lost, and none has letters of another.
		expect(new Set(now.map((each) => each.text))).toEqual(new Set(['one', 'two', 'three', 'four']));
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

const whole = (view: EditorView) => paragraphs(view).map(({ text }) => text);
const type = (view: EditorView, name: string, text: string) => {
	view.state.doc.forEach((node, pos) => {
		if (node.textContent === name)
			view.dispatch(view.state.tr.insertText(text, pos + 1 + node.content.size));
	});
};

describe('a paragraph one person drags', () => {
	it.each([
		[1, 0],
		[1, 3],
		[2, 0],
		[0, 2],
		[0, 3],
		[3, 1],
	])('leaves what another types in the others where it is: %i to %i', async (from, to) => {
		for (const ids of ORDERS)
			for (const name of ['one', 'two', 'three', 'four']) {
				if (name === ['one', 'two', 'three', 'four'][from]) continue;
				const { editors: all, leave, meet } = room(['Ada', 'Bob'], ids);
				const [ada, bob] = all.map(viewOf);
				await settle();
				leave();
				drag(ada!, from, to);
				const expected = whole(ada!).map((text) => (text === name ? `${text}!` : text));
				type(bob!, name, '!');
				await meet();
				expect(whole(ada!)).toEqual(expected);
				expect(whole(bob!)).toEqual(expected);
			}
	});

	it('goes back on undo and again on redo, and keeps what another typed', async () => {
		const { editors: all } = room(['Ada', 'Bob'], [1, 2]);
		const [ada, bob] = all.map(viewOf);
		await settle();
		drag(ada!, 1, 3);
		await settle();
		type(bob!, 'three', '!');
		await settle();
		const binding = wordYjsPluginKey.getState(ada!.state)!;
		binding.undo();
		await settle();
		for (const view of [ada!, bob!]) expect(whole(view)).toEqual(['one', 'two', 'three!', 'four']);
		binding.redo();
		await settle();
		for (const view of [ada!, bob!]) expect(whole(view)).toEqual(['one', 'three!', 'two', 'four']);
	});

	it('keeps the caret of another in the paragraph it is in', async () => {
		const { editors: all } = room(['Ada', 'Bob'], [1, 2]);
		const [ada, bob] = all.map(viewOf);
		await settle();
		const at = bob!.state.doc.child(0).nodeSize + bob!.state.doc.child(1).nodeSize + 3;
		bob!.dispatch(bob!.state.tr.setSelection(TextSelection.create(bob!.state.doc, at)));
		drag(ada!, 1, 3);
		await settle();
		expect(bob!.state.selection.$head.parent.textContent).toBe('three');
		expect(bob!.state.selection.$head.parentOffset).toBe(2);
	});

	it('is the one renewed when it is dropped as a drag drops it, with its paragraph mark', async () => {
		for (const [name, target, order] of [
			['two', 'four', ['one', 'three', 'two', 'four']],
			['three', 'one', ['three', 'one', 'two', 'four']],
		] as const)
			for (const typed of ['one', 'two', 'three', 'four']) {
				if (typed === name) continue;
				const { editors: all, leave, meet } = room(['Ada', 'Bob'], [1, 2]);
				const [ada, bob] = all.map(viewOf);
				await settle();
				const ids = new Map(paragraphs(ada!).map(({ id, text }) => [text, id]));
				leave();
				drop(ada!, name, target, true);
				expect(whole(ada!)).toEqual(order);
				expect(new Map(paragraphs(ada!).map(({ id, text }) => [text, id]))).toEqual(ids);
				const expected = whole(ada!).map((text) => (text === typed ? `${text}!` : text));
				type(bob!, typed, '!');
				await meet();
				expect(whole(ada!)).toEqual(expected);
				expect(whole(bob!)).toEqual(expected);
			}
	});

	it('goes back on undo when it is empty, and leaves no other', async () => {
		const { editors: all } = room(['Ada', 'Bob'], [1, 2], ['one', '', 'three', 'four']);
		const [ada, bob] = all.map(viewOf);
		await settle();
		drag(ada!, 1, 3);
		await settle();
		const binding = wordYjsPluginKey.getState(ada!.state)!;
		binding.undo();
		await settle();
		for (const view of [ada!, bob!]) expect(whole(view)).toEqual(['one', '', 'three', 'four']);
		binding.redo();
		await settle();
		for (const view of [ada!, bob!]) expect(whole(view)).toEqual(['one', 'three', '', 'four']);
	});

	it.each([
		['one goes', [2, 3, 0]],
		['one is added', [1, 2, 'new', 3, 0]],
		['one goes and one is added', [2, 'new', 3, 0]],
	] as [string, (number | string)[]][])(
		'leaves the others whole when in the same edit %s',
		async (_name, order) => {
			for (const name of ['three', 'four']) {
				const { editors: all, leave, meet } = room(['Ada', 'Bob'], [1, 2]);
				const [ada, bob] = all.map(viewOf);
				await settle();
				leave();
				const { doc, schema, tr } = ada!.state;
				const nodes = order.map((each) =>
					typeof each === 'number'
						? doc.child(each)
						: schema.nodes.paragraph!.create({ id: each }, schema.text(each)),
				);
				ada!.dispatch(tr.replaceWith(0, doc.content.size, nodes));
				const expected = whole(ada!).map((text) => (text === name ? `${text}!` : text));
				type(bob!, name, '!');
				await meet();
				expect(whole(ada!)).toEqual(expected);
				expect(whole(bob!)).toEqual(expected);
			}
		},
	);
});

describe('a paragraph one person copies', () => {
	const copies: [string, (view: EditorView) => void][] = [
		['by an edit', (view) => void view.dispatch(view.state.tr.insert(0, view.state.doc.child(2)))],
		['with Ctrl and a drag', (view) => drop(view, 'three', 'one', false)],
	];
	it.each(copies)('above itself %s leaves the source to the others', async (_name, copy) => {
		const { editors: all, leave, meet } = room(['Ada', 'Bob'], [1, 2]);
		const [ada, bob] = all.map(viewOf);
		await settle();
		const ids = paragraphs(bob!).map(({ id }) => id);
		leave();
		copy(ada!);
		type(bob!, 'three', '!');
		const at = paragraphs(bob!).findIndex(({ text }) => text === 'three!');
		let start = 1;
		for (let index = 0; index < at; index++) start += bob!.state.doc.child(index).nodeSize;
		bob!.dispatch(bob!.state.tr.setSelection(TextSelection.create(bob!.state.doc, start + 2)));
		await meet();
		for (const view of [ada!, bob!]) {
			const now = paragraphs(view);
			expect(now.map(({ text }) => text)).toEqual(['three', 'one', 'two', 'three!', 'four']);
			expect(now.slice(1).map(({ id }) => id)).toEqual(ids);
		}
		const { $head } = bob!.state.selection;
		expect([$head.parent.textContent, $head.parentOffset]).toEqual(['three!', 2]);
		wordYjsPluginKey.getState(bob!.state)!.undo();
		await settle();
		expect(paragraphs(ada!)[3]!.text).toBe('three');
	});
});
