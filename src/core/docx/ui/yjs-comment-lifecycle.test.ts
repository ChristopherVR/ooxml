// @vitest-environment jsdom
// In a Yjs room, comments follow their text as in a local document (comment-lifecycle.ts): a
// comment goes with the last of its text and comes back with an undo, a cut keeps it for the
// paste, and a paste of a whole range copies the comment, for every coauthor.
import { afterEach, describe, expect, it } from 'vitest';
import { Schema, type Slice } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from '../../collab/index';
import { commentLifecyclePlugin } from './comment-lifecycle';
import { commentPointNodeSpec } from './comment-point';
import { markSpecs } from './schema-marks';
import { WordYjsCollaboration } from './yjs-collaboration';

const schema = new Schema({
	nodes: {
		doc: { content: 'paragraph+' },
		paragraph: { content: 'inline*', toDOM: () => ['p', 0] },
		text: { group: 'inline' },
		commentPoint: commentPointNodeSpec,
	},
	marks: markSpecs,
});
const sessions: CollabSession[] = [];
const bindings: WordYjsCollaboration[] = [];
const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	for (const binding of bindings.splice(0)) binding.destroy();
	for (const session of sessions.splice(0)) session.destroy();
});

/** Two coauthors on "aaa bbb ccc", "bbb" commented by `c1` with one reply. */
function room(defer?: (commit: () => void) => void) {
	const hub = createMemoryHub();
	const comment = schema.marks.comment!.create({ ids: ['c1'] });
	const initial = schema.node('doc', null, [
		schema.node('paragraph', null, [
			schema.text('aaa '),
			schema.text('bbb', [comment]),
			schema.text(' ccc'),
		]),
	]);
	let serial = 0;
	const peers = [0, 1].map((index) =>
		createCollabSession({
			roomId: 'comment-lifecycle',
			provider: transportProvider({ transport: hub.createTransport('comment-lifecycle') }),
			user: { name: String(index) },
			heartbeatMs: 0,
			teardown: false,
		}),
	);
	sessions.push(...peers);
	const [a, b] = peers.map((session, index) => {
		const binding = new WordYjsCollaboration(session, initial, {
			documentId: 'source',
			initializeIfEmpty: index === 0,
			initialComments: [
				{ id: 'c1', author: 'Ada', text: 'Check this' },
				{ id: 'r1', parentId: 'c1', author: 'Bob', text: 'Agreed' },
			],
		});
		bindings.push(binding);
		const state = binding.state(schema);
		const store = binding.comments.threadStore((kind) => `${kind}-${index}-${++serial}`);
		if (defer && index === 0) {
			const commit = store.commit;
			store.commit = (next, previous) => defer(() => commit(next, previous));
		}
		const view = new EditorView(document.createElement('div'), {
			state: EditorState.create({
				doc: state.doc,
				plugins: [commentLifecyclePlugin(store), ...state.plugins],
			}),
		});
		views.push(view);
		return { binding, view };
	});
	return { a: a!, b: b! };
}
/** The edits made after the view takes a transaction. */
const settle = () => new Promise<void>((resolve) => queueMicrotask(resolve));
const ids = (binding: WordYjsCollaboration) => binding.comments.all().map((comment) => comment.id);
const at = (view: EditorView, text: string) =>
	1 + view.state.doc.child(0).textContent.indexOf(text);

describe('comments in a Yjs room', () => {
	it('undo restores the text and thread even when the view stalls past the capture interval', async () => {
		const pending: Array<() => void> = [];
		const { a, b } = room((commit) => pending.push(commit));
		const from = at(a.view, 'bbb');
		a.view.dispatch(a.view.state.tr.delete(from, from + 3));
		// Delay only the follow-up comment transaction beyond Yjs's 500 ms typing window.
		await new Promise((resolve) => setTimeout(resolve, 550));
		expect(pending).toHaveLength(1);
		pending[0]!();
		expect(ids(b.binding)).toEqual([]);
		expect(a.binding.undo()).toBe(true);
		for (const peer of [a, b]) {
			expect(peer.view.state.doc.textContent).toBe('aaa bbb ccc');
			expect(ids(peer.binding)).toEqual(['c1', 'r1']);
		}
		expect(a.binding.canUndo()).toBe(false);
	});

	it('deletes a comment and its replies with the last of its text, and undo brings them back', async () => {
		const { a, b } = room();
		const from = at(a.view, 'bbb');
		a.view.dispatch(a.view.state.tr.delete(from, from + 2));
		await settle();
		expect(ids(b.binding)).toEqual(['c1', 'r1']);
		// A pause: the next deletion is an undo step of its own.
		a.binding.stopCapturing();
		a.view.dispatch(a.view.state.tr.delete(from, from + 1));
		await settle();
		expect(ids(a.binding)).toEqual([]);
		expect(ids(b.binding)).toEqual([]);
		expect(a.binding.undo()).toBe(true);
		expect(b.view.state.doc.textContent).toBe('aaa b ccc');
		expect(ids(b.binding)).toEqual(['c1', 'r1']);
	});

	it('leaves a comment cut with its text, and copies one whose whole range is pasted', async () => {
		const { a, b } = room();
		const from = at(a.view, 'bbb');
		const whole: Slice = a.view.state.doc.slice(from, from + 3);
		const paste = (slice: Slice, pos: number) =>
			a.view.dispatch(
				a.view.state.tr
					.setSelection(TextSelection.create(a.view.state.doc, pos))
					.replaceSelection(slice)
					.setMeta('uiEvent', 'paste'),
			);
		paste(whole, a.view.state.doc.child(0).nodeSize - 1);
		await settle();
		const copies = b.binding.comments.all().filter((comment) => !['c1', 'r1'].includes(comment.id));
		expect(copies.map(({ author, text }) => `${author}: ${text}`)).toEqual([
			'Ada: Check this',
			'Bob: Agreed',
		]);
		const [copy] = copies;
		expect(copies[1]!.parentId).toBe(copy!.id);
		expect(b.view.state.doc.child(0).lastChild!.marks[0]!.attrs.ids).toEqual([copy!.id]);
		a.view.dispatch(a.view.state.tr.delete(from, from + 3).setMeta('uiEvent', 'cut'));
		await settle();
		expect(ids(b.binding)).toHaveLength(4);
	});
});
