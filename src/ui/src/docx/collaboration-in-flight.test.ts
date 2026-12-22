// @vitest-environment jsdom
// Editors in a step session where Ada changes something again while Bob's editor is about to put
// her earlier change back on a list of his own: everybody ends with what Ada did last.
import { afterEach, expect, it } from 'vitest';
import { createDocument, sectionsOf, type Paragraph } from 'ooxml-core/docx';
import {
	commentThreadsFromDoc,
	deleteComment,
	replyToComment,
	resolveComment,
	updateCommentThreads,
	type StepBatch,
} from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import { TextSelection } from 'prosemirror-state';
import { CollaborationAuthority, DocxEditorElement } from './index';
import { editorBindings } from './editor-commands';
import { modelToDoc } from './model-adapter';
import { insertNote } from './note-commands';
import { headerFooterTransaction } from './parts-story-writes';

const editors: DocxEditorElement[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
});
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;
const paragraph = (id: string, text: string): Paragraph => ({
	type: 'paragraph',
	id,
	runs: [{ text }],
});

function session() {
	const inboxes = new Map<DocxEditorElement, StepBatch[]>();
	const mount = () => {
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		document.body.append(editor);
		editors.push(editor);
		inboxes.set(editor, []);
		const base = createDocument();
		const reference = { text: '', noteReference: { kind: 'footnote' as const, id: '7' } };
		const model = {
			...base,
			blocks: [
				{
					...paragraph('p1', ''),
					runs: [{ text: 'First' }, { text: ' text', commentIds: ['a', 'b'] }, reference],
				},
			],
			comments: [
				{ id: 'a', author: 'Ada', text: 'A0' },
				{ id: 'b', author: 'Bob', text: 'B0' },
			],
			footnotes: [{ id: '7', blocks: [paragraph('n7', 'Shared')] }],
		};
		editor.documentModel = {
			...model,
			sections: [
				{
					...sectionsOf(model)[0]!,
					headers: { default: { partName: 'word/header1.xml', blocks: [paragraph('h', 'H')] } },
					footers: { default: { partName: 'word/footer1.xml', blocks: [paragraph('f', 'F')] } },
				},
			],
		};
		return editor;
	};
	const [ada, bob, cy] = [mount(), mount(), mount()];
	const authority = new CollaborationAuthority({
		sessionId: 'flight',
		doc: modelToDoc(ada.documentModel!),
	});
	for (const [index, editor] of [ada, bob, cy].entries())
		editor.startCollaboration({ sessionId: 'flight', clientId: `c${index}` });
	const send = (editor: DocxEditorElement) => {
		const pending = editor.getPendingCollaboration();
		const result = pending && authority.submit(pending);
		if (!result) return false;
		if (result.status === 'rejected') throw new Error(result.reason);
		// One sent again before it came back.
		if (result.status === 'duplicate') return false;
		for (const inbox of inboxes.values()) inbox.push(result.batch);
		return true;
	};
	const receive = (editor: DocxEditorElement) => {
		for (const batch of inboxes.get(editor)!.splice(0))
			expect(editor.receiveCollaboration(batch)).toBe('applied');
	};
	const settle = () => {
		for (let round = 0; round < 10; round++) {
			const sent = [ada, bob, cy].map((editor) => {
				const any = send(editor);
				for (const other of [ada, bob, cy]) receive(other);
				return any;
			});
			if (!sent.includes(true)) return;
		}
		throw new Error('The session never comes to rest');
	};
	return { ada, bob, cy, send, receive, settle };
}
type Editors = ReturnType<typeof session>;

const threads = (editor: DocxEditorElement) => commentThreadsFromDoc(viewOf(editor).state.doc)!;
const editComment = (editor: DocxEditorElement, id: string, text: string) =>
	updateCommentThreads(
		viewOf(editor),
		threads(editor).map((comment) => (comment.id === id ? { ...comment, text } : comment)),
	);
const undo = (editor: DocxEditorElement) => {
	const view = viewOf(editor);
	expect(editorBindings['Mod-z']!(view.state, view.dispatch, view)).toBe(true);
};
const addNote = (editor: DocxEditorElement, at: number) => {
	const view = viewOf(editor);
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
	insertNote(view, editor.documentModel!, 'footnote');
};
const story = (editor: DocxEditorElement, kind: 'headers' | 'footers', text: string) => {
	const view = viewOf(editor);
	const blocks = [paragraph('s', text)];
	view.dispatch(
		headerFooterTransaction(view.state, editor.documentModel!, kind, 'default', 0, blocks),
	);
};
const comments = (editor: DocxEditorElement) =>
	threads(editor).map(({ id, text, resolved }) => `${id} ${text}${resolved ? ' done' : ''}`);
/** The notes with a reference, and those without any. */
const notes = (editor: DocxEditorElement) => {
	const referred: string[] = [];
	viewOf(editor).state.doc.descendants((node) => {
		if (node.type.name === 'noteReference') referred.push(node.attrs.id);
	});
	const held = (JSON.parse(viewOf(editor).state.doc.attrs.noteParts).footnotes ?? []) as {
		id: string;
	}[];
	return {
		referred: referred.length,
		alone: held.filter(({ id }) => !referred.includes(id)).length,
	};
};
const stories = (editor: DocxEditorElement) =>
	(['headers', 'footers'] as const).map(
		(kind) =>
			(editor.documentModel!.sections![0]![kind]!.default!.blocks[0] as Paragraph).runs[0]!.text,
	);

const reply = (editor: DocxEditorElement) =>
	updateCommentThreads(
		viewOf(editor),
		replyToComment(threads(editor), 'a', 'Ada', 'answer', () => 'r'),
	);
const resolve = (editor: DocxEditorElement, resolved: boolean) =>
	updateCommentThreads(viewOf(editor), resolveComment(threads(editor), 'a', resolved));

const rows: [
	name: string,
	first: (people: Editors) => void,
	bob: (people: Editors) => void,
	again: (people: Editors) => void,
	shown: (editor: DocxEditorElement) => unknown,
	expected: unknown,
][] = [
	[
		'edits a comment again',
		({ ada }) => editComment(ada, 'a', 'A1'),
		({ bob }) => editComment(bob, 'b', 'B1'),
		({ ada }) => editComment(ada, 'a', 'A2'),
		comments,
		['a A2', 'b B1'],
	],
	[
		'undoes an edit of a comment',
		({ ada }) => editComment(ada, 'a', 'A1'),
		({ bob }) => editComment(bob, 'b', 'B1'),
		({ ada }) => undo(ada),
		comments,
		['a A0', 'b B1'],
	],
	[
		'deletes a reply',
		({ ada }) => reply(ada),
		({ bob }) => editComment(bob, 'b', 'B1'),
		({ ada }) => updateCommentThreads(viewOf(ada), deleteComment(threads(ada), 'r')),
		comments,
		['a A0', 'b B1'],
	],
	[
		'reopens a resolved comment',
		({ ada }) => resolve(ada, true),
		({ bob }) => editComment(bob, 'b', 'B1'),
		({ ada }) => resolve(ada, false),
		comments,
		['a A0', 'b B1'],
	],
	[
		'undoes a footnote',
		({ ada }) => addNote(ada, 2),
		({ bob }) => addNote(bob, 4),
		({ ada }) => undo(ada),
		notes,
		{ referred: 2, alone: 0 },
	],
	[
		'edits a header again',
		({ ada }) => story(ada, 'headers', 'H1'),
		({ bob }) => story(bob, 'footers', 'F1'),
		({ ada }) => story(ada, 'headers', 'H2'),
		stories,
		['H2', 'F1'],
	],
];

it.each(rows)('%s', (_name, first, other, again, shown, expected) => {
	const people = session();
	const { ada, bob, cy, send, receive, settle } = people;
	first(people);
	other(people);
	send(ada);
	send(bob);
	receive(bob);
	again(people);
	receive(ada);
	send(ada);
	settle();
	for (const editor of [ada, bob, cy]) {
		const value = shown(editor);
		expect(Array.isArray(value) && shown === comments ? [...value].sort() : value).toEqual(
			expected,
		);
	}
	expect(viewOf(ada).state.doc.toJSON()).toEqual(viewOf(cy).state.doc.toJSON());
});
