// @vitest-environment jsdom
// Two people who edit offline and then meet: what each added is kept, and no id stands for two
// things. Both ways to share a document are covered, the Yjs room and the step session.
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import * as Y from 'yjs';
import { createDocument, saveDocx } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import {
	commentThreadsFromDoc,
	insertContentControl,
	toggleTrackChanges,
	updateCommentThreads,
	wordYjsPluginKey,
} from 'ooxml-core/docx/ui';
import type { EditorView } from 'prosemirror-view';
import { AllSelection, TextSelection } from 'prosemirror-state';
import { CollaborationAuthority, DocxEditorElement } from './index';
import { addBookmark } from './bookmark-commands';
import { addComment } from './comment-commands';
import { editorBindings } from './editor-commands';
import { loadPasteTools } from './paste-tools';
import { modelToDoc } from './model-adapter';
import { convertNotesInView, insertNote, type NoteKind } from './note-commands';
import { notesTransaction } from './parts-story-writes';
import { acceptAllChanges, rejectAllChanges } from './review-commands';

beforeAll(async () => void (await loadPasteTools()));

const editors: DocxEditorElement[] = [];
const sessions: CollabSession[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;

const note = (id: string, text: string) => ({
	id,
	blocks: [{ type: 'paragraph' as const, id: `fn${id}-p0`, runs: [{ text }] }],
});
function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	editor.documentModel = {
		...createDocument(),
		blocks: [
			{
				type: 'paragraph',
				id: 'p1',
				runs: [{ text: 'First' }, { text: '', noteReference: { kind: 'footnote', id: '1' } }],
			},
			{ type: 'paragraph', id: 'p2', runs: [{ text: 'Second' }] },
			{
				type: 'table',
				id: 't1',
				rows: [
					['one', 'two'].map((text) => ({
						paragraphs: [{ type: 'paragraph', id: text, runs: [{ text }] }],
					})),
				],
			},
		],
		footnotes: [note('1', 'Shared')],
	};
	return editor;
}

interface Pair {
	a: DocxEditorElement;
	b: DocxEditorElement;
	/** Delivers what both did while apart. */
	meet(): void;
	/** Both work offline again (a step session always does, between two `meet`s). */
	part(): void;
	/** A third one who joins now. */
	join(): DocxEditorElement;
}

function yjsPair(): Pair {
	let online = true;
	const hub = createMemoryHub({ filter: () => online });
	const enter = () => {
		// Which of two concurrent writes wins goes by these ids, random otherwise.
		const doc = new Y.Doc();
		doc.clientID = sessions.length + 1;
		const session = createCollabSession({
			doc,
			roomId: 'notes',
			provider: transportProvider({ transport: hub.createTransport('notes') }),
			user: { name: `user ${sessions.length}` },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	};
	const start = (session: CollabSession, first = false) => {
		const editor = mount();
		editor.startYjsCollaboration(session, { documentId: 'source', initializeIfEmpty: first });
		return editor;
	};
	// Each session is in step with the other once both have entered.
	const pair = [enter(), enter()] as const;
	const [a, b] = [start(pair[0], true), start(pair[1])];
	online = false;
	return {
		a,
		b,
		join: () => start(enter()),
		part: () => void (online = false),
		meet() {
			online = true;
			a.resyncCollaboration();
			b.resyncCollaboration();
		},
	};
}

function stepPair(): Pair {
	const [a, b] = [mount(), mount()];
	const authority = new CollaborationAuthority({
		sessionId: 'notes',
		doc: modelToDoc(a.documentModel!),
	});
	a.startCollaboration({ sessionId: 'notes', clientId: 'a' });
	b.startCollaboration({ sessionId: 'notes', clientId: 'b' });
	return {
		a,
		b,
		join: () => b,
		part: () => undefined,
		meet() {
			for (let round = 0; round < 4; round++)
				for (const sender of [a, b]) {
					const pending = sender.getPendingCollaboration();
					if (!pending) continue;
					const result = authority.submit(pending);
					if (result.status === 'rejected') throw new Error(result.reason);
					for (const editor of [a, b])
						expect(editor.receiveCollaboration(result.batch)).toBe('applied');
				}
		},
	};
}

function addNote(editor: DocxEditorElement, kind: NoteKind, at: number, text: string): string {
	const view = viewOf(editor);
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
	const { id } = insertNote(view, editor.documentModel!, kind);
	const blocks = [{ type: 'paragraph' as const, id: `${text}-p`, runs: [{ text }] }];
	view.dispatch(notesTransaction(view.state, editor.documentModel!, kind, new Map([[id, blocks]])));
	return id;
}

/** The notes of a saved file as its references show them, in document order. */
async function savedNotes(editor: DocxEditorElement, kind: NoteKind): Promise<string[]> {
	const zip = await JSZip.loadAsync(await editor.saveBytes());
	const body = await zip.file('word/document.xml')!.async('string');
	const part = await zip.file(`word/${kind}s.xml`)!.async('string');
	const ids = [...body.matchAll(new RegExp(`w:${kind}Reference[^>]* w:id="([^"]*)"`, 'g'))].map(
		(match) => match[1]!,
	);
	expect(new Set(ids).size).toBe(ids.length);
	for (const id of ids) expect(Number(id)).toBeLessThanOrEqual(32767);
	const stored = [...part.matchAll(new RegExp(`<w:${kind} [^>]*w:id="([^"]*)"`, 'g'))];
	expect(new Set(stored.map((match) => match[1])).size).toBe(stored.length);
	return ids.map((id) => {
		const start = part.search(new RegExp(`<w:${kind} [^>]*w:id="${id}"`));
		expect(start).toBeGreaterThan(-1);
		const xml = part.slice(start, part.indexOf(`</w:${kind}>`, start));
		return [...xml.matchAll(/<w:t[^>]*>([^<]*)</g)].map((match) => match[1]).join('');
	});
}

it.each([
	['at once', Number.MAX_SAFE_INTEGER, 'from Ada'],
	// The text of the note is undone first, and an empty note is left.
	['after its text', 0, ' '],
])('keep a note that someone else moved when its author undoes it %s', async (_, timeout, text) => {
	const { a, b, meet } = yjsPair();
	meet();
	const { undoManager } = wordYjsPluginKey.getState(viewOf(a).state) as unknown as {
		undoManager: Y.UndoManager;
	};
	undoManager.captureTimeout = timeout;
	const id = addNote(a, 'footnote', 10, 'from Ada');
	await Promise.resolve();
	const view = viewOf(b);
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'noteReference' && node.attrs.id === id) at = pos;
	});
	const moved = view.state.doc.slice(at, at + 1);
	view.dispatch(view.state.tr.delete(at, at + 1));
	view.dispatch(view.state.tr.replace(2, 2, moved));
	await Promise.resolve();
	while (editorBindings['Mod-z']!(viewOf(a).state, viewOf(a).dispatch, viewOf(a)));
	await Promise.resolve();
	for (const editor of [a, b])
		expect((await savedNotes(editor, 'footnote')).sort()).toEqual(['Shared', text].sort());
});

for (const [name, pair] of [
	['Yjs room', yjsPair],
	['step session', stepPair],
] as const)
	describe(`two people apart in a ${name}`, () => {
		for (const kind of ['footnote', 'endnote'] as const)
			it(`keep the ${kind} each added`, async () => {
				const { a, b, meet } = pair();
				addNote(a, kind, 2, 'from Ada');
				addNote(b, kind, 10, 'from Bob');
				meet();
				await Promise.resolve();
				const shared = kind === 'footnote' ? ['Shared'] : [];
				for (const editor of [a, b])
					expect((await savedNotes(editor, kind)).sort()).toEqual(
						[...shared, 'from Ada', 'from Bob'].sort(),
					);
				expect(viewOf(a).state.doc.attrs.noteParts).toBe(viewOf(b).state.doc.attrs.noteParts);
			});

		// Both ways round: which of two concurrent writes wins is the room's choice.
		it.each([0, 1])('keep a note edit beside a note added by the other (%i)', async (which) => {
			const { a, b, meet } = pair();
			addNote(which ? b : a, 'footnote', 10, 'from Ada');
			const editing = which ? a : b;
			const view = viewOf(editing);
			view.dispatch(
				notesTransaction(
					view.state,
					editing.documentModel!,
					'footnote',
					new Map([['1', note('1', 'Changed').blocks]]),
				),
			);
			meet();
			await Promise.resolve();
			for (const editor of [a, b])
				expect((await savedNotes(editor, 'footnote')).sort()).toEqual(['Changed', 'from Ada']);
		});

		const undoing = (editor: DocxEditorElement, key: 'Mod-z' | 'Mod-y') => {
			const view = viewOf(editor);
			return editorBindings[key]!(view.state, view.dispatch, view);
		};
		const change = (editor: DocxEditorElement, id: string, text: string) =>
			viewOf(editor).dispatch(
				notesTransaction(
					viewOf(editor).state,
					editor.documentModel!,
					'footnote',
					new Map([[id, note(id, text).blocks]]),
				),
			);
		const both = async ({ a, b, meet }: Pair, texts: string[]) => {
			meet();
			await Promise.resolve();
			for (const editor of [a, b])
				expect((await savedNotes(editor, 'footnote')).sort()).toEqual([...texts].sort());
			expect(viewOf(a).state.doc.attrs.noteParts).toBe(viewOf(b).state.doc.attrs.noteParts);
		};

		it.each([false, true])(
			"undo and redo their own notes beside the other's (at once: %s)",
			async (atOnce) => {
				const people = pair();
				const { a, b } = people;
				people.meet();
				addNote(a, 'footnote', 2, 'from Ada');
				if (!atOnce) await both(people, ['Shared', 'from Ada']);
				addNote(b, 'footnote', viewOf(b).state.doc.content.size - 20, 'from Bob');
				await both(people, ['Shared', 'from Ada', 'from Bob']);
				while (undoing(a, 'Mod-z'));
				await both(people, ['Shared', 'from Bob']);
				while (undoing(a, 'Mod-y'));
				await both(people, ['Shared', 'from Ada', 'from Bob']);
				while (undoing(b, 'Mod-z'));
				await both(people, ['Shared', 'from Ada']);
				while (undoing(a, 'Mod-z'));
				await both(people, ['Shared']);
				expect(JSON.parse(viewOf(a).state.doc.attrs.noteParts).footnotes).toHaveLength(1);
			},
		);

		it.each([false, true])(
			"undo and redo a note edit beside the other's (at once: %s)",
			async (atOnce) => {
				const people = pair();
				const { a, b } = people;
				people.meet();
				const id = addNote(b, 'footnote', viewOf(b).state.doc.content.size - 20, 'from Bob');
				await both(people, ['Shared', 'from Bob']);
				change(a, '1', 'Ada was here');
				if (!atOnce) await both(people, ['Ada was here', 'from Bob']);
				change(b, id, 'Bob again');
				await both(people, ['Ada was here', 'Bob again']);
				undoing(a, 'Mod-z');
				await both(people, ['Shared', 'Bob again']);
				change(b, id, 'Bob once more');
				await both(people, ['Shared', 'Bob once more']);
				undoing(a, 'Mod-y');
				await both(people, ['Ada was here', 'Bob once more']);
			},
		);

		it("leave the other's words in a note that both changed when undoing", async () => {
			const people = pair();
			people.meet();
			change(people.a, '1', 'by Ada');
			await both(people, ['by Ada']);
			change(people.b, '1', 'by Bob');
			await both(people, ['by Bob']);
			undoing(people.a, 'Mod-z');
			people.meet();
			await Promise.resolve();
			// Bob wrote his name over that of Ada; the rest was still hers.
			const [text] = await savedNotes(people.a, 'footnote');
			expect(['SharedBob', 'BobShared']).toContain(text);
			await both(people, [text!]);
		});

		it('see the notes and comments that text from another document brings', async () => {
			const people = pair();
			const { a, b, meet } = people;
			meet();
			const other = mount();
			other.documentModel = {
				...other.documentModel!,
				blocks: [
					{
						type: 'paragraph',
						id: 'o1',
						runs: [
							{ text: 'Brought' },
							{ text: '', noteReference: { kind: 'footnote', id: '1' } },
							{ text: ' here', commentIds: ['0'] },
						],
					},
				],
				footnotes: [note('1', 'Elsewhere')],
				comments: [{ id: '0', author: 'Eve', text: 'from Eve' }],
			};
			const from = viewOf(other);
			from.dispatch(from.state.tr.setSelection(new AllSelection(from.state.doc)));
			const { dom } = from.serializeForClipboard(from.state.selection.content());
			const paste = (editor: DocxEditorElement) => {
				const view = viewOf(editor);
				const at = view.state.doc.firstChild!.nodeSize + 3;
				view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
				view.pasteHTML(dom.innerHTML, new Event('paste') as ClipboardEvent);
			};
			paste(a);
			paste(b);
			await both(people, ['Shared', 'Elsewhere', 'Elsewhere']);
			for (const editor of [a, b]) {
				const zip = await JSZip.loadAsync(await editor.saveBytes());
				const comments = await zip.file('word/comments.xml')!.async('string');
				expect(comments.match(/from Eve/g)).toHaveLength(2);
			}
			while (undoing(a, 'Mod-z'));
			await both(people, ['Shared', 'Elsewhere']);
		});

		it('keep their own comments, bookmarks and content controls', async () => {
			const { a, b, meet } = pair();
			for (const [editor, author, at] of [
				[a, 'Ada', 2],
				[b, 'Bob', 10],
			] as const) {
				const view = viewOf(editor);
				const select = () =>
					view.dispatch(
						view.state.tr.setSelection(TextSelection.create(view.state.doc, at, at + 2)),
					);
				select();
				const room = wordYjsPluginKey.getState(view.state)?.comments;
				const id = () => `c-${author}`;
				expect(
					room
						? room.add(view, author, `by ${author}`, id)
						: addComment(view, author, `by ${author}`, id),
				).toBeTruthy();
				select();
				addBookmark(view, `Mark_${author}`);
				view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at + 3)));
				const tr = insertContentControl(view.state, 'text');
				expect(tr).toBeTruthy();
				view.dispatch(tr!);
			}
			meet();
			await Promise.resolve();
			for (const editor of [a, b]) {
				const zip = await JSZip.loadAsync(await editor.saveBytes());
				const xml = await zip.file('word/document.xml')!.async('string');
				const marks = [...xml.matchAll(/<w:bookmarkStart[^>]*w:id="([^"]*)"/g)].map((m) => m[1]);
				expect(xml).toContain('Mark_Ada');
				expect(xml).toContain('Mark_Bob');
				expect(new Set(marks).size).toBe(marks.length);
				const controls = [...xml.matchAll(/<w:sdtPr>.*?<w:id w:val="([^"]*)"/g)].map((m) => m[1]);
				expect(controls).toHaveLength(2);
				expect(new Set(controls).size).toBe(2);
				const comments = await zip.file('word/comments.xml')!.async('string');
				for (const author of ['Ada', 'Bob']) expect(comments).toContain(`by ${author}`);
			}
		});
	});

describe('a step session', () => {
	it("undoes a resolved comment and keeps the other's comment", () => {
		const { a, b, meet } = stepPair();
		const comments = (editor: DocxEditorElement) =>
			(commentThreadsFromDoc(viewOf(editor).state.doc) ?? []).map(
				({ id, resolved }) => `${id}${resolved ? ' resolved' : ''}`,
			);
		const add = (editor: DocxEditorElement, id: string, at: number) => {
			const view = viewOf(editor);
			view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at, at + 2)));
			addComment(view, id, 'text', () => id);
		};
		add(a, 'ada', 2);
		meet();
		const view = viewOf(a);
		updateCommentThreads(
			view,
			commentThreadsFromDoc(view.state.doc)!.map((item) => ({ ...item, resolved: true })),
		);
		meet();
		add(b, 'bob', 10);
		meet();
		editorBindings['Mod-z']!(view.state, view.dispatch, view);
		meet();
		for (const editor of [a, b]) expect(comments(editor)).toEqual(['ada', 'bob']);
	});

	it.each([
		'{"footnotes":[null]}',
		'{"footnotes":5}',
		'[5]',
		'null',
		'{',
		'{"footnotes":[{"id":"1","blocks":[5]}]}',
	])('takes malformed notes of a peer without failing: %s', async (value) => {
		for (const unsent of [false, true]) {
			const { a } = stepPair();
			if (unsent) addNote(a, 'footnote', 2, 'from Ada');
			expect(
				a.receiveCollaboration({
					protocol: 1,
					sessionId: 'notes',
					batchId: '1',
					version: 0,
					clientId: 'mallory',
					steps: [{ stepType: 'docAttr', attr: 'noteParts', value }],
				}),
			).toBe('applied');
			expect(a.documentModel).toBeTruthy();
			await a.saveBytes();
			const view = viewOf(a);
			while (editorBindings['Mod-z']!(view.state, view.dispatch, view));
			addNote(a, 'footnote', 2, 'after');
			expect(a.documentModel!.footnotes!.length).toBeGreaterThan(0);
		}
	});
});

describe('notes in a Yjs room', () => {
	it('undoes only the note this person added', async () => {
		const { a, b, meet } = yjsPair();
		addNote(a, 'footnote', 2, 'from Ada');
		addNote(b, 'footnote', 10, 'from Bob');
		meet();
		await Promise.resolve();
		const view = viewOf(a);
		while (editorBindings['Mod-z']!(view.state, view.dispatch, view));
		await Promise.resolve();
		for (const editor of [a, b])
			expect((await savedNotes(editor, 'footnote')).sort()).toEqual(['Shared', 'from Bob']);
	});

	it('takes the notes of an editor that writes the attribute only, and gives it ours', async () => {
		const { a, b, meet, join } = yjsPair();
		addNote(a, 'footnote', 2, 'from Ada');
		meet();
		// What an older editor does: one attribute with the whole list it knew.
		const attributes = sessions[1]!.doc.getMap('docx:attributes');
		const parts = JSON.parse(String(attributes.get('noteParts')));
		parts.footnotes = [note('1', 'Older edit'), note('2', 'Older note')];
		attributes.set('noteParts', JSON.stringify(parts));
		await Promise.resolve();
		await Promise.resolve();
		const texts = (value: unknown) =>
			(JSON.parse(String(value)).footnotes as ReturnType<typeof note>[])
				.map((item) => item.blocks[0]!.runs.map((run) => run.text).join(''))
				.sort();
		const all = ['Older edit', 'Older note', 'from Ada'];
		expect(texts(attributes.get('noteParts'))).toEqual(all);
		for (const editor of [a, b, join()])
			expect(texts(viewOf(editor).state.doc.attrs.noteParts)).toEqual(all);
	});

	/** What the document's attribute, the room's records and the body's references name, in step. */
	function inStep(session: CollabSession, ...peers: DocxEditorElement[]): string[] {
		const attribute = session.doc.getMap('docx:attributes').get('noteParts');
		const listed = (JSON.parse(String(attribute)).footnotes as { id: string }[]).map(
			(item) => item.id,
		);
		for (const { doc } of sessions)
			expect([...doc.getMap('docx:notes').keys()].sort()).toEqual(
				listed.filter((id) => id !== '1').map((id) => `footnotes:${id}`),
			);
		for (const editor of peers) {
			const { doc } = viewOf(editor).state;
			expect(doc.attrs.noteParts).toBe(attribute);
			const referenced: string[] = [];
			doc.descendants((node) => {
				if (node.type.name === 'noteReference') referenced.push(String(node.attrs.id));
			});
			expect(referenced.sort()).toEqual([...listed].sort());
		}
		return listed;
	}

	it('keeps records, attribute and references in step over undo and redo', () => {
		const { a, b, meet } = yjsPair();
		meet();
		const [session] = sessions;
		const view = viewOf(a);
		const run = (key: 'Mod-z' | 'Mod-y') =>
			expect(editorBindings[key]!(view.state, view.dispatch, view)).toBe(true);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)));
		const { id } = insertNote(view, a.documentModel!, 'footnote');
		expect(inStep(session!, a, b)).toEqual(['1', id]);
		run('Mod-z');
		expect(inStep(session!, a, b)).toEqual(['1']);
		run('Mod-y');
		expect(inStep(session!, a, b)).toEqual(['1', id]);
		// A deleted reference leaves its note in the part, as in a document of one person.
		wordYjsPluginKey.getState(view.state)!.stopCapturing();
		view.dispatch(view.state.tr.delete(2, 3));
		expect(viewOf(b).state.doc.attrs.noteParts).toBe(view.state.doc.attrs.noteParts);
		run('Mod-z');
		expect(inStep(session!, a, b)).toEqual(['1', id]);
	});

	it('undoes a note with its reference, however long the two took to write', () => {
		const { a, b, meet } = yjsPair();
		meet();
		const view = viewOf(a);
		const { undoManager } = wordYjsPluginKey.getState(view.state) as unknown as {
			undoManager: Y.UndoManager;
		};
		undoManager.captureTimeout = 0;
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 2)));
		insertNote(view, a.documentModel!, 'footnote');
		expect(editorBindings['Mod-z']!(view.state, view.dispatch, view)).toBe(true);
		expect(inStep(sessions[0]!, a, b)).toEqual(['1']);
	});

	it.each([{ footnotes: 5 }, { footnotes: [null] }])(
		'opens and follows a room whose notes are %j',
		async (parts) => {
			const { a, b, meet, join } = yjsPair();
			addNote(a, 'footnote', 2, 'from Ada');
			meet();
			const attributes = sessions[1]!.doc.getMap('docx:attributes');
			attributes.set('noteParts', JSON.stringify(parts));
			await Promise.resolve();
			// Whoever has the notes puts back those that the text still refers to.
			for (const editor of [a, b, join()])
				expect((await savedNotes(editor, 'footnote')).sort()).toEqual(['Shared', 'from Ada']);
		},
	);

	it.each([0, 1])('undoes a note edit after the other added a note (%i)', async (which) => {
		const { a, b, meet } = yjsPair();
		const [editing, adding] = which ? [a, b] : [b, a];
		const view = viewOf(editing);
		view.dispatch(
			notesTransaction(
				view.state,
				editing.documentModel!,
				'footnote',
				new Map([['1', note('1', 'Changed').blocks]]),
			),
		);
		addNote(adding, 'footnote', 10, 'added');
		meet();
		await Promise.resolve();
		expect(editorBindings['Mod-z']!(view.state, view.dispatch, view)).toBe(true);
		await Promise.resolve();
		for (const editor of [a, b])
			expect((await savedNotes(editor, 'footnote')).sort()).toEqual(['Shared', 'added']);
		expect(view.state.doc.attrs.noteParts).toBe(viewOf(adding).state.doc.attrs.noteParts);
	});

	it('does not bring back a note that an older editor deleted', async () => {
		const { a, b, meet } = yjsPair();
		const id = addNote(a, 'footnote', 2, 'from Ada');
		meet();
		// Such an editor takes the reference out of the body and the note out of the attribute.
		const { doc } = sessions[1]!;
		const attributes = doc.getMap('docx:attributes');
		const parts = JSON.parse(String(attributes.get('noteParts')));
		parts.footnotes = parts.footnotes.filter((item: { id: string }) => item.id !== id);
		doc.transact(() => {
			const paragraph = doc.getXmlFragment('docx:body').get(0) as Y.XmlElement;
			const at = paragraph
				.toArray()
				.findIndex((child) => child instanceof Y.XmlElement && child.getAttribute('id') === id);
			expect(at).toBeGreaterThan(-1);
			paragraph.delete(at, 1);
			attributes.set('noteParts', JSON.stringify(parts));
		});
		await Promise.resolve();
		for (const editor of [a, b]) {
			expect(editor.documentModel!.footnotes!.map((item) => item.id)).toEqual(['1']);
			expect(await savedNotes(editor, 'footnote')).toEqual(['Shared']);
		}
	});

	// A released editor knows the attribute and the body only and writes ids as they are, so what
	// it would save is valid when both hold ids Word accepts: `saveDocx` then renumbers nothing.
	it('holds notes that an older editor can save', async () => {
		const { a, b, meet } = yjsPair();
		const added = [
			addNote(a, 'footnote', 2, 'from Ada'),
			addNote(b, 'footnote', 10, 'from Bob'),
			addNote(b, 'endnote', 11, 'end'),
		];
		meet();
		await Promise.resolve();
		for (const id of added) {
			expect(Number(id)).toBeGreaterThan(1);
			expect(Number(id)).toBeLessThanOrEqual(32767);
		}
		const attributes = sessions[0]!.doc.getMap('docx:attributes');
		const older = {
			...createDocument(),
			...JSON.parse(String(attributes.get('noteParts'))),
			blocks: a.documentModel!.blocks,
		};
		const zip = await JSZip.loadAsync(await saveDocx(older));
		const xml = await zip.file('word/document.xml')!.async('string');
		const part = await zip.file('word/footnotes.xml')!.async('string');
		const written = [...xml.matchAll(/w:footnoteReference[^>]* w:id="(\d+)"/g)].map((m) => m[1]);
		expect(written.sort()).toEqual(['1', added[0], added[1]].sort());
		for (const id of written) expect(part.split(`w:id="${id}"`)).toHaveLength(2);
	});

	/** Positions of the references to `id`, and of the text `text`. */
	const placeOf = (view: EditorView, id: string) => {
		let at = -1;
		view.state.doc.descendants((node, pos) => {
			if (node.type.name === 'noteReference' && node.attrs.id === id) at = pos;
		});
		return at;
	};
	const textAt = (view: EditorView, text: string) => {
		let at = -1;
		view.state.doc.descendants((node, pos) => {
			if (node.isText && node.text!.includes(text)) at = pos + node.text!.indexOf(text);
		});
		expect(at).toBeGreaterThan(-1);
		return at;
	};
	const press = (view: EditorView, key: 'Mod-z' | 'Mod-y') =>
		expect(editorBindings[key]!(view.state, view.dispatch, view)).toBe(true);
	const cut = (view: EditorView, id: string) => {
		const at = placeOf(view, id);
		const slice = view.state.doc.slice(at, at + 1);
		const html = view.serializeForClipboard(slice).dom.innerHTML;
		wordYjsPluginKey.getState(view.state)!.stopCapturing();
		view.dispatch(view.state.tr.delete(at, at + 1).setMeta('uiEvent', 'cut'));
		wordYjsPluginKey.getState(view.state)!.stopCapturing();
		return html;
	};
	const paste = (view: EditorView, html: string, at: number) => {
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
		expect(view.pasteHTML(html, new Event('paste') as ClipboardEvent)).toBe(true);
	};
	const track = (view: EditorView) => toggleTrackChanges(view.state, view.dispatch);

	// What one person does to a note while the other adds one: `before` the other's note arrives and
	// `after` it. Each has to end with the note beside its reference, at both and in the file.
	const moves: Record<
		string,
		{ before(view: EditorView, id: string): unknown; after(view: EditorView, done: never): void }
	> = {
		'cut and pasted': {
			before: cut,
			after: (view, html) => paste(view, html, textAt(view, 'cond') + 2),
		},
		'cut from a table cell and pasted in another': {
			before(view, id) {
				paste(view, cut(view, id), textAt(view, 'one') + 1);
				return cut(view, id);
			},
			after: (view, html) => paste(view, html, textAt(view, 'two') + 1),
		},
		'deleted and brought back by undo': {
			before: cut,
			after(view) {
				press(view, 'Mod-z');
				press(view, 'Mod-y');
				press(view, 'Mod-z');
			},
		},
		dragged: {
			before: (_view, id) => id,
			after(view, id) {
				const at = placeOf(view, id);
				const { tr } = view.state;
				const node = tr.doc.nodeAt(at)!;
				tr.delete(at, at + 1);
				view.dispatch(tr.insert(tr.mapping.map(textAt(view, 'two') + 1), node));
			},
		},
		'deleted as a tracked change that is rejected': {
			before(view, id) {
				track(view);
				cut(view, id);
			},
			after: (view) => void rejectAllChanges(view),
		},
	};
	for (const [how, { before, after }] of Object.entries(moves))
		it.each([0, 1])(`keeps a note that is ${how} while the other adds one (%i)`, async (which) => {
			const { a, b, meet } = yjsPair();
			const [moving, adding] = which ? [b, a] : [a, b];
			// The other has not seen the note when adding one.
			const id = addNote(moving, 'footnote', 3, 'moved');
			const done = before(viewOf(moving), id);
			addNote(adding, 'footnote', textAt(viewOf(adding), 'Second') + 1, 'added');
			meet();
			await Promise.resolve();
			after(viewOf(moving), done as never);
			// At once, and again when both have settled.
			expect((await savedNotes(moving, 'footnote')).sort()).toEqual(['Shared', 'added', 'moved']);
			for (const editor of [a, b])
				expect((await savedNotes(editor, 'footnote')).sort()).toEqual(['Shared', 'added', 'moved']);
			expect(viewOf(a).state.doc.attrs.noteParts).toBe(viewOf(b).state.doc.attrs.noteParts);
		});

	it('lets a note go with its tracked deletion, and keeps the one added meanwhile', async () => {
		const { a, b, meet, part } = yjsPair();
		const id = addNote(a, 'footnote', 3, 'moved');
		meet();
		await Promise.resolve();
		part();
		track(viewOf(a));
		cut(viewOf(a), id);
		addNote(b, 'footnote', textAt(viewOf(b), 'Second') + 1, 'added');
		meet();
		await Promise.resolve();
		acceptAllChanges(viewOf(a));
		for (const editor of [a, b])
			expect((await savedNotes(editor, 'footnote')).sort()).toEqual(['Shared', 'added']);
	});

	it('gives converted notes ids of their own', async () => {
		const { a, b, meet } = yjsPair();
		addNote(a, 'endnote', 10, 'from Ada');
		const view = viewOf(b);
		convertNotesInView(view, b.documentModel!, 'footnotesToEndnotes');
		meet();
		await Promise.resolve();
		for (const editor of [a, b])
			expect((await savedNotes(editor, 'endnote')).sort()).toEqual(['Shared', 'from Ada']);
	});
});

it('counts note ids on in a document of one person', () => {
	const editor = mount();
	expect(addNote(editor, 'footnote', 2, 'Next')).toBe('2');
});
