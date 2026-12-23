// @vitest-environment jsdom
// Joining or leaving a room where something throws: the editor always has a document it can go on
// with, and is in the room or is not.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import type * as Y from 'yjs';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { createDocument, resolveNumberingLevel, type DocumentModel } from 'ooxml-core/docx';
import { WordYjsLists } from 'ooxml-core/docx/shared-lists';
import type { EditorCore } from './editor-core';
import type { DocxEditorElement } from './index';
import './index';
import { runListAction } from './list-commands';

const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];
afterEach(() => {
	vi.restoreAllMocks();
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
const viewOf = (editor: DocxEditorElement): EditorView => coreOf(editor).view!;
const textOf = (editor: DocxEditorElement) => viewOf(editor).state.doc.textContent;
const type = (editor: DocxEditorElement, text: string) =>
	viewOf(editor).dispatch(viewOf(editor).state.tr.insertText(text, 1));

const saying = (text: string): DocumentModel => ({
	...createDocument(),
	blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text }] }],
});
function sessionIn(hub: ReturnType<typeof createMemoryHub>, name: string): CollabSession {
	const session = createCollabSession({
		roomId: 'word',
		provider: transportProvider({ transport: hub.createTransport('word') }),
		user: { name },
		heartbeatMs: 0,
		syncGraceMs: 0,
		teardown: false,
	});
	sessions.push(session);
	return session;
}
function mount(text: string) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	editor.documentModel = saying(text);
	const errors: string[] = [];
	editor.addEventListener('document-error', (event) => errors.push(event.detail.message));
	return { editor, errors };
}
const SOURCE = { documentId: 'source', initializeIfEmpty: true };

/** The editor is in no room, and does what one does that never was. */
function expectUsable(editor: DocxEditorElement, text: string) {
	expect(editor.collaborationState.active).toBe(false);
	expect(coreOf(editor).collab.active).toBe(false);
	expect(textOf(editor)).toBe(text);
	type(editor, '!');
	expect(textOf(editor)).toBe(`!${text}`);
	editor.stopCollaboration();
	expect(textOf(editor)).toBe(`!${text}`);
	editor.documentModel = saying('two');
	expect(textOf(editor)).toBe('two');
	editor.startYjsCollaboration(sessionIn(createMemoryHub(), 'Ada'), SOURCE);
	expect(editor.collaborationState.active).toBe(true);
	expect(textOf(editor)).toBe('two');
}

describe('joining a room', () => {
	it('is taken back when the lists of the room cannot be read', () => {
		const { editor } = mount('one');
		type(editor, 'X');
		const session = sessionIn(createMemoryHub(), 'Ada');
		// Something else has the name of the map with the lists: reading it as a map throws.
		session.doc.getArray('docx:lists');
		expect(() => editor.startYjsCollaboration(session, SOURCE)).toThrow();
		const { state, dispatch } = viewOf(editor);
		expect(undo(state, dispatch)).toBe(true);
		expectUsable(editor, 'one');
	});

	it('is taken back when the document cannot be drawn', () => {
		const { editor } = mount('one');
		type(editor, 'X');
		const { model } = coreOf(editor);
		vi.spyOn(coreOf(editor).parts, 'render').mockImplementationOnce(() => {
			throw new Error('not drawn');
		});
		const session = sessionIn(createMemoryHub(), 'Ada');
		expect(() => editor.startYjsCollaboration(session, SOURCE)).toThrow('not drawn');
		expect(coreOf(editor).model).toBe(model);
		const { state, dispatch } = viewOf(editor);
		expect(undo(state, dispatch)).toBe(true);
		expectUsable(editor, 'one');
	});

	it.each([
		['before the document is in the room', 'lists', true],
		['after the document is in the room', 'drawing', false],
	])('can be tried again in the same room when it failed %s', (_name, what, again) => {
		const hub = createMemoryHub();
		const { editor: ada } = mount('one');
		runListAction(viewOf(ada), 'number', coreOf(ada).model);
		const session = sessionIn(hub, 'Ada');
		const lists = session.doc.getMap('docx:lists');
		if (what === 'lists')
			vi.spyOn(WordYjsLists.prototype, 'publish').mockImplementationOnce(() => {
				throw new Error('failed');
			});
		else
			vi.spyOn(coreOf(ada).parts, 'render').mockImplementationOnce(() => {
				throw new Error('failed');
			});
		expect(() => ada.startYjsCollaboration(session, SOURCE)).toThrow('failed');
		expect(session.doc.getMap('docx:identity').has('documentId')).toBe(!again);
		// The room never has the text without its lists.
		expect(lists.size).toBe(again ? 0 : 1);
		ada.startYjsCollaboration(session, SOURCE);
		expect(coreOf(ada).collab.yjs!.created).toBe(again);
		const { editor: bob } = mount('one');
		bob.startYjsCollaboration(sessionIn(hub, 'Bob'), SOURCE);
		for (const editor of [ada, bob]) {
			const { numId } = viewOf(editor).state.doc.firstChild!.attrs;
			const { numberingCatalog } = coreOf(editor).model;
			expect(textOf(editor)).toBe('one');
			expect(resolveNumberingLevel(numberingCatalog!, String(numId), 0)?.lvlText).toBe('%1.');
		}
	});

	it('leaves nothing of it when it fails: no name in the room, and dialogs go on', () => {
		const { editor } = mount('one');
		const core = coreOf(editor);
		const session = sessionIn(createMemoryHub(), 'Ada');
		const before = session.awareness.getLocalState();
		const { loadGeneration, fileGeneration } = core;
		vi.spyOn(core.parts, 'render').mockImplementationOnce(() => {
			throw new Error('not drawn');
		});
		expect(() => editor.startYjsCollaboration(session, SOURCE)).toThrow('not drawn');
		expect(session.awareness.getLocalState()).toEqual(before);
		expect(core).toMatchObject({ loadGeneration, fileGeneration });
	});

	it('through the property says why it failed, and leaves the session of the host alone', async () => {
		const { editor, errors } = mount('one');
		const session = sessionIn(createMemoryHub(), 'Ada');
		session.doc.getArray('docx:lists');
		editor.collaboration = { session, intent: 'create' };
		await vi.waitFor(() => expect(errors).toHaveLength(1));
		expect(session.canWrite()).toBe(true);
		editor.collaboration = null;
		expectUsable(editor, 'one');
	});

	it('works where the room has values that JSON cannot hold', () => {
		const hub = createMemoryHub();
		const { editor: ada } = mount('one');
		const session = sessionIn(hub, 'Ada');
		ada.startYjsCollaboration(session, SOURCE);
		const { doc } = session;
		doc.transact(() => {
			const paragraph = doc.getXmlFragment('docx:body').get(0) as Y.XmlElement;
			const set = (name: string, value: unknown) => paragraph.setAttribute(name, value as string);
			set('spacingBeforeTwips', 5n);
			set('notKnown', { deep: [5n] });
			doc.getMap('docx:attributes').set('pageColor', 5n);
			doc.getMap('docx:attributes').set('notKnown', 5n);
			doc.getMap('docx:comments').set('c', { id: 'c', author: 'Eve', text: 'x', more: 5n });
			doc.getMap('docx:comments:resolved').set('c', 5n);
		});
		const { editor: bob, errors } = mount('one');
		bob.startYjsCollaboration(sessionIn(hub, 'Bob'), SOURCE);
		type(bob, 'X');
		for (const editor of [ada, bob]) {
			expect(textOf(editor)).toBe('Xone');
			const model = editor.documentModel!;
			expect(() => JSON.stringify(model)).not.toThrow();
			expect(model.blocks[0]).not.toHaveProperty('spacingBeforeTwips');
			expect(model.pageColor).toBeUndefined();
			expect(model.comments).toMatchObject([{ id: 'c', text: 'x', resolved: false }]);
		}
		bob.stopCollaboration();
		expect(errors).toEqual([]);
		expectUsable(bob, 'Xone');
	});
});

describe('leaving a room', () => {
	it('keeps the document that is shown when the room cannot be read any more', () => {
		const { editor, errors } = mount('one');
		editor.startYjsCollaboration(sessionIn(createMemoryHub(), 'Ada'), SOURCE);
		type(editor, 'X');
		vi.spyOn(coreOf(editor).collab.yjs!, 'state').mockImplementation(() => {
			throw new Error('not read');
		});
		editor.stopCollaboration();
		expect(errors).toEqual(['not read']);
		expectUsable(editor, 'Xone');
	});
});
