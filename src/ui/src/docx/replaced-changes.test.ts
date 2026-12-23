// @vitest-environment jsdom
// Who joins a room gets its document. What they had changed before is gone then, and they are told.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { undo } from 'prosemirror-history';
import type { EditorView } from 'prosemirror-view';
import {
	CHANGES_REPLACED_MESSAGE,
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { createDocument, saveDocx, type DocumentModel } from 'ooxml-core/docx';
import type { RecoveryEntry } from '../files/recovery-store';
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
const barOf = (editor: DocxEditorElement) => editor.shadowRoot!.querySelector('.dve-left-out');
const type = (editor: DocxEditorElement, text: string) =>
	viewOf(editor).dispatch(viewOf(editor).state.tr.insertText(text, 1));

type Hub = ReturnType<typeof createMemoryHub>;
function sessionIn(hub: Hub, name: string): CollabSession {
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
const saying = (text: string): DocumentModel => ({
	...createDocument(),
	blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text }] }],
});
const SOURCE = { documentId: 'source', initializeIfEmpty: true };
const share = (editor: DocxEditorElement, hub: Hub, name: string) =>
	editor.startYjsCollaboration(sessionIn(hub, name), SOURCE);

/** An editor with a file that says "one", and what it warns of. */
function mount() {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	editor.documentModel = saying('one');
	const warnings: string[] = [];
	editor.addEventListener('document-warning', ({ detail }) => warnings.push(detail));
	return { editor, warnings };
}
/** A room that somebody made of the file, and typed in. */
function madeRoom(typed = 'A') {
	const hub = createMemoryHub();
	const { editor, warnings } = mount();
	share(editor, hub, 'Ada');
	if (typed) type(editor, typed);
	expect(warnings).toEqual([]);
	return { hub, ada: editor };
}

describe('joining a room with changes that are not in it', () => {
	it('says so at once, in a bar', () => {
		const { hub } = madeRoom();
		const { editor, warnings } = mount();
		type(editor, 'X');
		share(editor, hub, 'Bob');
		expect(textOf(editor)).toBe('Aone');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
		expect(barOf(editor)).not.toBeNull();
	});

	it('leaves it to a host that says so itself', () => {
		const { hub } = madeRoom();
		const { editor } = mount();
		editor.addEventListener('document-warning', (event) => event.preventDefault());
		type(editor, 'X');
		share(editor, hub, 'Bob');
		expect(barOf(editor)).toBeNull();
	});

	it('says so for a change of the looks only, and for a recovered copy', async () => {
		const { hub } = madeRoom('');
		const { editor: bob, warnings: first } = mount();
		const { tr } = viewOf(bob).state;
		viewOf(bob).dispatch(tr.setNodeAttribute(0, 'align', 'center'));
		share(bob, hub, 'Bob');
		expect(first).toEqual([CHANGES_REPLACED_MESSAGE]);

		const { editor: eve, warnings: second } = mount();
		const bytes = await saveDocx(saying('Xone'));
		const entry: RecoveryEntry = { name: 'a.docx', bytes, savedAt: 1 };
		const { openBytes } = eve as unknown as {
			openBytes(...open: [Uint8Array, string, undefined, RecoveryEntry]): Promise<void>;
		};
		await openBytes.call(eve, bytes, 'a.docx', undefined, entry);
		expect(textOf(eve)).toBe('Xone');
		share(eve, hub, 'Eve');
		expect(second).toEqual([CHANGES_REPLACED_MESSAGE]);
	});
});

describe('joining a room says nothing', () => {
	it('to who changed nothing, or changed it back', () => {
		const { hub } = madeRoom();
		const { editor: bob, warnings: first } = mount();
		share(bob, hub, 'Bob');
		const { editor: eve, warnings: second } = mount();
		type(eve, 'X');
		const { state, dispatch } = viewOf(eve);
		expect(undo(state, dispatch)).toBe(true);
		share(eve, hub, 'Eve');
		expect([textOf(bob), textOf(eve)]).toEqual(['Aone', 'Aone']);
		expect([first, second]).toEqual([[], []]);
	});

	it('when the room has the same changes', () => {
		const { hub } = madeRoom('X');
		const { editor, warnings } = mount();
		type(editor, 'X');
		share(editor, hub, 'Bob');
		expect(warnings).toEqual([]);
	});
});

describe('joining a room again', () => {
	/** Ada and Bob in a room; Bob typed there and left it. */
	function left() {
		const { hub, ada } = madeRoom();
		const { editor: bob, warnings } = mount();
		share(bob, hub, 'Bob');
		type(bob, 'B');
		bob.stopCollaboration();
		type(ada, 'C');
		return { hub, bob, warnings };
	}

	it('says nothing, as the room has it all, until something changed outside', () => {
		const { hub, bob, warnings } = left();
		share(bob, hub, 'Bob');
		expect(textOf(bob)).toBe('CBAone');
		expect(warnings).toEqual([]);
		bob.stopCollaboration();
		type(bob, 'X');
		share(bob, hub, 'Bob');
		expect(textOf(bob)).toBe('CBAone');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
	});

	it('says so when it is another room of that name', () => {
		const { bob, warnings } = left();
		share(bob, madeRoom().hub, 'Bob');
		expect(textOf(bob)).toBe('Aone');
		expect(warnings).toEqual([CHANGES_REPLACED_MESSAGE]);
	});

	it.each([
		['nothing', undefined, []],
		['so', 'X', [CHANGES_REPLACED_MESSAGE]],
	])('after a failed start says %s to who typed %s since', (_says, typed, expected) => {
		const hub = createMemoryHub();
		const { editor, warnings } = mount();
		type(editor, 'A');
		runListAction(viewOf(editor), 'number', coreOf(editor).model);
		vi.spyOn(coreOf(editor).parts, 'render').mockImplementationOnce(() => {
			throw new Error('not drawn');
		});
		const session = sessionIn(hub, 'Ada');
		expect(() => editor.startYjsCollaboration(session, SOURCE)).toThrow('not drawn');
		if (typed) type(editor, typed);
		editor.startYjsCollaboration(session, SOURCE);
		expect(textOf(editor)).toBe('Aone');
		expect(warnings).toEqual(expected);
	});
});
