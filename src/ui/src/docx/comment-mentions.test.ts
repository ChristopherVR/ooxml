// @vitest-environment jsdom
// `@` in Word's comments pane: the directory the host gives as `customization.people`, a mention in
// a shared document, and in the file.
import { afterEach, expect, it, vi } from 'vitest';
import { TextSelection } from 'prosemirror-state';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { createDocument, loadDocx } from 'ooxml-core/docx';
import type { OfficeUiCommentsPane } from '../comments/comments-pane';
import { DocxEditorElement } from './index';
import type { EditorCore } from './editor-core';

const editors: DocxEditorElement[] = [];
const sessions: CollabSession[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
const paneOf = (editor: DocxEditorElement) =>
	coreOf(editor).shell.review!.commentsPanel.element as OfficeUiCommentsPane;

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = {
		...createDocument(),
		blocks: [{ type: 'paragraph', id: 'p', runs: [{ text: 'Shared text' }] }],
	};
	document.body.append(editor);
	editors.push(editor);
	return editor;
}

it('passes the directory on to the pane, and takes it away again', () => {
	const editor = mount();
	expect(paneOf(editor).people).toBeNull();
	const people = { search: vi.fn(() => []) };
	editor.customization = { people };
	expect(paneOf(editor).people).toBe(people);
	editor.customization = null;
	expect(paneOf(editor).people).toBeNull();
	expect(people.search).not.toHaveBeenCalled();
});

it('shares a mention with the others in the room and keeps it in the file', async () => {
	const hub = createMemoryHub();
	// Both are in the room before either editor joins it: a session alone has nobody to sync with.
	const room = [0, 1].map((index) => {
		const session = createCollabSession({
			roomId: 'mentions',
			provider: transportProvider({ transport: hub.createTransport('mentions') }),
			user: { name: `user ${index}` },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	});
	const [a, b] = room.map((session, index) => {
		const editor = mount();
		editor.startYjsCollaboration(session, {
			documentId: 'mentions-source',
			initializeIfEmpty: index === 0,
		});
		return editor;
	}) as [DocxEditorElement, DocxEditorElement];
	a.customization = {
		people: { search: () => [{ id: '1', displayName: 'Ada', email: 'ada@example.com' }] },
	};
	const view = coreOf(a).view!;
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 7)));
	coreOf(a).shell.review!.commentsPanel.open();
	const pane = paneOf(a);
	await pane.updateComplete;
	const box = pane.shadowRoot!.querySelector<HTMLTextAreaElement>('textarea.new')!;
	box.focus();
	const list = () => box.nextElementSibling!.querySelector<HTMLElement>('[role="listbox"]');
	await vi.waitFor(() => expect(list()).not.toBeNull());
	await vi.waitFor(() => expect(box.parentElement!.querySelector('.format')).not.toBeNull());
	box.value = 'Ask @a';
	box.setSelectionRange(6, 6);
	box.dispatchEvent(new InputEvent('input', { bubbles: true, composed: true }));
	await vi.waitFor(() => expect(list()!.childElementCount).toBe(1));
	(list()!.children[0] as HTMLElement).click();
	box.dispatchEvent(
		new KeyboardEvent('keydown', { key: 'Enter', ctrlKey: true, bubbles: true, cancelable: true }),
	);
	b.resyncCollaboration();
	for (const editor of [a, b]) {
		const { model } = await loadDocx(await editor.saveBytes());
		expect(model.comments).toHaveLength(1);
		expect(model.comments![0]).toMatchObject({
			text: 'Ask @Ada',
			displayRuns: [{ text: 'Ask ' }, { text: '@Ada', link: 'mailto:ada@example.com' }],
		});
	}
});
