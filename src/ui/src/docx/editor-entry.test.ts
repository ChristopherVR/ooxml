// @vitest-environment jsdom
// @vitest-fresh-modules: this file checks `ooxml-ui/docx/editor` before anything has loaded the
// collaboration stack, which `ooxml-ui/docx` (imported by most other files) provides at once.
import { afterEach, describe, expect, it } from 'vitest';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import type { EditorView } from 'prosemirror-view';
import type { DocxCollaborationState } from './collaboration-types';
import { docxCollaborationReady } from './collaboration-loader';
import { DocxEditorElement, prepareDocxCollaboration, registerDocxEditor } from './editor';

registerDocxEditor();
const wait = (ms = 20) => new Promise<void>((resolve) => setTimeout(resolve, ms));
const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];

afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	return editor;
}
const viewOf = (editor: DocxEditorElement) => (editor as unknown as { view: EditorView }).view;

function hostSession(hub: ReturnType<typeof createMemoryHub>, name: string) {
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

describe('ooxml-ui/docx/editor', () => {
	it('loads the collaboration stack only when a document is shared', async () => {
		const hub = createMemoryHub();
		const a = mount();
		expect(docxCollaborationReady()).toBe(false);
		// The synchronous start says what to do instead of failing obscurely.
		expect(() => a.startCollaboration({ clientId: 'a', version: 0 } as never)).toThrow(
			/prepareDocxCollaboration/,
		);
		expect(a.collaborationState.active).toBe(false);

		// The `collaboration` property loads the stack itself, then joins; a room left while it
		// loads is not joined.
		const left = mount();
		left.collaboration = { session: hostSession(createMemoryHub(), 'Eve'), intent: 'create' };
		left.collaboration = null;
		const states: DocxCollaborationState[] = [];
		a.addEventListener('collaboration-change', (event) => states.push(event.detail));
		a.collaboration = { session: hostSession(hub, 'Ada'), intent: 'create' };
		expect(states).toEqual([]);
		for (let i = 0; i < 100 && !a.collaborationState.active; i++) await wait();
		expect(docxCollaborationReady()).toBe(true);
		expect(a.collaborationState.active).toBe(true);
		expect(states.at(-1)?.active).toBe(true);
		expect(left.collaborationState.active).toBe(false);
		viewOf(a).dispatch(viewOf(a).state.tr.insertText('hello', 1));

		// Prepared, the synchronous start works as it does with `ooxml-ui/docx`.
		await prepareDocxCollaboration();
		const b = mount();
		const session = hostSession(hub, 'Bob');
		for (let i = 0; i < 100 && !session.synced; i++) await wait();
		b.startYjsCollaboration(session, { documentId: 'word' });
		await wait();
		expect(viewOf(b).state.doc.textContent).toBe('hello');
	});
});
