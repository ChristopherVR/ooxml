// @vitest-environment jsdom
// The shared embedding contract on <docx-editor>: the `collaboration` property joins a room over
// the in-memory hub, reports state through `collaboration-change`, and cleans up by ownership.
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { createDocument } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	INITIAL_SYNC_GRACE_MS,
	MESSAGE_SYNC,
	transportProvider,
	UPDATE_REFUSAL_MESSAGES,
	type CollabSession,
	type WebSocketLike,
} from 'ooxml-core/collab';
import { collabStrings } from 'ooxml-core/i18n';
import type { EditorView } from 'prosemirror-view';
import type { DocxCollaborationState } from './index';
import { DocxEditorElement } from './index';
import './index';

const wait = (ms = 20) => new Promise<void>((resolve) => setTimeout(resolve, ms));
const sessions: CollabSession[] = [];
const editors: DocxEditorElement[] = [];

afterEach(() => {
	vi.useRealTimers();
	vi.unstubAllGlobals();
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
const textOf = (editor: DocxEditorElement) => viewOf(editor).state.doc.textContent;

function hostSession(hub: ReturnType<typeof createMemoryHub>, name: string, role?: 'viewer') {
	const session = createCollabSession({
		roomId: 'word',
		provider: transportProvider({ transport: hub.createTransport('word') }),
		user: { name, ...(role ? { role } : {}) },
		heartbeatMs: 0,
		syncGraceMs: 0,
		teardown: false,
	});
	sessions.push(session);
	return session;
}

describe('docx-editor collaboration property', () => {
	it('is off by default and rejects nothing when cleared', () => {
		const editor = mount();
		expect(editor.collaboration).toBeNull();
		expect(editor.collaborationState.active).toBe(false);
		expect(editor.collaborationState.status).toBe('off');
		editor.collaboration = null;
		expect(editor.collaborationState.people).toEqual([]);
	});

	it('shares one document between two editors and reports state', async () => {
		const hub = createMemoryHub();
		const a = mount();
		const b = mount();
		const events: DocxCollaborationState[] = [];
		a.addEventListener('collaboration-change', (event) => events.push(event.detail));
		a.collaboration = { session: hostSession(hub, 'Ada'), intent: 'create' };
		await wait();
		viewOf(a).dispatch(viewOf(a).state.tr.insertText('hello', 1));
		b.collaboration = { session: hostSession(hub, 'Bob'), intent: 'join' };
		await wait();
		expect(textOf(b)).toBe('hello');
		viewOf(b).dispatch(viewOf(b).state.tr.insertText('B', 1));
		await wait();
		expect(textOf(a)).toBe(textOf(b));
		expect(textOf(a)).toContain('B');

		const state = a.collaborationState;
		expect(state.active).toBe(true);
		expect(state.roomId).toBe('word');
		expect(state.status).toBe('connected');
		expect(state.people.map((person) => [person.name, person.self])).toEqual([
			['Ada', true],
			['Bob', false],
		]);
		expect(events.length).toBeGreaterThan(0);
		expect(events.some((detail) => detail.people.length === 2)).toBe(true);
	});

	it('leaves on null and on stopCollaboration, never destroying a host session', async () => {
		const hub = createMemoryHub();
		const a = mount();
		const session = hostSession(hub, 'Ada');
		const events: DocxCollaborationState[] = [];
		a.addEventListener('collaboration-change', (event) => events.push(event.detail));
		a.collaboration = { session };
		await wait();
		viewOf(a).dispatch(viewOf(a).state.tr.insertText('kept', 1));
		a.collaboration = null;
		expect(a.collaborationState.active).toBe(false);
		expect(events[events.length - 1]?.status).toBe('off');
		expect(session.canWrite()).toBe(true);
		expect(textOf(a)).toBe('kept');

		a.collaboration = { session };
		await wait();
		expect(a.collaborationState.active).toBe(true);
		a.stopCollaboration();
		expect(a.collaboration).toBeNull();
		expect(a.collaborationState.active).toBe(false);
		expect(session.canWrite()).toBe(true);
	});

	it('opens and destroys its own session for a room name', async () => {
		const editor = mount();
		const errors: Error[] = [];
		editor.addEventListener('document-error', (event) => errors.push(event.detail));
		editor.collaboration = { roomId: 'own-room', intent: 'create' };
		const opened = editor.collaborationState;
		expect(opened.active).toBe(true);
		expect(opened.roomId).toBe('own-room');
		editor.collaboration = null;
		expect(editor.collaborationState.active).toBe(false);
		expect(errors).toEqual([]);
	});

	it('reports a refused update in the display language, even for a host session', async () => {
		const hub = createMemoryHub();
		const a = mount();
		a.setAttribute('locale', 'fr');
		const errors: Error[] = [];
		a.addEventListener('document-error', (event) => errors.push(event.detail));
		a.collaboration = { session: hostSession(hub, 'Ada'), intent: 'create' };
		await wait();
		const evil = hub.createTransport('word');
		evil.connect({ open: () => {}, close: () => {}, message: () => {}, error: () => {} });
		// A whole sync update whose struct has an unknown content type.
		evil.send(new Uint8Array([0, 2, 5, 1, 1, 1, 0, 0x1f]));
		await wait();
		expect(errors).toHaveLength(1);
		expect(errors[0]).toMatchObject({
			code: 'malformed',
			message: collabStrings.fr[UPDATE_REFUSAL_MESSAGES.malformed],
		});
		expect(a.collaborationState).toMatchObject({ status: 'error', refusal: 'malformed' });
	});

	it('reports an invalid room as document-error without throwing', async () => {
		const editor = mount();
		const errors: Error[] = [];
		editor.addEventListener('document-error', (event) => errors.push(event.detail));
		editor.collaboration = { roomId: 'not a room!' };
		await wait();
		expect(errors).toHaveLength(1);
		expect(editor.collaborationState.active).toBe(false);
	});

	it('leaves before a document is replaced and rejoins after', async () => {
		const hub = createMemoryHub();
		const a = mount();
		a.collaboration = { session: hostSession(hub, 'Ada') };
		await wait();
		expect(a.collaborationState.active).toBe(true);
		a.documentModel = createDocument();
		await wait();
		expect(a.collaborationState.active).toBe(true);
		expect(a.collaboration).not.toBeNull();
	});

	it('keeps the imperative Yjs API reporting state', async () => {
		const hub = createMemoryHub();
		const a = mount();
		const b = mount();
		a.collaboration = { session: hostSession(hub, 'Ada') };
		await wait();
		const events: DocxCollaborationState[] = [];
		b.addEventListener('collaboration-change', (event) => events.push(event.detail));
		b.startYjsCollaboration(hostSession(hub, 'Bob'), { documentId: 'word' });
		expect(b.collaborationState.active).toBe(true);
		expect(b.collaborationState.people).toHaveLength(2);
		expect(b.collaboration).toBeNull();
		expect(events.length).toBeGreaterThan(0);
		b.stopCollaboration();
		expect(b.collaborationState.active).toBe(false);
	});

	it('a viewer role is read-only like readOnly: the host cannot lift it and leaving restores it', async () => {
		const hub = createMemoryHub();
		const owner = mount();
		owner.collaboration = { session: hostSession(hub, 'Ada') };
		await wait();
		const a = mount();
		const events: { readOnly: boolean; locked: boolean; hostReadOnly: boolean }[] = [];
		a.addEventListener('readonly-change', (event) =>
			events.push((event as CustomEvent<(typeof events)[number]>).detail),
		);
		a.collaboration = { session: hostSession(hub, 'Vic', 'viewer'), intent: 'join' };
		await wait();
		expect(a.readOnly).toBe(true);
		expect(events).toEqual([{ readOnly: true, locked: true, hostReadOnly: false }]);
		a.readOnly = false;
		expect(a.readOnly).toBe(true);
		// The File-menu toggle reports the effective value only when it changed, plus the host switch.
		const shell = (
			a as unknown as { core: { shell: { chrome: { host: { setReadOnly(v: boolean): void } } } } }
		).core.shell.chrome.host;
		events.length = 0;
		shell.setReadOnly(true);
		expect(events).toEqual([{ readOnly: true, locked: true, hostReadOnly: true }]);
		shell.setReadOnly(true);
		expect(events).toHaveLength(1);
		shell.setReadOnly(false);
		events.length = 0;
		a.stopCollaboration();
		expect(a.readOnly).toBe(false);
		expect(events).toEqual([{ readOnly: false, locked: false, hostReadOnly: false }]);
		a.readOnly = true;
		expect(a.readOnly).toBe(true);
	});

	it('a customization never lifts a viewer role, and leaving keeps edit: false', async () => {
		const hub = createMemoryHub();
		const owner = mount();
		owner.collaboration = { session: hostSession(hub, 'Ada') };
		await wait();
		const a = mount();
		const events: { readOnly: boolean; locked: boolean; hostReadOnly: boolean }[] = [];
		a.addEventListener('readonly-change', (event) =>
			events.push((event as CustomEvent<(typeof events)[number]>).detail),
		);
		a.collaboration = { session: hostSession(hub, 'Vic', 'viewer'), intent: 'join' };
		await wait();
		a.customization = { capabilities: { print: false } };
		a.customization = null;
		expect(a.readOnly).toBe(true);
		a.customization = { capabilities: { edit: false } };
		events.length = 0;
		a.stopCollaboration();
		expect(a.readOnly).toBe(true);
		a.readOnly = false;
		expect(a.readOnly).toBe(true);
		events.length = 0;
		a.customization = null;
		expect(a.readOnly).toBe(false);
		// The capability is reported in the effective value, never as the host's switch.
		expect(events).toEqual([{ readOnly: false, locked: false, hostReadOnly: false }]);
	});

	it('a viewer role blocks local edits', async () => {
		const hub = createMemoryHub();
		const a = mount();
		const b = mount();
		a.collaboration = { session: hostSession(hub, 'Ada') };
		await wait();
		viewOf(a).dispatch(viewOf(a).state.tr.insertText('text', 1));
		b.collaboration = { session: hostSession(hub, 'Vic', 'viewer'), intent: 'join' };
		await wait();
		const before = textOf(b);
		viewOf(b).dispatch(viewOf(b).state.tr.insertText('X', 1));
		await wait();
		expect(textOf(b)).toBe(before);
		expect(textOf(a)).toBe(before);
	});
});

describe('docx-editor collaboration while removed', () => {
	it('stays shared through a move, leaves while removed and rejoins when back', async () => {
		const hub = createMemoryHub();
		const a = mount();
		const b = mount();
		a.collaboration = { session: hostSession(hub, 'Ada'), intent: 'create' };
		await wait();
		viewOf(a).dispatch(viewOf(a).state.tr.insertText('one ', 1));
		b.collaboration = { session: hostSession(hub, 'Bob'), intent: 'join' };
		await wait();
		const other = document.createElement('div');
		document.body.append(other);
		other.append(a);
		await wait();
		expect(a.collaborationState.active).toBe(true);
		a.remove();
		await wait();
		expect(a.collaborationState.active).toBe(false);
		viewOf(b).dispatch(viewOf(b).state.tr.insertText('away ', 1));
		document.body.append(a);
		await wait(60);
		expect(a.collaborationState.active).toBe(true);
		expect(textOf(a)).toBe(textOf(b));
		expect(textOf(a)).toContain('away');
	});
});

describe('delayed server initial sync', () => {
	function encodeStep2(doc: Y.Doc): Uint8Array {
		const payload = Y.encodeStateAsUpdate(doc);
		const length: number[] = [];
		let n = payload.byteLength;
		while (n > 0x7f) {
			length.push(0x80 | (n & 0x7f));
			n >>>= 7;
		}
		length.push(n);
		const out = new Uint8Array(2 + length.length + payload.byteLength);
		out[0] = MESSAGE_SYNC;
		out[1] = 1; // SYNC_STEP2
		out.set(length, 2);
		out.set(payload, 2 + length.length);
		return out;
	}

	it('does not seed an existing server room when the server answers after 3 seconds', async () => {
		// Build the existing room state on a server doc with distinct text and page setup.
		const hub = createMemoryHub();
		const existingEditor = mount();
		const existingDoc = createDocument();
		existingDoc.page = { ...existingDoc.page, width: 960, height: 720 };
		existingDoc.blocks = [{ type: 'paragraph', id: 'p-existing', runs: [{ text: 'Server room' }] }];
		existingEditor.documentModel = existingDoc;
		const existingSession = hostSession(hub, 'Existing');
		existingSession.gate.open();
		existingEditor.startYjsCollaboration(existingSession, {
			documentId: 'slow-room',
			initializeIfEmpty: true,
			seedWithoutSync: true,
		});
		const serverDoc = new Y.Doc();
		Y.applyUpdate(serverDoc, Y.encodeStateAsUpdate(existingSession.doc));

		// Stub a WebSocket that connects immediately but delays its SYNC_STEP2 beyond 3 seconds.
		const sent: Uint8Array[] = [];
		let socket: WebSocketLike | null = null;
		class SlowServerSocket implements WebSocketLike {
			binaryType = '';
			readyState = 1;
			onopen: ((event: unknown) => void) | null = null;
			onclose: ((event: { reason?: string; code?: number }) => void) | null = null;
			onerror: ((event: unknown) => void) | null = null;
			onmessage: ((event: { data: unknown }) => void) | null = null;
			constructor() {
				socket = this;
			}
			send(data: Uint8Array) {
				sent.push(data.slice());
			}
			close() {}
		}
		vi.stubGlobal('WebSocket', SlowServerSocket);
		vi.useFakeTimers();

		const joiner = mount();
		const localDoc = createDocument();
		localDoc.page = { ...localDoc.page, width: 612, height: 792 };
		localDoc.blocks = [{ type: 'paragraph', id: 'p-local', runs: [{ text: 'Local draft' }] }];
		joiner.documentModel = localDoc;

		joiner.collaboration = {
			roomId: 'slow-room',
			serverUrl: 'wss://collab.example/docx',
			intent: 'create',
		};
		expect(socket).not.toBeNull();
		socket!.onopen?.({});
		expect(joiner.collaborationState).toMatchObject({
			active: true,
			status: 'connected',
			synced: false,
		});
		const sentAtOpen = sent.length;

		// Wait past the 3-second mesh grace period while the server still has not answered.
		await vi.advanceTimersByTimeAsync(INITIAL_SYNC_GRACE_MS + 2_000);
		expect(joiner.collaborationState.synced).toBe(false);
		expect(sent.length).toBe(sentAtOpen);

		// Now the server finally answers SYNC_STEP2 with the existing room state.
		socket!.onmessage?.({ data: encodeStep2(serverDoc) });
		await Promise.resolve();
		await Promise.resolve();

		expect(joiner.collaborationState.synced).toBe(true);
		expect(textOf(joiner)).toBe('Server room');
		expect(textOf(joiner)).not.toContain('Local draft');
		expect(joiner.documentModel!.page.width).toBe(960);
		expect(joiner.documentModel!.page.height).toBe(720);
		// No SYNC_UPDATE (type 0, sub-type 2) seeding the local draft was sent to the server.
		expect(sent.slice(sentAtOpen).some((msg) => msg[0] === MESSAGE_SYNC && msg[1] === 2)).toBe(
			false,
		);
		serverDoc.destroy();
	});

	it('seeds a genuinely empty server room once the delayed SYNC_STEP2 arrives', async () => {
		let socket: WebSocketLike | null = null;
		const sent: Uint8Array[] = [];
		class SlowEmptyServerSocket implements WebSocketLike {
			binaryType = '';
			readyState = 1;
			onopen: ((event: unknown) => void) | null = null;
			onclose: ((event: { reason?: string; code?: number }) => void) | null = null;
			onerror: ((event: unknown) => void) | null = null;
			onmessage: ((event: { data: unknown }) => void) | null = null;
			constructor() {
				socket = this;
			}
			send(data: Uint8Array) {
				sent.push(data.slice());
			}
			close() {}
		}
		vi.stubGlobal('WebSocket', SlowEmptyServerSocket);
		vi.useFakeTimers();

		const creator = mount();
		const localDoc = createDocument();
		localDoc.page = { ...localDoc.page, width: 840, height: 600 };
		localDoc.blocks = [{ type: 'paragraph', id: 'p-new', runs: [{ text: 'Fresh document' }] }];
		creator.documentModel = localDoc;

		creator.collaboration = {
			roomId: 'empty-slow-room',
			serverUrl: 'wss://collab.example/docx',
			intent: 'create',
		};
		socket!.onopen?.({});
		await vi.advanceTimersByTimeAsync(INITIAL_SYNC_GRACE_MS + 2_000);
		expect(creator.collaborationState.synced).toBe(false);

		const emptyServerDoc = new Y.Doc();
		socket!.onmessage?.({ data: encodeStep2(emptyServerDoc) });
		await Promise.resolve();
		await Promise.resolve();

		expect(creator.collaborationState.synced).toBe(true);
		expect(textOf(creator)).toBe('Fresh document');
		expect(creator.documentModel!.page.width).toBe(840);
		// Creator seeded the empty room and sent a SYNC_UPDATE to the server.
		expect(sent.some((msg) => msg[0] === MESSAGE_SYNC && msg[1] === 2)).toBe(true);
		emptyServerDoc.destroy();
	});
});
