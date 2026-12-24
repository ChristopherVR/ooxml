// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument, saveDocx } from 'ooxml-core/docx';
import type { DocumentSaveMeta, DocumentStorage } from 'ooxml-core/embedding';
import type { EditorChrome } from './editor-chrome';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = createDocument();
	editor.fileName = 'Report.docx';
	document.body.append(editor);
	return editor;
}
const chrome = (editor: DocxEditorElement) =>
	(editor as unknown as { core: { shell: { chrome: EditorChrome } } }).core.shell.chrome;

function recording(result?: { fileName: string }) {
	const saves: Array<[Uint8Array, DocumentSaveMeta]> = [];
	const storage: DocumentStorage = {
		save: async (bytes, meta) => {
			saves.push([bytes, meta]);
			return result;
		},
	};
	return { storage, saves };
}

describe('<docx-editor> host-owned storage', () => {
	afterEach(() => {
		document.body.replaceChildren();
		vi.restoreAllMocks();
	});

	it('hands Save to storage.save instead of downloading', async () => {
		const editor = mount();
		const { storage, saves } = recording();
		editor.storage = storage;
		expect(editor.storage).toBe(storage);
		const download = vi.spyOn(HTMLAnchorElement.prototype, 'click');
		await chrome(editor).run('save');
		expect(saves).toHaveLength(1);
		const [bytes, meta] = saves[0]!;
		expect(bytes.byteLength).toBeGreaterThan(0);
		expect(meta).toEqual({
			fileName: 'Report.docx',
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			reason: 'save',
			merge: expect.any(Function),
			onProgress: expect.any(Function),
		});
		expect(download).not.toHaveBeenCalled();
		expect(editor.dirty).toBe(false);
	});

	it('shows the storage progress in the title bar and returns to Saved', async () => {
		const editor = mount();
		const status = () =>
			(chrome(editor).titleBar.element as unknown as { state: { status: string } }).state.status;
		const seen: string[] = [];
		editor.storage = {
			save: async (_bytes, meta) => {
				meta.onProgress?.({ phase: 'uploading', loaded: 45, total: 100 });
				seen.push(status());
				meta.onProgress?.({ phase: 'checking' });
				seen.push(status());
				meta.onProgress?.({ phase: 'merging' });
				seen.push(status());
				return undefined;
			},
		};
		await chrome(editor).run('save');
		expect(seen).toEqual(['Saving… 45%', 'Checking for changes…', 'Combining edits…']);
		expect(status()).toBe('Saved');
	});

	it('reports Save As with the chosen name, and takes the name the host reports back', async () => {
		const editor = mount();
		const { storage, saves } = recording({ fileName: 'Final.docx' });
		editor.storage = storage;
		await chrome(editor).run('saveAs', 'Draft');
		expect(saves[0]![1]).toMatchObject({ fileName: 'Draft.docx', reason: 'saveAs' });
		expect(editor.fileName).toBe('Final.docx');
	});

	it('keeps a new document without a file when it is signed', async () => {
		const editor = mount();
		const { storage, saves } = recording({ fileName: 'Letter.docx' });
		editor.storage = storage;
		const heard: boolean[] = [];
		editor.addEventListener('document-load', () => heard.push(chrome(editor).startedNew));
		await chrome(editor).run('new');
		const signing = editor as unknown as { loadSigned(bytes: Uint8Array): Promise<void> };
		await signing.loadSigned(await editor.saveBytes());
		expect(heard).toEqual([true, true]);
		await chrome(editor).run('save');
		expect(saves[0]![1].reason).toBe('saveAs');
		// Another file ends it.
		await chrome(editor).run('new');
		await editor.load(await saveDocx(createDocument()), 'Opened.docx');
		await chrome(editor).run('save');
		expect(saves[1]![1]).toMatchObject({ fileName: 'Opened.docx', reason: 'save' });
	});

	it('stores a document from File > New as a new file, then saves to that one', async () => {
		const editor = mount();
		const { storage, saves } = recording({ fileName: 'Letter.docx' });
		editor.storage = storage;
		await chrome(editor).run('save');
		await chrome(editor).run('new');
		// Hosts echo the model of a change back, and may rename the old file late.
		const echoed = editor.documentModel;
		editor.documentModel = echoed;
		editor.fileName = 'Report 2.docx';
		await chrome(editor).run('save');
		expect(saves[1]![1]).toMatchObject({ fileName: 'Report 2.docx', reason: 'saveAs' });
		expect(saves[1]![1].keepOriginal).toBeUndefined();
		expect(editor.fileName).toBe('Letter.docx');
		await chrome(editor).run('save');
		expect(saves.map(([, meta]) => meta.reason)).toEqual(['save', 'saveAs', 'save']);
		expect(saves[2]![1].fileName).toBe('Letter.docx');
	});

	it('keeps asking for a new file until one was stored, and ends that when a file opens', async () => {
		const editor = mount();
		const bytes = await saveDocx(createDocument());
		const reasons: string[] = [];
		let fail = true;
		editor.storage = {
			save: async (_bytes, meta) => {
				reasons.push(meta.reason);
				if (fail) throw new Error('offline');
			},
		};
		await chrome(editor).run('new');
		await chrome(editor).run('save');
		fail = false;
		await chrome(editor).run('save');
		await chrome(editor).run('new');
		await editor.load(bytes, 'Opened.docx');
		await chrome(editor).run('save');
		expect(reasons).toEqual(['saveAs', 'saveAs', 'save']);
	});

	it('leaves the shared room before it starts a new document', async () => {
		const editor = mount();
		const { room } = (editor as unknown as { core: { room: { stop(): boolean } } }).core;
		const shown: unknown[] = [];
		const old = editor.documentModel;
		vi.spyOn(room, 'stop').mockImplementation(() => {
			shown.push(editor.documentModel);
			return true;
		});
		await chrome(editor).run('new');
		expect(shown).toEqual([old]);
	});

	it('does not call storage when the host cancels file-command', async () => {
		const editor = mount();
		const { storage, saves } = recording();
		editor.storage = storage;
		editor.addEventListener('file-command', (event) => event.preventDefault());
		await chrome(editor).run('save');
		await chrome(editor).run('saveAs', 'Other');
		expect(saves).toHaveLength(0);
	});

	it('reports a failed storage save as an error and stays dirty', async () => {
		const editor = mount();
		editor.storage = { save: () => Promise.reject(new Error('offline')) };
		const errors: string[] = [];
		editor.addEventListener('document-error', (event) =>
			errors.push(String((event as CustomEvent).detail?.message ?? (event as CustomEvent).detail)),
		);
		await chrome(editor).run('save');
		expect(errors.join()).toContain('offline');
		expect(editor.dirty).toBe(true);
	});

	it('ignores a second Save while one is pending and stays dirty after a concurrent edit', async () => {
		const editor = mount();
		let resolve!: () => void;
		const save = vi.fn(() => new Promise<void>((done) => (resolve = done)));
		editor.storage = { save };
		const first = chrome(editor).run('save');
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
		await chrome(editor).run('save');
		expect(save).toHaveBeenCalledTimes(1);
		const view = (editor as unknown as { view: import('prosemirror-view').EditorView }).view;
		view.dispatch(view.state.tr.insertText('!', 1));
		resolve();
		await first;
		expect(editor.dirty).toBe(true);
		// Once settled, Save runs again and a quiet save marks the document saved.
		const again = chrome(editor).run('save');
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(2));
		resolve();
		await again;
		expect(editor.dirty).toBe(false);
	});

	it.each(['stored', 'failed'] as const)(
		'keeps the save of a document that joins a session meanwhile the only one (%s)',
		async (end) => {
			const editor = mount();
			let settle!: () => void;
			const save = vi.fn(
				() =>
					new Promise<void>((done, fail) => {
						settle = end === 'stored' ? done : () => fail(new Error('offline'));
					}),
			);
			editor.storage = { save };
			const first = chrome(editor).run('save');
			await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
			editor.startCollaboration({ sessionId: 'room', clientId: 'a' });
			expect(chrome(editor).saving).toBe(true);
			await chrome(editor).run('save');
			expect(save).toHaveBeenCalledTimes(1);
			settle();
			await first;
			expect(chrome(editor).saving).toBe(false);
			// The room may show more than the bytes saved, so New, Open and Close still ask.
			expect(chrome(editor).isDirty).toBe(true);
			expect(editor.dirty).toBe(true);
		},
	);

	it('opens through storage.open instead of the file picker', async () => {
		const editor = mount();
		const bytes = await saveDocx(createDocument());
		const click = vi.spyOn(HTMLInputElement.prototype, 'click');
		editor.storage = {
			save: async () => undefined,
			open: async () => ({ bytes, fileName: 'Opened.docx' }),
		};
		await chrome(editor).run('open');
		expect(click).not.toHaveBeenCalled();
		expect(editor.fileName).toBe('Opened.docx');
	});

	it('keeps the file picker when the storage cannot open', async () => {
		const editor = mount();
		const click = vi.spyOn(HTMLInputElement.prototype, 'click').mockImplementation(() => {});
		editor.storage = { save: async () => undefined };
		await chrome(editor).run('open');
		expect(click).toHaveBeenCalled();
	});
});
