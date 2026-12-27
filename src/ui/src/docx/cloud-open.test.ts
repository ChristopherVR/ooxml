// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { DEFAULT_CLOUD_FILES_LABELS } from '../files/cloud-files-labels';
import { cloudFilesTranslation } from '../files/cloud-files-translations';
import { loadFailureWords } from '../files/load-failure-words';
import { createDocument, saveDocx } from 'ooxml-core/docx';
import type {
	CloudEntry,
	CloudFileProvider,
	CloudOpenedFile,
	DocumentStorage,
} from 'ooxml-core/embedding';
import type { EditorView } from 'prosemirror-view';
import type { EditorChrome } from './editor-chrome';
import { DocxEditorElement, registerDocxEditor } from './index';
import { strings } from './localization-strings';

registerDocxEditor();

type Updating = HTMLElement & { updateComplete?: Promise<unknown> };
const chrome = (editor: DocxEditorElement) =>
	(editor as unknown as { core: { shell: { chrome: EditorChrome } } }).core.shell.chrome;

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	editor.documentModel = createDocument();
	editor.fileName = 'Report.docx';
	document.body.append(editor);
	return editor;
}

const entry: CloudEntry = { id: 'd!1', name: 'Plan.docx', type: 'file', kind: 'docx' };

function provider(): CloudFileProvider {
	return {
		id: 'fake',
		label: 'Fake Drive',
		account: () => ({ name: 'Ann' }),
		signIn: async () => ({ name: 'Ann' }),
		list: async () => ({ entries: [entry] }),
		open: async () => {
			throw new Error('not used');
		},
	};
}

async function opened(canEdit: boolean, storage: DocumentStorage): Promise<CloudOpenedFile> {
	return {
		entry,
		kind: 'docx',
		fileName: 'Plan.docx',
		bytes: await saveDocx(createDocument()),
		canEdit,
		storage,
	};
}

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('<docx-editor> cloud file places', () => {
	it('keeps the plain Browse page without providers', () => {
		const editor = mount();
		const page = (n: string) =>
			chrome(editor).backstage.element.querySelector(`[data-backstage-page="${n}"]`);
		chrome(editor).backstage.open('open');
		expect(page('open')?.querySelector('office-ui-open-places')).toBeNull();
		expect(page('open')?.textContent).toContain('Browse');
	});

	it('lists this device and one place per provider', async () => {
		const editor = mount();
		editor.fileProviders = [provider()];
		chrome(editor).backstage.open('open');
		const page = chrome(editor).backstage.element.querySelector('[data-backstage-page="open"]')!;
		// This device is there while the cloud places load.
		expect(page.textContent).toContain('Browse');
		const switcher = await vi.waitFor(() => {
			const found = page.querySelector<HTMLElement>('office-ui-open-places');
			if (!found) throw new Error('The places have not loaded');
			return found;
		});
		const tabs = () => [...switcher.shadowRoot!.querySelectorAll<HTMLElement>('[role="tab"]')];
		expect(tabs().map((b) => b.textContent)).toEqual(['This device', 'Fake Drive']);
		tabs()[1]!.click();
		const files = switcher.shadowRoot!.querySelector('office-ui-cloud-files') as Updating & {
			accept: string[];
		};
		expect(files.accept).toEqual(['docx']);
	});

	it('loads an opened file, saves through its own storage and returns to the host storage', async () => {
		const editor = mount();
		const host: DocumentStorage = { save: vi.fn(async () => undefined) };
		editor.storage = host;
		const cloud: DocumentStorage = { save: vi.fn(async () => undefined) };
		chrome(editor).backstage.open('open');
		await chrome(editor).openCloudFile(await opened(true, cloud));
		expect(editor.fileName).toBe('Plan.docx');
		expect(editor.dirty).toBe(false);
		expect(chrome(editor).backstage.isOpen).toBe(false);
		await chrome(editor).run('save');
		expect(cloud.save).toHaveBeenCalledTimes(1);
		expect(host.save).not.toHaveBeenCalled();
		await editor.load(await saveDocx(createDocument()));
		await chrome(editor).run('save');
		expect(host.save).toHaveBeenCalledTimes(1);
		expect(cloud.save).toHaveBeenCalledTimes(1);
	});

	it('stays dirty when the cloud save fails', async () => {
		const editor = mount();
		const errors: unknown[] = [];
		editor.addEventListener('document-error', (event) =>
			errors.push((event as CustomEvent).detail),
		);
		await chrome(editor).openCloudFile(
			await opened(true, { save: () => Promise.reject(new Error('conflict')) }),
		);
		await chrome(editor).run('save');
		expect(errors).toHaveLength(1);
		expect(editor.dirty).toBe(true);
	});

	it('locks a file that cannot be edited, until another document loads', async () => {
		const editor = mount();
		const changes: boolean[] = [];
		editor.addEventListener('readonly-change', (event) =>
			changes.push((event as CustomEvent).detail.readOnly),
		);
		await chrome(editor).openCloudFile(await opened(false, { save: async () => undefined }));
		expect(editor.readOnly).toBe(true);
		expect(changes).toEqual([true]);
		await editor.load(await saveDocx(createDocument()));
		expect(editor.readOnly).toBe(false);
	});

	it('keeps a host readOnly switch when the file can be edited', async () => {
		const editor = mount();
		editor.readOnly = true;
		await chrome(editor).openCloudFile(await opened(true, { save: async () => undefined }));
		expect(editor.readOnly).toBe(true);
	});

	it('opens a file from host code through the element, with its storage and read-only state', async () => {
		const editor = mount();
		const host: DocumentStorage = { save: vi.fn(async () => undefined) };
		editor.storage = host;
		const cloud: DocumentStorage = { save: vi.fn(async () => undefined) };
		await editor.openCloudFile(await opened(false, cloud));
		expect(editor.fileName).toBe('Plan.docx');
		expect(editor.readOnly).toBe(true);
		await editor.load(await saveDocx(createDocument()));
		await chrome(editor).run('save');
		expect(host.save).toHaveBeenCalledTimes(1);
		expect(cloud.save).not.toHaveBeenCalled();
		const editable = await opened(true, cloud);
		await editor.openCloudFile(editable);
		await chrome(editor).run('save');
		expect(cloud.save).toHaveBeenCalledTimes(1);
	});

	it('does not open when the host removed the Open command', async () => {
		const editor = mount();
		const load = vi.spyOn(editor, 'load');
		editor.customization = { capabilities: { open: false } };
		await chrome(editor).openCloudFile(await opened(true, { save: async () => undefined }));
		expect(load).not.toHaveBeenCalled();
	});
});

describe('cloud file labels', () => {
	it('are shared by the products and cover every language of the editor', () => {
		const names = new Set(Object.keys(DEFAULT_CLOUD_FILES_LABELS));
		for (const locale of Object.keys(strings).filter((name) => name !== 'en')) {
			const labels = { ...cloudFilesTranslation(locale), ...loadFailureWords(locale) };
			expect(new Set(Object.keys(labels)), locale).toEqual(names);
			for (const value of Object.values(labels)) expect(value.trim()).not.toBe('');
		}
	});
});

describe('<docx-editor> New and Open with unsaved changes', () => {
	const dialogIn = (editor: DocxEditorElement) =>
		editor.shadowRoot?.querySelector('office-ui-message-dialog') ?? null;

	it('asks in an in-app dialog and starts the new document only after Discard', async () => {
		const editor = mount();
		chrome(editor).setSaveState('dirty');
		const running = chrome(editor).run('new');
		const dialog = dialogIn(editor) as HTMLElement;
		expect(dialog.shadowRoot?.querySelector('[role="alertdialog"]')).not.toBeNull();
		expect(dialog.shadowRoot?.querySelector('.message')?.textContent).toBe(
			'Discard unsaved changes and start a new document?',
		);
		expect(dialog.shadowRoot?.querySelector('button.confirm')?.textContent).toBe('Discard');
		(dialog.shadowRoot!.querySelector('button.cancel') as HTMLButtonElement).click();
		await running;
		expect(editor.fileName).toBe('Report.docx');
		expect(dialogIn(editor)).toBeNull();

		const again = chrome(editor).run('new');
		(
			(dialogIn(editor) as HTMLElement).shadowRoot!.querySelector(
				'button.confirm',
			) as HTMLButtonElement
		).click();
		await again;
		expect(editor.fileName).not.toBe('Report.docx');
		expect(editor.dirty).toBe(false);
	});

	const answer = (editor: DocxEditorElement, button: 'cancel' | 'confirm') => {
		const dialog = dialogIn(editor)!.shadowRoot!;
		expect(dialog.querySelector('.message')?.textContent).toBe(
			'Discard unsaved changes and open another document?',
		);
		dialog.querySelector<HTMLButtonElement>(`button.${button}`)!.click();
	};

	it('asks before File > Open reaches the storage of the host', async () => {
		const editor = mount();
		const bytes = await saveDocx(createDocument());
		const open = vi.fn(async () => ({ bytes, fileName: 'Opened.docx' }));
		editor.storage = { save: async () => undefined, open };
		chrome(editor).setSaveState('dirty');
		const kept = chrome(editor).run('open');
		answer(editor, 'cancel');
		await kept;
		expect(open).not.toHaveBeenCalled();
		expect(editor.fileName).toBe('Report.docx');
		expect(editor.dirty).toBe(true);
		const replaced = chrome(editor).run('open');
		answer(editor, 'confirm');
		await replaced;
		expect(editor.fileName).toBe('Opened.docx');
		expect(editor.dirty).toBe(false);
	});

	it('asks before File > Open shows the file picker', async () => {
		const editor = mount();
		const click = vi.spyOn(HTMLInputElement.prototype, 'click').mockImplementation(() => {});
		chrome(editor).setSaveState('dirty');
		const kept = chrome(editor).run('open');
		answer(editor, 'cancel');
		await kept;
		expect(click).not.toHaveBeenCalled();
		const picked = chrome(editor).run('open');
		answer(editor, 'confirm');
		await picked;
		expect(click).toHaveBeenCalledTimes(1);
	});

	const type = (editor: DocxEditorElement) => {
		const { view } = editor as unknown as { view: EditorView };
		view.dispatch(view.state.tr.insertText('new ', 1));
	};

	it('asks again about typing while the storage of the host is choosing', async () => {
		const editor = mount();
		const bytes = await saveDocx(createDocument());
		let choose!: () => void;
		const open = vi.fn(
			() =>
				new Promise<{ bytes: Uint8Array; fileName: string }>(
					(done) => (choose = () => done({ bytes, fileName: 'Opened.docx' })),
				),
		);
		editor.storage = { save: async () => undefined, open };
		type(editor);
		const kept = chrome(editor).run('open');
		answer(editor, 'confirm');
		await vi.waitFor(() => expect(open).toHaveBeenCalledTimes(1));
		type(editor);
		choose();
		await vi.waitFor(() => expect(dialogIn(editor)).not.toBeNull());
		answer(editor, 'cancel');
		await kept;
		expect(editor.fileName).toBe('Report.docx');
		expect(editor.dirty).toBe(true);
	});

	it('asks about typing while the file picker is open', async () => {
		const editor = mount();
		vi.spyOn(HTMLInputElement.prototype, 'click').mockImplementation(() => {});
		await chrome(editor).run('open');
		expect(dialogIn(editor)).toBeNull();
		type(editor);
		const { fileInput } = chrome(editor);
		const file = { name: 'Picked.docx', arrayBuffer: async () => new ArrayBuffer(0) };
		Object.defineProperty(fileInput, 'files', { configurable: true, value: [file] });
		const load = vi.spyOn(editor, 'load');
		fileInput.dispatchEvent(new Event('change'));
		await vi.waitFor(() => expect(dialogIn(editor)).not.toBeNull());
		answer(editor, 'cancel');
		await vi.waitFor(() => expect(dialogIn(editor)).toBeNull());
		expect(load).not.toHaveBeenCalled();
		expect(editor.fileName).toBe('Report.docx');
	});

	it('asks before a cloud file replaces the document, and never for load()', async () => {
		const editor = mount();
		const file = await opened(true, { save: async () => undefined });
		chrome(editor).setSaveState('dirty');
		const kept = editor.openCloudFile(file);
		answer(editor, 'cancel');
		await kept;
		expect(editor.fileName).toBe('Report.docx');
		const replaced = editor.openCloudFile(file);
		answer(editor, 'confirm');
		await replaced;
		expect(editor.fileName).toBe('Plan.docx');
		chrome(editor).setSaveState('dirty');
		await editor.load(file.bytes, 'Host.docx');
		expect(dialogIn(editor)).toBeNull();
		expect(editor.fileName).toBe('Host.docx');
	});

	it('saves the next document while the save of a closed one never ends', async () => {
		const editor = mount();
		const ends: (() => void)[] = [];
		const save = vi.fn(() => new Promise<void>((done) => ends.push(done)));
		editor.storage = { save };
		const first = chrome(editor).run('save');
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(1));
		const closing = chrome(editor).run('close');
		dialogIn(editor)!.shadowRoot!.querySelector<HTMLButtonElement>('button.confirm')!.click();
		await closing;
		chrome(editor).setSaveState('dirty');
		const second = chrome(editor).run('save');
		await vi.waitFor(() => expect(save).toHaveBeenCalledTimes(2));
		// The old save ends late: it neither ends the new one nor marks the new document saved.
		ends[0]!();
		await first;
		expect(chrome(editor).saving).toBe(true);
		expect(editor.dirty).toBe(true);
		expect(editor.fileName).not.toBe('Report.docx');
		await chrome(editor).run('save');
		expect(save).toHaveBeenCalledTimes(2);
		ends[1]!();
		await second;
		expect(chrome(editor).saving).toBe(false);
		expect(editor.dirty).toBe(false);
	});

	it.each(['new', 'open', 'close'] as const)(
		'asks before %s while a save is pending',
		async (command) => {
			const editor = mount();
			let settle!: () => void;
			const save = vi.fn(() => new Promise<void>((done) => (settle = done)));
			editor.storage = { save };
			const saving = chrome(editor).run('save');
			await vi.waitFor(() => expect(save).toHaveBeenCalled());
			const running = chrome(editor).run(command);
			const dialog = dialogIn(editor) as HTMLElement;
			(dialog.shadowRoot!.querySelector('button.cancel') as HTMLButtonElement).click();
			await running;
			expect(editor.fileName).toBe('Report.docx');
			settle();
			await saving;
		},
	);
});
