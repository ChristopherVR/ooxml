// @vitest-environment jsdom
// Which file live changes of the Word editor save into while documents come and go: never one that
// the open document is not.
import { afterEach, describe, expect, it, vi } from 'vitest';
import { loadDocument } from 'ooxml-core/docx/load';
import { conflictDialog, sharedFile } from '../../files/__fixtures__/shared-file';
import { keepCopy, useRecoveryStore } from '../../files/__fixtures__/recovery-copy';
import { registerDocxEditor, type DocxEditorElement } from '../index';
import { coreOf, fileOf, textsOf, type, viewOf } from './test-editor';

registerDocxEditor();

/** Long enough for an edit to be saved by itself. */
const LONG_MS = 2_600;
const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
const soon = <T>(check: () => T | Promise<T>) =>
	vi.waitFor(check, { timeout: 12_000, interval: 50 });
const textIn = async (bytes: Uint8Array) => textsOf((await loadDocument(bytes)).model).join('|');

async function setup() {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	const core = coreOf(editor);
	const file = async (name: string) =>
		sharedFile(`${name}.docx`, 'docx', await fileOf(name), { isLive: true });
	return {
		editor,
		core,
		first: await file('first'),
		next: await file('next'),
		edit: (text: string) => type(viewOf(editor), '', text),
		shown: () => textsOf(core.model).join('|'),
		/** The next document shows once `go` runs, or does not open if it gets an error. */
		slowly() {
			let go!: (error?: Error) => void;
			const gate = new Promise<void>((resolve, reject) => {
				go = (error) => (error ? reject(error) : resolve());
			});
			vi.spyOn(core.webfonts, 'prepare').mockImplementationOnce(() => gate as never);
			return go;
		},
	};
}
type Editor = Awaited<ReturnType<typeof setup>>;

const ways: Record<string, (at: Editor, file: Editor['first']) => Promise<void>> = {
	'a cloud place': ({ editor }, { opened }) => editor.openCloudFile(opened),
	'a storage that the host sets first': ({ editor }, { opened }) => {
		editor.storage = opened.storage;
		return editor.load(opened.bytes, opened.fileName);
	},
};

afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
	localStorage.clear();
});

describe.each(Object.entries(ways))('another document through %s', (_name, open) => {
	/** The first document is open, and is edited while the next one loads. */
	async function leave() {
		const at = await setup();
		await open(at, at.first);
		await soon(() => expect(at.first.followers()).toBe(1));
		const go = at.slowly();
		const loading = open(at, at.next).catch(() => {});
		await soon(() => expect(at.core.webfonts.prepare).toHaveBeenCalled());
		at.edit('unsaved ');
		await pause(LONG_MS);
		expect(at.next.saves()).toBe(0);
		return { ...at, go, loading };
	}

	it('gets nothing of the open one, and is followed once it shows', async () => {
		const at = await leave();
		at.go();
		await at.loading;
		await soon(() => expect(at.next.followers()).toBe(1));
		await pause(LONG_MS);
		expect([at.shown(), at.next.saves(), at.first.followers()]).toEqual(['next', 0, 0]);
		at.edit('mine ');
		await soon(async () => expect(await textIn(at.next.stored())).toBe('mine next'));
		expect(await textIn(at.first.stored())).not.toContain('next');
	}, 40_000);

	it('gets nothing of the one that stays because it does not open', async () => {
		const at = await leave();
		at.go(new Error('Not a document.'));
		await at.loading;
		at.edit('more ');
		await pause(LONG_MS);
		expect(at.shown()).toBe('more unsaved first');
		expect(at.next.saves()).toBe(0);
		expect(await textIn(at.next.stored())).toBe('next');
		// Its own file goes on, where the editor still knows that.
		if (open === ways['a cloud place'])
			await soon(async () => expect(await textIn(at.first.stored())).toBe('more unsaved first'));
		// The host can go back to it.
		at.editor.storage = at.first.opened.storage;
		at.edit('again ');
		await soon(async () =>
			expect(await textIn(at.first.stored())).toBe('again more unsaved first'),
		);
	}, 40_000);

	it('gets nothing when the editor is off the page meanwhile', async () => {
		const at = await leave();
		at.editor.remove();
		await pause(20);
		at.go(new Error('Not a document.'));
		await at.loading;
		document.body.append(at.editor);
		await pause(LONG_MS);
		expect([at.shown(), at.next.saves()]).toEqual(['unsaved first', 0]);
	}, 40_000);
});

describe('the storage of the next document, before that document is there', () => {
	async function replaced() {
		const at = await setup();
		await ways['a storage that the host sets first']!(at, at.first);
		await soon(() => expect(at.first.followers()).toBe(1));
		at.edit('mine ');
		at.editor.storage = at.next.opened.storage;
		await pause(LONG_MS);
		return at;
	}

	it('gets nothing of the open one, however long the next one takes', async () => {
		const at = await replaced();
		at.edit('more ');
		await pause(LONG_MS);
		expect([at.next.followers(), at.next.saves(), at.first.saves()]).toEqual([0, 0, 0]);
		expect(at.first.followers()).toBe(0);
		expect(at.editor.dirty).toBe(true);
		await at.editor.load(at.next.opened.bytes, at.next.opened.fileName);
		await soon(() => expect(at.next.followers()).toBe(1));
		at.edit('new ');
		await soon(async () => expect(await textIn(at.next.stored())).toBe('new next'));
	}, 40_000);

	it('leaves the open one to the storage it came from when that is set again', async () => {
		const at = await replaced();
		at.editor.storage = at.first.opened.storage;
		await soon(async () => expect(await textIn(at.first.stored())).toBe('mine first'));
		expect(at.next.saves()).toBe(0);
	}, 40_000);

	it('is followed once the user has saved the open one there', async () => {
		const at = await replaced();
		await at.core.shell.chrome!.run('save');
		expect(await textIn(at.next.stored())).toBe('mine first');
		at.edit('more ');
		await soon(async () => expect(await textIn(at.next.stored())).toBe('more mine first'));
		expect(at.first.saves()).toBe(0);
	}, 40_000);

	it('gets nothing of a document that shows while the next one is fetched', async () => {
		const at = await setup();
		const go = at.slowly();
		const loading = ways['a storage that the host sets first']!(at, at.first);
		await soon(() => expect(at.core.webfonts.prepare).toHaveBeenCalled());
		at.editor.storage = at.next.opened.storage;
		go();
		await loading;
		at.edit('mine ');
		await pause(LONG_MS);
		expect([at.next.followers(), at.next.saves()]).toEqual([0, 0]);
		at.editor.storage = at.first.opened.storage;
		await soon(async () => expect(await textIn(at.first.stored())).toBe('mine first'));
	}, 40_000);

	it('gets nothing when it is set while the user saves the open one', async () => {
		const at = await setup();
		await ways['a storage that the host sets first']!(at, at.first);
		await soon(() => expect(at.first.followers()).toBe(1));
		at.edit('mine ');
		const saving = at.core.shell.chrome!.run('save');
		at.editor.storage = at.next.opened.storage;
		await saving;
		expect(await textIn(at.first.stored())).toBe('mine first');
		at.edit('more ');
		await pause(LONG_MS);
		expect([at.next.followers(), at.next.saves()]).toEqual([0, 0]);
	}, 40_000);
});

it('goes on when the host makes a new storage object for the same file', async () => {
	const at = await setup();
	await ways['a storage that the host sets first']!(at, at.first);
	await soon(() => expect(at.first.followers()).toBe(1));
	const watch = vi.spyOn(at.first.opened.storage.live!, 'watch');
	const { storage } = at.first.opened;
	const save = vi.fn(storage.save.bind(storage));
	at.editor.storage = { ...storage, save };
	at.edit('mine ');
	await soon(async () => expect(await textIn(at.first.stored())).toBe('mine first'));
	expect(watch).not.toHaveBeenCalled();
	expect(save).toHaveBeenCalled();
}, 40_000);

describe('a restored recovery copy', () => {
	const open = async (bytes: Uint8Array) => {
		const at = await setup();
		const file = sharedFile('Plan.docx', 'docx', bytes, { isLive: true });
		at.editor.storage = file.opened.storage;
		await at.editor.load(bytes, 'Plan.docx');
		return { ...at, file };
	};
	async function restoreOffered({ editor }: Editor) {
		const restore = await soon(() => {
			const dialog = editor.shadowRoot!.querySelector('.recover-dialog[open]')!;
			return dialog.querySelector<HTMLElement>('[command="recover-restore"]')!;
		});
		restore.dispatchEvent(new CustomEvent('office-command'));
	}
	/** The user edited `One|Two`, which others changed before the copy is restored. */
	async function restored(theirs: string[], isRewritten = false) {
		useRecoveryStore('docx');
		const before = await open(await fileOf('One', 'Two'));
		before.file.lock(true);
		const view = viewOf(before.editor);
		const { tr } = view.state;
		view.dispatch(isRewritten ? tr.insertText('Mine', 1, 4) : tr.insertText('mine ', 1));
		await keepCopy(before.editor);
		const at = await open(await fileOf(...theirs));
		await restoreOffered(at);
		await soon(() => expect(at.shown()).toBe(isRewritten ? 'Mine|Two' : 'mine One|Two'));
		return at;
	}

	it('is not followed or saved by itself, and joins what others stored once it is saved', async () => {
		const at = await restored(['One', 'Two theirs']);
		at.edit('more ');
		await pause(2 * LONG_MS);
		expect([at.file.followers(), at.file.saves()]).toEqual([0, 0]);
		expect(at.editor.dirty).toBe(true);
		await at.core.shell.chrome!.run('save');
		expect(await textIn(at.file.stored())).toBe('more mine One|Two theirs');
		expect(at.shown()).toBe('more mine One|Two theirs');
		expect(at.editor.dirty).toBe(false);
		await soon(() => expect(at.file.followers()).toBe(1));
		at.edit('again ');
		await soon(async () =>
			expect(await textIn(at.file.stored())).toBe('again more mine One|Two theirs'),
		);
	}, 60_000);

	it('asks where others changed the same place', async () => {
		const at = await restored(['Uno', 'Two'], true);
		const saving = at.core.shell.chrome!.run('save');
		const dialog = await conflictDialog(at.editor.shadowRoot);
		expect(at.file.saves()).toBe(0);
		dialog.choose('theirs');
		await saving;
		expect(await textIn(at.file.stored())).toBe('Uno|Two');
		expect(at.shown()).toBe('Uno|Two');
	}, 60_000);

	it('stays unsaved, and is not followed, when the user goes on editing instead', async () => {
		const at = await restored(['Uno', 'Two'], true);
		const saving = at.core.shell.chrome!.run('save').catch(() => {});
		(await conflictDialog(at.editor.shadowRoot)).click('.cancel');
		await saving;
		await pause(LONG_MS);
		expect([at.file.followers(), at.file.saves()]).toEqual([0, 0]);
		expect(at.editor.dirty).toBe(true);
	}, 60_000);

	it('from the store of a host, which has no word of what it was made from, asks as well', async () => {
		const at = await setup();
		const bytes = await fileOf('One', 'Two theirs');
		const file = sharedFile('Plan.docx', 'docx', bytes, { isLive: true });
		const kept = { id: 'Plan.docx', savedAt: 1, bytes: await fileOf('mine One', 'Two') };
		at.editor.storage = {
			...file.opened.storage,
			readRecovery: async () => kept,
			writeRecovery: async () => {},
			clearRecovery: async () => {},
		};
		await at.editor.load(bytes, 'Plan.docx');
		await restoreOffered(at);
		await soon(() => expect(at.shown()).toBe('mine One|Two'));
		at.edit('more ');
		await pause(LONG_MS);
		expect([file.followers(), file.saves()]).toEqual([0, 0]);
		const saving = at.core.shell.chrome!.run('save');
		const dialog = await conflictDialog(at.editor.shadowRoot);
		expect(file.stored()).toEqual(bytes);
		dialog.choose('mine');
		await saving;
		expect(await textIn(file.stored())).toBe('more mine One|Two');
		await soon(() => expect(file.followers()).toBe(1));
	}, 60_000);

	it('is saved without a question when nobody changed the file', async () => {
		const at = await restored(['One', 'Two']);
		await at.core.shell.chrome!.run('save');
		expect(await textIn(at.file.stored())).toBe('mine One|Two');
		await soon(() => expect(at.file.followers()).toBe(1));
	}, 60_000);
});

it('follows a picked file once the user has saved it to the storage of the host', async () => {
	const at = await setup();
	at.editor.storage = at.first.opened.storage;
	const input = coreOf(at.editor).shell.chrome!.fileInput;
	const picked = new File([(await fileOf('local')).slice().buffer as ArrayBuffer], 'Local.docx');
	Object.defineProperty(input, 'files', { configurable: true, value: [picked] });
	input.dispatchEvent(new Event('change'));
	await soon(() => expect(at.shown()).toBe('local'));
	at.edit('mine ');
	await pause(LONG_MS);
	expect([at.first.followers(), at.first.saves()]).toEqual([0, 0]);
	await coreOf(at.editor).shell.chrome!.run('save');
	expect(await textIn(at.first.stored())).toBe('mine local');
	await soon(() => expect(at.first.followers()).toBe(1));
	at.edit('more ');
	await soon(async () => expect(await textIn(at.first.stored())).toBe('more mine local'));
}, 40_000);
