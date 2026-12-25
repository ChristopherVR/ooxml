// @vitest-environment jsdom
// Which file live changes of the Excel editor save into while workbooks come and go: never one that
// the open workbook is not.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createEditSession, createWorkbook, type Workbook } from 'ooxml-core/xlsx';
import { loadWorkbook, saveWorkbook } from 'ooxml-core/xlsx/load';
import { conflictDialog, sharedFile } from '../files/__fixtures__/shared-file';
import { keepCopy, useRecoveryStore } from '../files/__fixtures__/recovery-copy';
import { defineXlsxEditor, type XlsxEditorElement } from './component';
import type { EditorCore } from './editor-core';
import { runFileCommand } from './editor-files';

/** Long enough for an edit to be saved by itself. */
const LONG_MS = 2_600;
const SLOW = { timeout: 15_000, interval: 30 };
const pause = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

async function bytesOf(text: string) {
	const workbook = createWorkbook({ sheets: ['Plan'] });
	createEditSession(workbook).setCellInput(0, 0, 0, text);
	return saveWorkbook(workbook, 'xlsx');
}
const textIn = async (bytes: Uint8Array) =>
	(await loadWorkbook(bytes)).sheets[0]!.rows.get(0)?.get(0)?.value;

async function setup() {
	const element = document.createElement('xlsx-editor') as XlsxEditorElement;
	document.body.append(element);
	const { core } = element as unknown as { core: EditorCore };
	const file = async (name: string) =>
		sharedFile(`${name}.xlsx`, 'xlsx', await bytesOf(name), { isLive: true });
	return {
		element,
		core,
		first: await file('first'),
		next: await file('next'),
		edit: (text: string) => core.session!.setCellInput(0, 0, 0, text),
		shown: () => core.workbook!.sheets[0]!.rows.get(0)?.get(0)?.value,
		/** The next workbook shows once `go` runs, or does not open if it gets an error. */
		slowly() {
			let go!: (error?: Error) => void;
			const gate = new Promise<void>((resolve, reject) => {
				go = (error) => (error ? reject(error) : resolve());
			});
			vi.spyOn(core.webfonts, 'prepare').mockImplementationOnce(async () => {
				await gate;
				return { href: null, families: [], unavailable: [], timedOut: false };
			});
			return go;
		},
	};
}
type Editor = Awaited<ReturnType<typeof setup>>;

const ways: Record<string, (at: Editor, file: Editor['first']) => Promise<void>> = {
	'a cloud place': ({ element }, { opened }) => element.openCloudFile(opened),
	'a storage that the host sets first': ({ element }, { opened }) => {
		element.storage = opened.storage;
		return element.load(opened.bytes, opened.fileName);
	},
};

beforeEach(() => defineXlsxEditor());
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
	vi.unstubAllGlobals();
	localStorage.clear();
});

describe.each(Object.entries(ways))('another workbook through %s', (_name, open) => {
	/** The first workbook is open, and is edited while the next one loads. */
	async function leave() {
		const at = await setup();
		await open(at, at.first);
		await vi.waitFor(() => expect(at.first.followers()).toBe(1), SLOW);
		const go = at.slowly();
		const loading = open(at, at.next).catch(() => {});
		await vi.waitFor(() => expect(at.core.webfonts.prepare).toHaveBeenCalled(), SLOW);
		at.edit('unsaved');
		await pause(LONG_MS);
		expect(at.next.saves()).toBe(0);
		return { ...at, go, loading };
	}

	it('gets nothing of the open one, and is followed once it shows', async () => {
		const at = await leave();
		at.go();
		await at.loading;
		await vi.waitFor(() => expect(at.next.followers()).toBe(1), SLOW);
		await pause(LONG_MS);
		expect([at.shown(), at.next.saves(), at.first.followers()]).toEqual(['next', 0, 0]);
		at.edit('mine');
		await vi.waitFor(async () => expect(await textIn(at.next.stored())).toBe('mine'), SLOW);
		expect(await textIn(at.first.stored())).toBe('first');
	}, 40_000);

	it('gets nothing of the one that stays because it does not open', async () => {
		const at = await leave();
		at.go(new Error('Not a workbook.'));
		await at.loading;
		at.edit('more');
		await pause(LONG_MS);
		expect(at.shown()).toBe('more');
		expect(at.next.saves()).toBe(0);
		expect(await textIn(at.next.stored())).toBe('next');
		// Its own file goes on, where the editor still knows that.
		if (open === ways['a cloud place'])
			await vi.waitFor(async () => expect(await textIn(at.first.stored())).toBe('more'), SLOW);
		// The host can go back to it.
		at.element.storage = at.first.opened.storage;
		at.edit('again');
		await vi.waitFor(async () => expect(await textIn(at.first.stored())).toBe('again'), SLOW);
	}, 40_000);

	it('gets nothing when the editor is off the page meanwhile', async () => {
		const at = await leave();
		at.element.remove();
		await pause(20);
		at.go(new Error('Not a workbook.'));
		await at.loading;
		document.body.append(at.element);
		await pause(LONG_MS);
		expect([at.shown(), at.next.saves()]).toEqual(['unsaved', 0]);
	}, 40_000);
});

it('saves nothing of the open workbook to the storage of the next one before that is there', async () => {
	const at = await setup();
	await ways['a storage that the host sets first']!(at, at.first);
	await vi.waitFor(() => expect(at.first.followers()).toBe(1), SLOW);
	at.edit('mine');
	at.element.storage = at.next.opened.storage;
	await pause(LONG_MS);
	at.edit('more');
	await pause(LONG_MS);
	expect([at.next.followers(), at.next.saves(), at.first.saves()]).toEqual([0, 0, 0]);
	expect(at.element.dirty).toBe(true);
	await at.element.load(at.next.opened.bytes, at.next.opened.fileName);
	await vi.waitFor(() => expect(at.next.followers()).toBe(1), SLOW);
	at.edit('new');
	await vi.waitFor(async () => expect(await textIn(at.next.stored())).toBe('new'), SLOW);
}, 40_000);

describe('a restored recovery copy', () => {
	const cells = async (...texts: string[]) => {
		const workbook = createWorkbook({ sheets: ['Plan'] });
		const session = createEditSession(workbook);
		texts.forEach((text, row) => session.setCellInput(0, row, 0, text));
		return saveWorkbook(workbook, 'xlsx');
	};
	const read = (workbook: Workbook) =>
		[0, 1].map((row) => workbook.sheets[0]!.rows.get(row)?.get(0)?.value);
	/** The user made `one` into `mine`; then others stored `theirs`. */
	async function restored(...theirs: string[]) {
		useRecoveryStore('xlsx');
		const open = async (bytes: Uint8Array) => {
			const at = await setup();
			const file = sharedFile('Plan.xlsx', 'xlsx', bytes, { isLive: true });
			at.element.storage = file.opened.storage;
			await at.element.load(bytes, 'Plan.xlsx');
			return { ...at, file };
		};
		const before = await open(await cells('one', 'two'));
		before.file.lock(true);
		before.edit('mine');
		await keepCopy(before.element);
		const at = await open(await cells(...theirs));
		const restore = await vi.waitFor(() => {
			const dialog = at.element.shadowRoot!.querySelector('.recover-dialog[open]')!;
			return dialog.querySelector<HTMLElement>('[command="recover-restore"]')!;
		}, SLOW);
		restore.dispatchEvent(new CustomEvent('office-command'));
		await vi.waitFor(() => expect(at.shown()).toBe('mine'), SLOW);
		await pause(LONG_MS);
		expect([at.file.followers(), at.file.saves()]).toEqual([0, 0]);
		return at;
	}

	it('is not saved by itself, and joins what others stored once the user saves it', async () => {
		const at = await restored('one', 'theirs');
		await runFileCommand(at.core, 'save', undefined);
		expect(read(await loadWorkbook(at.file.stored()))).toEqual(['mine', 'theirs']);
		expect(read(at.core.workbook!)).toEqual(['mine', 'theirs']);
		await vi.waitFor(() => expect(at.file.followers()).toBe(1), SLOW);
		at.edit('more');
		await vi.waitFor(
			async () => expect(read(await loadWorkbook(at.file.stored()))).toEqual(['more', 'theirs']),
			SLOW,
		);
	}, 60_000);

	it('asks where others changed the same cell', async () => {
		const at = await restored('theirs', 'two');
		const saving = runFileCommand(at.core, 'save', undefined);
		const dialog = await conflictDialog(at.element.shadowRoot);
		expect(at.file.saves()).toBe(0);
		dialog.choose('theirs');
		await saving;
		expect(read(await loadWorkbook(at.file.stored()))).toEqual(['theirs', 'two']);
	}, 60_000);
});

describe('a storage that takes the place of another one', () => {
	const other = 'a storage that the host sets first';
	async function opened() {
		const at = await setup();
		await ways[other]!(at, at.first);
		await vi.waitFor(() => expect(at.first.followers()).toBe(1), SLOW);
		return at;
	}
	const stored = async (at: Editor) => [
		await textIn(at.first.stored()),
		await textIn(at.next.stored()),
	];

	it('gets nothing before its workbook is here', async () => {
		const at = await opened();
		at.element.storage = at.next.opened.storage;
		at.edit('unsaved');
		await pause(5_000);
		expect([at.first.followers(), at.next.followers()]).toEqual([0, 0]);
		expect(await stored(at)).toEqual(['first', 'next']);
		expect(at.element.dirty).toBe(true);
		await at.element.load(at.next.opened.bytes, 'next.xlsx');
		await vi.waitFor(() => expect(at.next.followers()).toBe(1), SLOW);
		at.edit('mine');
		await vi.waitFor(async () => expect(await stored(at)).toEqual(['first', 'mine']), SLOW);
	}, 40_000);

	it('is followed once the user has saved the workbook there', async () => {
		const at = await opened();
		at.element.storage = at.next.opened.storage;
		at.edit('mine');
		await runFileCommand(at.core, 'save', undefined);
		expect(await stored(at)).toEqual(['first', 'mine']);
		await vi.waitFor(() => expect(at.next.followers()).toBe(1), SLOW);
	}, 40_000);

	it('is no other one when only the object is new', async () => {
		const at = await opened();
		const { session } = at.core.live;
		const save = vi.fn(at.first.opened.storage.save);
		at.element.storage = { ...at.first.opened.storage, save };
		await pause(50);
		expect(at.core.live.session).toBe(session);
		at.edit('mine');
		await vi.waitFor(async () => expect(await stored(at)).toEqual(['mine', 'next']), SLOW);
		expect(save).toHaveBeenCalledTimes(1);
	}, 40_000);

	it('is not followed after a load that failed, though it is the first', async () => {
		const at = await setup();
		await at.element.load(at.first.opened.bytes, 'first.xlsx');
		at.element.storage = at.next.opened.storage;
		at.slowly()(new Error('Not a workbook.'));
		await at.element.load(at.next.opened.bytes, 'next.xlsx').catch(() => {});
		expect(at.shown()).toBe('first');
		at.edit('unsaved');
		await pause(LONG_MS);
		expect([at.next.followers(), at.next.saves()]).toEqual([0, 0]);
	}, 40_000);

	it('is followed when the host sets it after the load', async () => {
		const at = await setup();
		await at.element.load(at.first.opened.bytes, 'first.xlsx');
		await pause(20);
		at.element.storage = at.first.opened.storage;
		await vi.waitFor(() => expect(at.first.followers()).toBe(1), SLOW);
	}, 40_000);

	it('does not take a workbook that shows while the next one is fetched', async () => {
		const at = await setup();
		const go = at.slowly();
		const loading = ways[other]!(at, at.first);
		await vi.waitFor(() => expect(at.core.webfonts.prepare).toHaveBeenCalled(), SLOW);
		at.element.storage = at.next.opened.storage;
		go();
		await loading;
		at.edit('unsaved');
		await pause(LONG_MS);
		expect(await stored(at)).toEqual(['first', 'next']);
	}, 40_000);
});

/** The user saves the first workbook, which takes long, and `show` puts another one in its place. */
async function saveSlowly(at: Editor, show: () => Promise<unknown>) {
	let go!: () => void;
	const gate = new Promise<void>((resolve) => (go = resolve));
	const { storage } = at.first.opened;
	const { save } = storage;
	const slow = vi.fn(async (...input: Parameters<typeof save>) => {
		await gate;
		const result = await save(...input);
		return { ...(result as object), fileName: 'Renamed.xlsx' };
	});
	storage.save = slow;
	await at.element.openCloudFile(at.first.opened);
	await vi.waitFor(() => expect(at.first.followers()).toBe(1), SLOW);
	at.element.setLiveEnabled(false);
	at.edit('mine');
	const saving = runFileCommand(at.core, 'save', undefined);
	await vi.waitFor(() => expect(slow).toHaveBeenCalled(), SLOW);
	await show();
	at.edit('other');
	go();
	await saving;
	await pause(LONG_MS);
	expect(await textIn(at.first.stored())).toBe('mine');
	expect(at.shown()).toBe('other');
	expect(at.first.followers()).toBe(0);
	expect(at.element.fileName).not.toBe('Renamed.xlsx');
}

describe('a save of the user that lands late', () => {
	it('says nothing of the workbook opened meanwhile', async () => {
		const at = await setup();
		await saveSlowly(at, async () => {
			at.element.storage = at.next.opened.storage;
			await at.element.load(at.next.opened.bytes, 'next.xlsx');
		});
		expect(at.element.fileName).toBe('next.xlsx');
		expect(await textIn(at.next.stored())).toBe('other');
	}, 40_000);

	it('says nothing of the workbook picked meanwhile', async () => {
		const at = await setup();
		at.element.storage = at.next.opened.storage;
		await saveSlowly(at, () => choose(at));
		expect(at.element.dirty).toBe(true);
		expect([at.next.followers(), at.next.saves()]).toEqual([0, 0]);
	}, 40_000);
});

/** Picks a workbook of this device in File > Open. */
async function choose(at: Editor) {
	const { click } = HTMLInputElement.prototype;
	const picked = await bytesOf('local');
	vi.spyOn(HTMLInputElement.prototype, 'click').mockImplementation(function (
		this: HTMLInputElement,
	) {
		if (this.type !== 'file') return click.call(this);
		const file = new File([(picked as Uint8Array<ArrayBuffer>).slice()], 'Local.xlsx');
		Object.defineProperty(this, 'files', { configurable: true, value: [file] });
		this.dispatchEvent(new Event('change'));
	});
	const opening = runFileCommand(at.core, 'open', undefined);
	// A save under way would be lost too, so it asks.
	if (at.element.dirty)
		await vi.waitFor(() => {
			const dialog = document.querySelector('office-ui-message-dialog');
			const inner = at.element.shadowRoot!.querySelector('office-ui-message-dialog');
			(inner ?? dialog)!.shadowRoot!.querySelector<HTMLElement>('.danger, .confirm')!.click();
		}, SLOW);
	await opening;
	await vi.waitFor(() => expect(at.shown()).toBe('local'), SLOW);
}

describe('a workbook of this device', () => {
	async function pick() {
		const at = await setup();
		at.element.storage = at.first.opened.storage;
		await choose(at);
		return at;
	}

	it("is never saved over the file of the host's storage by itself", async () => {
		const at = await pick();
		const pull = vi.spyOn(at.first.opened.storage.live!, 'pull');
		at.edit('mine');
		await pause(LONG_MS);
		expect([at.first.followers(), at.first.saves()]).toEqual([0, 0]);
		expect(pull).not.toHaveBeenCalled();
		expect(at.element.dirty).toBe(true);
	}, 40_000);

	it('is followed there once the user has saved it there', async () => {
		const at = await pick();
		at.edit('mine');
		await runFileCommand(at.core, 'save', undefined);
		expect(await textIn(at.first.stored())).toBe('mine');
		await vi.waitFor(() => expect(at.first.followers()).toBe(1), SLOW);
		at.edit('more');
		await vi.waitFor(async () => expect(await textIn(at.first.stored())).toBe('more'), SLOW);
	}, 40_000);
});
