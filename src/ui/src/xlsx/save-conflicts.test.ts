// @vitest-environment jsdom
// Saving a workbook somebody else changed meanwhile, with the real merger and storage session.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook } from 'ooxml-core/xlsx';
import { loadWorkbook, saveWorkbook } from 'ooxml-core/xlsx/load';
import { conflictDialog, sharedFile } from '../files/__fixtures__/shared-file';
import type { EditorCore } from './editor-core';
import { openCloudFile, runFileCommand } from './editor-files';
import { shellFixture } from './test-support/shell';

const write = (core: EditorCore, row: number, text: string) =>
	core.session!.setCellInput(0, row, 0, text);
const read = (core: EditorCore) =>
	[0, 1, 2].map((row) => core.workbook!.sheets[0]!.rows.get(row)?.get(0)?.value ?? null);

/** `bytes` with these texts written by an editor of its own. */
async function changed(bytes: Uint8Array, texts: Record<number, string>) {
	const { core, host } = shellFixture(await loadWorkbook(bytes));
	for (const [row, text] of Object.entries(texts)) write(core, Number(row), text);
	const next = await saveWorkbook(core.workbook!, 'xlsx');
	host.remove();
	return next;
}
let blank: Uint8Array;

async function open() {
	const base = await changed(blank, { 0: 'one', 1: 'two', 2: 'three' });
	const file = sharedFile('Plan.xlsx', 'xlsx', base);
	const { core, host, events } = shellFixture();
	core.vbaNotices = host.shadowRoot!.appendChild(document.createElement('div'));
	const chrome = { setSaveState: vi.fn(), fileNameChanged: vi.fn() };
	await openCloudFile(core, file.opened, chrome);
	const errors = () => events.filter(({ type }) => type === 'workbook-error');
	const save = () => runFileCommand(core, 'save', undefined, { chrome });
	return { file, base, core, host, chrome, errors, save };
}
const storedCells = async (bytes: Uint8Array) =>
	read({ workbook: await loadWorkbook(bytes) } as EditorCore);

beforeEach(async () => {
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
	blank ??= await saveWorkbook(createWorkbook({ sheets: ['Plan'] }), 'xlsx');
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('<xlsx-editor> saving over a newer version', () => {
	it('shows the edits of others with its own, saved and without an undo of theirs', async () => {
		const { file, base, core, host, chrome, errors, save } = await open();
		write(core, 0, 'mine');
		file.changeRemotely(await changed(base, { 2: 'theirs' }));
		await save();
		expect(errors()).toEqual([]);
		expect(read(core)).toEqual(['mine', 'two', 'theirs']);
		expect(core.dirty.dirty).toBe(false);
		expect(chrome.setSaveState).toHaveBeenLastCalledWith('saved');
		expect(core.session!.canUndo()).toBe(false);
		expect(core.fileName).toBe('Plan.xlsx');
		await vi.waitFor(() =>
			expect(host.shadowRoot!.querySelector('[data-save-notice]')).not.toBeNull(),
		);
		write(core, 2, 'agreed');
		await save();
		expect(await storedCells(file.stored())).toEqual(['mine', 'two', 'agreed']);
		expect(host.shadowRoot!.querySelector('[data-save-notice]')).toBeNull();
	});

	it('keeps later edits, stays unsaved, and combines right the next time', async () => {
		const { file, base, core, save } = await open();
		write(core, 0, 'mine');
		file.changeRemotely(await changed(base, { 2: 'theirs' }));
		const { storage } = file.opened;
		const store = storage.save;
		storage.save = async (bytes, meta) => {
			const result = await store(bytes, meta);
			write(core, 1, 'later');
			return result;
		};
		await save();
		storage.save = store;
		expect(read(core)).toEqual(['mine', 'later', 'three']);
		expect(core.dirty.dirty).toBe(true);
		await save();
		expect(read(core)).toEqual(['mine', 'later', 'theirs']);
		expect(core.dirty.dirty).toBe(false);
	});

	it('asks for a version where both changed the same cell', async () => {
		const { file, base, core, host, errors, save } = await open();
		write(core, 1, 'mine');
		file.changeRemotely(await changed(base, { 1: 'theirs', 2: 'more' }));
		const saving = save();
		(await conflictDialog(host.shadowRoot)).choose('theirs');
		await saving;
		expect(errors()).toEqual([]);
		expect(read(core)).toEqual(['one', 'theirs', 'more']);
		expect(core.dirty.dirty).toBe(false);
	});

	it('leaves everything as it was when the user keeps editing', async () => {
		const { file, base, core, host, chrome, errors, save } = await open();
		write(core, 1, 'mine');
		const remote = await changed(base, { 1: 'theirs' });
		file.changeRemotely(remote);
		const saving = save();
		(await conflictDialog(host.shadowRoot)).click('.cancel');
		await saving;
		expect(errors()).toEqual([]);
		expect(read(core)).toEqual(['one', 'mine', 'three']);
		expect(core.dirty.dirty).toBe(true);
		expect(chrome.setSaveState).toHaveBeenLastCalledWith('dirty');
		expect(file.stored()).toEqual(remote);
	});

	it('goes on in the copy', async () => {
		const { file, base, core, host, save } = await open();
		write(core, 1, 'mine');
		file.changeRemotely(await changed(base, { 1: 'theirs' }));
		const saving = save();
		(await conflictDialog(host.shadowRoot)).click('[data-action="copy"]');
		await saving;
		expect(file.copies.map(({ name }) => name)).toEqual(['Plan (copy).xlsx']);
		expect(core.fileName).toBe('Plan (copy).xlsx');
		expect(core.dirty.dirty).toBe(false);
	});

	it('goes on in the latest version, still connected to the file', async () => {
		const { file, base, core, host, save } = await open();
		write(core, 1, 'mine');
		file.changeRemotely(await changed(base, { 1: 'theirs' }));
		const saving = save();
		(await conflictDialog(host.shadowRoot)).click('[data-action="latest"]');
		await saving;
		expect(read(core)).toEqual(['one', 'theirs', 'three']);
		expect(core.dirty.dirty).toBe(false);
		write(core, 0, 'again');
		await save();
		expect(await storedCells(file.stored())).toEqual(['again', 'theirs', 'three']);
	});
});
