// @vitest-environment jsdom
// Live changes of the Excel editor, with the real storage session, merger, reader and writer.
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, parseAddress } from 'ooxml-core/xlsx';
import type { EditSession } from 'ooxml-core/xlsx';
import { loadWorkbook, saveWorkbook } from 'ooxml-core/xlsx/load';
import type { LiveStatus } from '../files/live-document';
import { conflictDialog, sharedFile } from '../files/__fixtures__/shared-file';
import type { DocumentSaveMeta } from 'ooxml-core/embedding';
import { defineXlsxEditor, type XlsxEditorElement } from './component';
import type { EditorCore } from './editor-core';
import { runFileCommand } from './editor-files';
import { shellFixture } from './test-support/shell';

type Cells = Record<string, string>;
const at = (ref: string) => parseAddress(ref)!;
const write = (session: EditSession, cells: Cells) => {
	for (const [ref, text] of Object.entries(cells))
		session.setCellInput(0, at(ref).row, at(ref).col, text);
};
const valueOf = (core: Pick<EditorCore, 'workbook'>, ref: string, sheet = 0) =>
	core.workbook!.sheets[sheet]!.rows.get(at(ref).row)?.get(at(ref).col)?.value ?? null;

/** `bytes` after somebody else edited them. */
async function changed(bytes: Uint8Array, edit: (session: EditSession) => void) {
	const { core, host } = shellFixture(await loadWorkbook(bytes));
	edit(core.session!);
	const next = await saveWorkbook(core.workbook!, 'xlsx');
	host.remove();
	return next;
}
let base: Uint8Array;

type Options = { isLive?: boolean; canEdit?: boolean; bytes?: Uint8Array };
async function open({ isLive = true, canEdit = true, bytes = base }: Options = {}) {
	const file = sharedFile('Plan.xlsx', 'xlsx', bytes, { isLive });
	const element = document.createElement('xlsx-editor') as XlsxEditorElement;
	const statuses: LiveStatus[] = [];
	const commands: string[] = [];
	element.addEventListener('live-status', ({ detail }) => statuses.push(detail));
	element.addEventListener('file-command', ({ detail }) => commands.push(detail.command));
	document.body.append(element);
	const metas: DocumentSaveMeta[] = [];
	const { storage } = file.opened;
	const store = storage.save;
	storage.save = (data, meta) => {
		metas.push(meta);
		return store(data, meta);
	};
	await element.openCloudFile({ ...file.opened, canEdit });
	const core = (element as unknown as { core: EditorCore }).core;
	const bar = () => element.shadowRoot!.querySelector('office-ui-title-bar')!;
	if (isLive) await vi.waitFor(() => expect(file.followers()).toBe(1));
	return {
		file,
		element,
		core,
		statuses,
		commands,
		metas,
		bar,
		state: () => statuses.at(-1)?.state,
		root: element.shadowRoot!,
		theirs: async (edit: (session: EditSession) => void) =>
			file.changeRemotely(await changed(file.stored(), edit)),
		stored: async (ref: string, sheet = 0) =>
			valueOf({ workbook: await loadWorkbook(file.stored()) }, ref, sheet),
	};
}
const SLOW = { timeout: 15_000, interval: 30 };

beforeEach(async () => {
	defineXlsxEditor();
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
	base ??= await changed(
		await saveWorkbook(createWorkbook({ sheets: ['Plan', 'Notes'] }), 'xlsx'),
		(session) => write(session, { A1: 'one', A2: 'two', A3: '3', A4: '=A3*2', B9: 'far' }),
	);
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

describe('<xlsx-editor> live changes', () => {
	it('shows what others store without touching the selection, the undo steps or the saved state', async () => {
		const { core, element, theirs, statuses, metas, root } = await open();
		write(core.session!, { C5: 'mine' });
		await vi.waitFor(() => expect(metas).toHaveLength(1), SLOW);
		await vi.waitFor(() => expect(element.dirty).toBe(false), SLOW);
		element.select('B9');
		const { workbook } = core;
		const dirty = vi.fn();
		element.addEventListener('dirty-change', dirty);
		await theirs((session) => {
			session.insertRows(0, 1, 2);
			write(session, { A5: '10' });
		});
		await vi.waitFor(() => expect(valueOf(core, 'A5')).toBe(10), SLOW);
		expect(core.workbook).toBe(workbook);
		expect(valueOf(core, 'A6')).toBe(20);
		expect(element.getSelection()).toBe('B11');
		expect(element.dirty).toBe(false);
		expect(dirty).not.toHaveBeenCalled();
		await vi.waitFor(() => expect(statuses.at(-1)).toMatchObject({ state: 'live', received: 1 }));
		await vi.waitFor(() =>
			expect(root.querySelector('[data-live-updates]')!.textContent).toMatch(/changes by others/u),
		);

		// Mine moved with its row, and undoing it leaves theirs.
		expect(valueOf(core, 'C7')).toBe('mine');
		core.session!.undo();
		expect(valueOf(core, 'C7')).toBeNull();
		expect(valueOf(core, 'A5')).toBe(10);
		core.session!.redo();
		expect(valueOf(core, 'C7')).toBe('mine');
	}, 40_000);

	it('saves by itself, quietly, with what others stored meanwhile', async () => {
		const { core, element, file, theirs, stored, metas, commands, root } = await open();
		const shown = vi.fn();
		element.addEventListener('workbook-load', shown);
		await theirs((session) => write(session, { B2: 'theirs' }));
		write(core.session!, { C5: 'mine' });
		await vi.waitFor(() => expect(file.saves()).toBe(1), SLOW);
		await vi.waitFor(() => expect(element.dirty).toBe(false), SLOW);
		expect(metas[0]).toMatchObject({ reason: 'save', isAutomatic: true, fileName: 'Plan.xlsx' });
		expect(commands).toEqual([]);
		expect(shown).not.toHaveBeenCalled();
		expect(await stored('B2')).toBe('theirs');
		expect(await stored('C5')).toBe('mine');
		expect(valueOf(core, 'B2')).toBe('theirs');
		expect(core.session!.canUndo()).toBe(true);
		expect(root.querySelector('[data-save-notice]')).toBeNull();
	}, 40_000);

	it('tells of a version that was stored while a save by itself began', async () => {
		const { core, element, file, stored, statuses, root } = await open();
		const next = await changed(file.stored(), (session) => write(session, { B2: 'theirs' }));
		const store = ({ detail }: CustomEvent<LiveStatus>) => {
			if (detail.state !== 'saving') return;
			element.removeEventListener('live-status', store);
			file.changeRemotely(next);
		};
		element.addEventListener('live-status', store);
		write(core.session!, { C5: 'mine' });
		await vi.waitFor(() => expect(file.saves()).toBe(1), SLOW);
		await vi.waitFor(
			() => expect(statuses.at(-1)).toMatchObject({ state: 'live', received: 1 }),
			SLOW,
		);
		expect(valueOf(core, 'B2')).toBe('theirs');
		expect(await stored('C5')).toBe('mine');
		await vi.waitFor(() =>
			expect(root.querySelector('[data-live-updates]')!.textContent).toMatch(/changes by others/u),
		);
	}, 40_000);

	it('combines a save of the user with a newer version by the same operations', async () => {
		const { core, element, file, commands, stored } = await open();
		const { workbook } = core;
		const bytes = await changed(file.stored(), (session) => write(session, { B2: 'theirs' }));
		write(core.session!, { C5: 'mine' });
		file.changeRemotely(bytes);
		void core.commands.run('file.save');
		await vi.waitFor(() => expect(file.saves()).toBe(1), SLOW);
		await vi.waitFor(() => expect(element.dirty).toBe(false), SLOW);
		expect(commands).toEqual(['save']);
		expect(core.workbook).toBe(workbook);
		await vi.waitFor(() => expect(valueOf(core, 'B2')).toBe('theirs'), SLOW);
		expect(core.session!.canUndo()).toBe(true);
		expect(await stored('C5')).toBe('mine');
	}, 40_000);

	it('opens a version it cannot apply in place of the open one', async () => {
		const { core, element, theirs } = await open();
		element.setActiveSheet(1);
		element.select('B2');
		const { workbook } = core;
		await theirs((session) => {
			write(session, { A2: 'theirs' });
			// Another default format needs a session of its own.
			session.workbook.styles[0] = {
				...session.workbook.styles[0]!,
				font: { ...session.workbook.styles[0]!.font, size: 14 },
			};
		});
		await vi.waitFor(() => expect(valueOf(core, 'A2')).toBe('theirs'), SLOW);
		expect(core.workbook).not.toBe(workbook);
		expect(element.activeSheet).toBe(1);
		expect(element.getSelection()).toBe('B2');
		expect(element.dirty).toBe(false);
	}, 40_000);

	it('opens the whole version when applying it fails half way', async () => {
		vi.spyOn(console, 'error').mockImplementation(() => {});
		const { core, element, theirs } = await open();
		const { workbook, session } = core;
		session!.applyExternal = () => {
			workbook!.sheets[0]!.rows.clear();
			throw new Error('half');
		};
		await theirs((other) => write(other, { A2: 'theirs' }));
		await vi.waitFor(() => expect(valueOf(core, 'A2')).toBe('theirs'), SLOW);
		expect(valueOf(core, 'A1')).toBe('one');
		expect(core.workbook).not.toBe(workbook);
		expect(element.readOnly).toBe(false);
		expect(element.dirty).toBe(false);
	}, 40_000);

	it('shows changes in a read-only workbook and never saves it', async () => {
		const { core, element, theirs, metas } = await open({ canEdit: false });
		expect(element.readOnly).toBe(true);
		await theirs((session) => write(session, { A2: 'theirs' }));
		await vi.waitFor(() => expect(valueOf(core, 'A2')).toBe('theirs'), SLOW);
		expect(element.readOnly).toBe(true);
		expect(metas).toEqual([]);
	}, 40_000);

	it('keeps edits while the file is locked, says so, and saves them after', async () => {
		const { core, element, file, state, root, bar } = await open();
		file.lock(true);
		write(core.session!, { C5: 'mine' });
		await vi.waitFor(() => expect(state()).toBe('locked'), SLOW);
		expect(element.dirty).toBe(true);
		await vi.waitFor(() =>
			expect(root.querySelector('[data-live-notice]')!.children).toHaveLength(1),
		);
		await vi.waitFor(() =>
			expect((bar() as unknown as { state: { status: string } }).state.status).toBe(
				'Waiting to save',
			),
		);
		file.lock(false);
		await vi.waitFor(() => expect(file.saves()).toBe(1), SLOW);
		await vi.waitFor(() => expect(element.dirty).toBe(false), SLOW);
		await vi.waitFor(() =>
			expect(root.querySelector('[data-live-notice]')!.children).toHaveLength(0),
		);
	}, 40_000);

	it('leaves a conflict to File > Save, and goes on after it', async () => {
		const { core, element, theirs, state, root, stored } = await open();
		write(core.session!, { A2: 'mine' });
		await theirs((session) => write(session, { A2: 'theirs' }));
		await vi.waitFor(() => expect(state()).toBe('conflict'), SLOW);
		expect(valueOf(core, 'A2')).toBe('mine');
		expect(root.querySelector('office-ui-save-conflict')).toBeNull();
		void core.commands.run('file.save');
		(await conflictDialog(root)).choose('mine');
		await vi.waitFor(() => expect(element.dirty).toBe(false), SLOW);
		await vi.waitFor(() => expect(state()).toBe('live'), SLOW);
		expect(await stored('A2')).toBe('mine');
	}, 40_000);

	it('waits while a cell is edited', async () => {
		const { core, theirs } = await open();
		core.ctx.grid()!.beginEdit('dra');
		await theirs((session) => write(session, { A2: 'theirs' }));
		await new Promise((resolve) => setTimeout(resolve, 1500));
		expect(core.ctx.grid()!.isEditing()).toBe(true);
		expect(valueOf(core, 'A2')).toBe('two');
		core.ctx.grid()!.cancelEdit();
		await vi.waitFor(() => expect(valueOf(core, 'A2')).toBe('theirs'), SLOW);
	}, 40_000);

	it('is switched with AutoSave, which neither saves nor receives while off', async () => {
		const { core, element, file, theirs, state, bar } = await open();
		type Bar = { state: { autosave?: { enabled: boolean; stateLabel: string }; status: string } };
		const shown = () => (bar() as unknown as Bar).state;
		await vi.waitFor(() =>
			expect(shown().autosave).toMatchObject({ enabled: true, stateLabel: 'On' }),
		);
		expect(shown().status).toBe('Saved to OneDrive');
		bar().dispatchEvent(
			new CustomEvent('office-autosave-toggle', { bubbles: true, composed: true }),
		);
		expect(state()).toBe('off');
		expect(file.followers()).toBe(0);
		await vi.waitFor(() => expect(shown().autosave).toMatchObject({ enabled: false }));
		expect(shown().status).toBe('Saved');
		await theirs((session) => write(session, { A2: 'theirs' }));
		element.setLiveEnabled(true);
		await vi.waitFor(() => expect(valueOf(core, 'A2')).toBe('theirs'), SLOW);
	}, 40_000);

	it('remembers a switch made while it loads', async () => {
		const file = sharedFile('Plan.xlsx', 'xlsx', base, { isLive: true });
		const element = document.createElement('xlsx-editor') as XlsxEditorElement;
		const statuses: string[] = [];
		element.addEventListener('live-status', ({ detail }) => statuses.push(detail.state));
		document.body.append(element);
		element.addEventListener('workbook-load', () => element.setLiveEnabled(false));
		await element.openCloudFile(file.opened);
		await vi.waitFor(() => expect(statuses.at(-1)).toBe('off'));
		expect(file.followers()).toBe(0);
	});

	it('ends with the document, the element and in a room', async () => {
		const first = await open();
		first.element.newWorkbook();
		await vi.waitFor(() => expect(first.file.followers()).toBe(0));
		expect(first.state()).toBe('off');
		expect(first.root.querySelector('[data-live-updates]')).toBeNull();

		const second = await open();
		second.element.remove();
		await vi.waitFor(() => expect(second.file.followers()).toBe(0));
		document.body.append(second.element);
		await vi.waitFor(() => expect(second.file.followers()).toBe(1));
		second.core.collab.want({ roomId: 'room', provider: 'none' } as never);
		second.core.requestRender();
		await vi.waitFor(() => expect(second.file.followers()).toBe(0));
	});

	it('follows the copy after Save As', async () => {
		const { core, element, file, state, theirs } = await open();
		write(core.session!, { C5: 'mine' });
		const before = core.live.session;
		await runFileCommand(core, 'saveAs', 'Copy.xlsx');
		expect(file.copies.map(({ name }) => name)).toEqual(['Copy.xlsx']);
		expect(element.fileName).toBe('Copy.xlsx');
		await vi.waitFor(() => expect(core.live.session).toBeDefined());
		expect(core.live.session).not.toBe(before);
		await vi.waitFor(() => expect(file.followers()).toBe(1));
		await theirs((session) => write(session, { A2: 'theirs' }));
		await vi.waitFor(() => expect(valueOf(core, 'A2')).toBe('theirs'), SLOW);
		expect(valueOf(core, 'C5')).toBe('mine');
		expect(state()).toBe('live');
	}, 40_000);

	it('changes nothing for a storage without live changes', async () => {
		const { statuses, bar, core, metas } = await open({ isLive: false });
		write(core.session!, { A2: 'mine' });
		await new Promise((resolve) => setTimeout(resolve, 100));
		expect(core.live.session).toBeUndefined();
		expect(statuses).toEqual([]);
		expect(metas).toEqual([]);
		expect((bar() as unknown as { state: { autosave?: unknown } }).state.autosave).toBeUndefined();
	});

	it('never calls a workbook live that has edits it may not save by itself', async () => {
		const { core, element, statuses, file, theirs, state } = await open();
		core.workbook!.signatures = [{}] as never;
		await vi.waitFor(() => expect(state()).toBe('live'));
		write(core.session!, { C5: 'mine' });
		const from = statuses.length;
		await theirs((session) => write(session, { B2: 'theirs' }));
		await vi.waitFor(() => expect(valueOf(core, 'B2')).toBe('theirs'), SLOW);
		await new Promise((resolve) => setTimeout(resolve, 3_000));
		expect(element.dirty).toBe(true);
		expect(file.saves()).toBe(0);
		expect(statuses.slice(from).map((status) => status.state)).not.toContain('live');
	}, 40_000);

	it('does not announce a version with nothing new to see', async () => {
		const { core, theirs, state, root } = await open();
		await theirs((session) => session.setDocumentProperties({ keywords: 'budget' }));
		await vi.waitFor(() => expect(core.workbook!.properties.keywords).toBe('budget'), SLOW);
		await vi.waitFor(() => expect(state()).toBe('live'));
		expect(root.querySelector('[data-live-updates]')?.textContent ?? '').toBe('');
	}, 40_000);
});
