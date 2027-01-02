import { afterEach, expect, it, vi } from 'vitest';
import { encodePng } from 'ooxml-core/drawingml';
import { embeddableOfficePackageFormat } from 'ooxml-core/opc';
import { createWorkbook, getCell, loadXlsx, pictureAnchorAt, saveXlsx } from 'ooxml-core/xlsx';
import { clipboardCommands } from 'ooxml-core/xlsx/ui';
import { createGridClipboard } from './clipboard';
import {
	editorLeft,
	heldObjects,
	holdObjects,
	pageEditors,
	pastesAsPicture,
} from './clipboard-object';
import { clickButton, inputByLabel, waitForDialog } from './commands/test-support';
import { registerToolDialogs } from './dialogs/register-tools';
import { gridCommands } from './grid/grid-commands';
import { createTestContext } from './grid/test-context';
import { provideCustomization, resolveExcelCustomization } from './customization';

afterEach(() => {
	document.body.replaceChildren();
	// The page keeps what was copied last.
	holdObjects(undefined);
	vi.unstubAllGlobals();
});

const preview = encodePng(1, 1, Uint8Array.of(20, 95, 140));

/** `data` is the system clipboard, which editors on one page share. */
async function setup(data = new Map<string, string>()) {
	const ctx = createTestContext(createWorkbook({ sheets: ['From', 'To'] }));
	const session = ctx.session()!;
	const book = session.workbook;
	const sheet = book.sheets[0]!;
	session.setCellValue(0, 0, 0, 'Private cell');
	const bytes = await saveXlsx(createWorkbook({ sheets: ['Attachment'] }));
	const drawing = session.insertLocalObject(0, {
		kind: 'object',
		name: 'Report.xlsx',
		format: embeddableOfficePackageFormat('xlsx')!,
		bytes,
		preview,
		anchor: pictureAnchorAt({ row: 2, col: 1 }, 143, 70),
		showContent: true,
	});
	ctx.selection.set({ drawing });
	const sink = document.createElement('textarea');
	const selectRange = vi.fn();
	const clipboard = createGridClipboard({
		ctx,
		sink,
		isEditing: () => false,
		setMarquee: () => undefined,
		selectRange,
	});
	const send = (type: string) => {
		const event = new Event(type, { cancelable: true });
		Object.defineProperty(event, 'clipboardData', {
			value: {
				setData: (mime: string, text: string) => data.set(mime, text),
				getData: (mime: string) => data.get(mime) ?? '',
			},
		});
		sink.dispatchEvent(event);
		expect(event.defaultPrevented).toBe(true);
	};
	return { ctx, session, book, sheet, bytes, clipboard, send, data, selectRange };
}

it('Ctrl+C and Ctrl+V copy the selected embedded file and leave the cell behind it alone', async () => {
	const { ctx, session, sheet, book, clipboard, send, data, bytes, selectRange } = await setup();
	clipboard.prepareNativeCopy(false);
	send('copy');
	send('paste');
	expect(sheet.drawings).toHaveLength(2);
	expect(ctx.selection.get().drawing).toBe(1);
	expect(selectRange).not.toHaveBeenCalled();
	expect(clipboard.marquee()).toBeUndefined();
	expect(getCell(sheet, 0, 0)?.value).toBe('Private cell');
	expect([...data.values()].join('')).not.toMatch(/Private cell|Report.xlsx|base64|embeddings/);
	const [source, copy] = sheet.drawings;
	if (source?.kind !== 'embeddedObject' || copy?.kind !== 'embeddedObject')
		throw new Error('No copy');
	expect(copy.partName).not.toBe(source.partName);
	// The duplicate starts 12 points (16 pixels) below and beside the selected object.
	expect(copy.anchor.from).toEqual({ row: 2, col: 1, rowOffset: 152400, colOffset: 152400 });
	expect(copy.showContent).toBe(true);
	expect(book.source?.parts.get(copy.partName)).toEqual(bytes);
	session.undo();
	expect(sheet.drawings).toHaveLength(1);
	session.redo();
	const reloaded = await loadXlsx(await saveXlsx(book));
	expect(reloaded.sheets[0]?.drawings).toHaveLength(2);
	for (const item of reloaded.sheets[0]!.drawings) {
		if (item.kind !== 'embeddedObject') throw new Error('No embedded file');
		expect(reloaded.source?.parts.get(item.partName)).toEqual(bytes);
		expect(reloaded.source?.parts.get(item.previewPartName)).toEqual(preview);
	}
});

it('pastes the snapshot at the chosen cell on another sheet even after the source changes', async () => {
	const { ctx, session, book, bytes, send } = await setup();
	send('copy');
	session.replaceEmbeddedObject(0, 0, {
		bytes: await saveXlsx(createWorkbook({ sheets: ['Later'] })),
		preview: encodePng(1, 1, Uint8Array.of(180, 30, 20)),
	});
	ctx.setActiveSheet(1);
	const cell = { row: 6, col: 3 };
	ctx.selection.set({ sheet: 1, active: cell, ranges: [{ start: cell, end: cell }] });
	send('paste');
	const [copy] = book.sheets[1]!.drawings;
	expect(copy).toMatchObject({ kind: 'embeddedObject', anchor: pictureAnchorAt(cell, 143, 70) });
	if (copy?.kind !== 'embeddedObject') throw new Error('No copy');
	expect(book.source?.parts.get(copy.partName)).toEqual(bytes);
	expect(book.source?.parts.get(copy.previewPartName)).toEqual(preview);
	expect(getCell(book.sheets[1]!, 6, 3)).toBeUndefined();
});

it('warns when a pasted copy cannot reach the other editors', async () => {
	const { ctx, sheet, send, book } = await setup();
	ctx.isCollaborating = () => true;
	send('copy');
	send('paste');
	expect(ctx.toasts).toEqual([]);
	const source = sheet.drawings[0]!;
	if (source.kind !== 'embeddedObject') throw new Error('Missing file');
	book.source!.parts.set(source.previewPartName, Uint8Array.of(7));
	ctx.selection.set({ drawing: 0, drawings: [0] });
	send('copy');
	send('paste');
	expect(sheet.drawings).toHaveLength(3);
	expect(ctx.toasts).toEqual(['This object is only on this device. Collaborators do not see it.']);
});

it('respects copy capability, read-only mode and protection of objects', async () => {
	const { ctx, clipboard, sheet, send, data } = await setup();
	provideCustomization(ctx, () => resolveExcelCustomization({ capabilities: { copy: false } }));
	send('copy');
	expect(data.size).toBe(0);
	provideCustomization(ctx, () => resolveExcelCustomization({}));
	send('copy');
	ctx.setReadOnly(true);
	send('paste');
	ctx.setReadOnly(false);
	sheet.protection = { sheet: true };
	send('paste');
	expect(sheet.drawings).toHaveLength(1);
	expect(ctx.toasts).toContain('This sheet or workbook is protected.');
	sheet.protection.allow = ['objects'];
	expect(
		clipboard.paste({ text: data.get('text/plain')!, html: data.get('text/html')! }, 'values'),
	).toBe(false);
	send('paste');
	expect(sheet.drawings).toHaveLength(2);
});

it('keeps an internal copy for ribbon Paste if the browser refuses clipboard access', async () => {
	const { ctx, session, clipboard, sheet } = await setup();
	const copyCells = vi.spyOn(session, 'copy');
	ctx.commands.registerAll(clipboardCommands());
	ctx.commands.registerAll(
		gridCommands({
			clipboard,
			cancelEdit() {},
			isEditing: () => false,
			selectAll() {},
			openValidationList: () => false,
		}),
	);
	const blocked = async () => {
		throw new Error('Blocked');
	};
	vi.stubGlobal('navigator', { clipboard: { read: blocked, writeText: blocked } });
	await ctx.commands.run('home.copy');
	expect(copyCells).not.toHaveBeenCalled();
	session.deleteDrawing(0, 0);
	await ctx.commands.run('home.paste');
	await ctx.commands.run('home.paste');
	expect(sheet.drawings).toHaveLength(2);
	expect(clipboard.internal()).toBeUndefined();
	copyCells.mockRestore();
});

/** A second file below and beside the first one, and a picture after them. */
async function more({ session }: Awaited<ReturnType<typeof setup>>) {
	const second = session.insertLocalObject(0, {
		kind: 'object',
		name: 'Second.xlsx',
		format: embeddableOfficePackageFormat('xlsx')!,
		bytes: await saveXlsx(createWorkbook({ sheets: ['Second'] })),
		preview,
		anchor: pictureAnchorAt({ row: 4, col: 2 }, 80, 40),
	});
	session.addImage(0, preview, 'image/png', pictureAnchorAt({ row: 9, col: 1 }, 20, 20));
	return second;
}

const firstCells = (drawings: readonly { anchor: { from: { row: number; col: number } } }[]) =>
	drawings.map(({ anchor }) => [anchor.from.row, anchor.from.col]);

it('cuts the selected files, not the cells behind them, and pastes them in one step', async () => {
	const at = await setup();
	const { ctx, session, sheet, book, clipboard, send, data } = at;
	const second = await more(at);
	ctx.selection.set({ drawing: 0, drawings: [second, 0] });
	clipboard.prepareNativeCopy(true);
	send('cut');
	expect(sheet.drawings.map((drawing) => drawing.kind)).toEqual(['image']);
	expect(ctx.selection.get().drawing).toBeUndefined();
	expect([...data.values()].join('')).not.toMatch(/Private cell|Report.xlsx|Second.xlsx/);
	expect(getCell(sheet, 0, 0)?.value).toBe('Private cell');
	session.undo();
	expect(sheet.drawings).toHaveLength(3);
	session.redo();
	ctx.setActiveSheet(1);
	const cell = { row: 10, col: 5 };
	ctx.selection.set({ sheet: 1, active: cell, ranges: [{ start: cell, end: cell }] });
	send('paste');
	const target = book.sheets[1]!;
	expect(target.drawings).toMatchObject([{ name: 'Report.xlsx' }, { name: 'Second.xlsx' }]);
	expect(firstCells(target.drawings)).toEqual([
		[10, 5],
		[12, 6],
	]);
	expect(ctx.selection.get()).toMatchObject({ drawing: 1, drawings: [0, 1] });
	session.undo();
	expect(target.drawings).toHaveLength(0);
	session.undo();
	expect(sheet.drawings).toHaveLength(3);
});

/** The async clipboard of the ribbon's Cut: `write` decides when and whether it works. */
function stubWrite(write: () => Promise<void>) {
	vi.stubGlobal('ClipboardItem', class {});
	vi.stubGlobal('navigator', { clipboard: { write } });
}
const NOT_CUT = 'The selected objects could not be cut. Try again with Ctrl+X.';

it.each([
	['refuses the write', { write: () => Promise.reject(new Error('Blocked')) }],
	['takes only text', { writeText: async () => undefined }],
	['has no clipboard', undefined],
])('ribbon Cut leaves the files in place when the browser %s', async (_name, clipboardApi) => {
	const { ctx, session, sheet, clipboard } = await setup();
	vi.stubGlobal('ClipboardItem', class {});
	vi.stubGlobal('navigator', { clipboard: clipboardApi });
	expect(await clipboard.writeSystem(true)).toBe(false);
	expect(sheet.drawings).toMatchObject([{ name: 'Report.xlsx' }]);
	expect(ctx.selection.get().drawing).toBe(0);
	expect(ctx.toasts).toEqual([NOT_CUT]);
	// The step before the cut is still the insertion, and the page can paste what it holds.
	expect(heldObjects()?.clip).toHaveLength(1);
	session.undo();
	expect(sheet.drawings).toHaveLength(0);
});

it('ribbon Cut takes the files it copied, wherever they are once the clipboard is written', async () => {
	const at = await setup();
	const { ctx, session, sheet, clipboard } = at;
	const second = await more(at);
	ctx.selection.set({ drawing: second, drawings: [second] });
	stubWrite(async () => {
		expect(sheet.drawings).toHaveLength(3);
		session.deleteDrawing(0, 0);
	});
	expect(await clipboard.writeSystem(true)).toBe(true);
	expect(sheet.drawings.map((drawing) => drawing.kind)).toEqual(['image']);
	expect(ctx.selection.get().drawing).toBeUndefined();
	expect(ctx.toasts).toEqual([]);
	expect(heldObjects()?.clip).toMatchObject([{ object: { name: 'Second.xlsx' } }]);
});

it('ribbon Cut takes nothing when the file or the sheet changed during the wait', async () => {
	const { ctx, session, sheet, clipboard } = await setup();
	const later = await saveXlsx(createWorkbook({ sheets: ['Later'] }));
	stubWrite(async () => session.replaceEmbeddedObject(0, 0, { bytes: later, preview }));
	expect(await clipboard.writeSystem(true)).toBe(false);
	stubWrite(async () => ctx.setActiveSheet(1));
	expect(await clipboard.writeSystem(true)).toBe(false);
	ctx.setActiveSheet(0);
	ctx.selection.set({ drawing: 0, drawings: [0] });
	stubWrite(async () => void (sheet.protection = { sheet: true }));
	expect(await clipboard.writeSystem(true)).toBe(false);
	expect(sheet.drawings).toHaveLength(1);
	expect(ctx.toasts).toEqual([NOT_CUT, NOT_CUT, NOT_CUT]);
});

it('ribbon Cut leaves the files when something else was copied during the wait', async () => {
	const { ctx, sheet, clipboard } = await setup();
	stubWrite(async () => holdObjects(undefined));
	expect(await clipboard.writeSystem(true)).toBe(false);
	expect(sheet.drawings).toHaveLength(1);
	expect(ctx.toasts).toEqual([]);
});

it('does nothing on the key press alone, as when a Mac gets Ctrl+X', async () => {
	const { clipboard, sheet, send } = await setup();
	clipboard.prepareNativeCopy(true);
	expect(sheet.drawings).toHaveLength(1);
	expect(heldObjects()).toBeUndefined();
	send('cut');
	expect(sheet.drawings).toHaveLength(0);
});

it('offers no picture for a preview that the grid cannot draw as one', async () => {
	const { ctx, sheet, send } = await setup();
	const offered = (type: string) => {
		const [object] = sheet.drawings;
		if (object?.kind !== 'embeddedObject') throw new Error('No file');
		object.previewContentType = type;
		send('copy');
		return pastesAsPicture(heldObjects()!);
	};
	expect(['image/x-emf', 'image/x-wmf'].map(offered)).toEqual([false, false]);
	expect(['image/png', 'image/jpeg', 'image/tiff'].map(offered)).toEqual([true, true, true]);
	expect(ctx.toasts).toEqual([]);
});

it('lets go of the files with the last editor of the page', async () => {
	const { send } = await setup();
	pageEditors.clear();
	const [one, two] = [{}, {}];
	pageEditors.add(one).add(two);
	send('copy');
	editorLeft(one);
	expect(heldObjects()).toBeDefined();
	editorLeft(two);
	expect(heldObjects()).toBeUndefined();
});

it('refuses a selection of files and other drawings together', async () => {
	const at = await setup();
	const { ctx, sheet, send, data, clipboard } = at;
	await more(at);
	ctx.selection.set({ drawing: 0, drawings: [2, 0] });
	for (const type of ['copy', 'cut']) send(type);
	expect(data.size).toBe(0);
	expect(clipboard.marquee()).toBeUndefined();
	expect(clipboard.internal()).toBeUndefined();
	expect(sheet.drawings).toHaveLength(3);
	expect(ctx.toasts).toEqual(
		Array(2).fill('Select only embedded objects to copy or cut them together.'),
	);
});

it('cuts nothing from a protected sheet, and only copies from a workbook that is read', async () => {
	const { ctx, sheet, send, data } = await setup();
	sheet.protection = { sheet: true };
	send('cut');
	expect(data.size).toBe(0);
	expect(ctx.toasts).toEqual(['This sheet or workbook is protected.']);
	expect(ctx.selection.get().drawing).toBe(0);
	delete sheet.protection;
	ctx.setReadOnly(true);
	send('cut');
	expect(heldObjects()?.clip).toHaveLength(1);
	expect(sheet.drawings).toHaveLength(1);
});

it('keeps the files that were cut when a paste is refused', async () => {
	const { ctx, sheet, send } = await setup();
	send('cut');
	sheet.protection = { sheet: true };
	send('paste');
	expect(sheet.drawings).toHaveLength(0);
	delete sheet.protection;
	send('paste');
	expect(sheet.drawings).toMatchObject([{ name: 'Report.xlsx' }]);
	expect(ctx.toasts).toEqual(['This sheet or workbook is protected.']);
});

it('pastes in another workbook of the page after the first editor has closed', async () => {
	const from = await setup();
	const to = await setup(from.data);
	from.send('cut');
	from.clipboard.destroy();
	from.sheet.drawings.length = 0;
	from.book.source!.parts.clear();
	to.ctx.selection.set({ drawing: undefined });
	to.send('paste');
	expect(to.sheet.drawings).toMatchObject([{ name: 'Report.xlsx' }, { name: 'Report.xlsx' }]);
	const pasted = to.sheet.drawings[1]!;
	if (pasted.kind !== 'embeddedObject') throw new Error('No file');
	expect(to.book.source?.parts.get(pasted.partName)).toEqual(from.bytes);
	expect(to.session.undo()).toBe(true);
	expect(to.sheet.drawings).toHaveLength(1);
	// Copying cells in any editor lets go of the files. The marker alone then pastes nothing.
	const stale = { html: from.data.get('text/html')!, text: from.data.get('text/plain')! };
	to.send('copy');
	expect(heldObjects()).toBeUndefined();
	expect(to.clipboard.paste(stale)).toBe(false);
	expect(to.ctx.toasts).toEqual([
		'This embedded object is no longer available. Copy it again in this window.',
	]);
});

it('offers the object or its preview in Paste Special, and never the choices for cells', async () => {
	const { ctx, clipboard, sheet, send, data } = await setup();
	registerToolDialogs(ctx);
	ctx.commands.registerAll(clipboardCommands());
	ctx.commands.registerAll(
		gridCommands({
			clipboard,
			cancelEdit() {},
			isEditing: () => false,
			selectAll() {},
			openValidationList: () => false,
		}),
	);
	const read = async () => [
		{
			types: [...data.keys()],
			getType: async (type: string) => new Blob([data.get(type) ?? '']),
		},
	];
	vi.stubGlobal('navigator', { clipboard: { read } });
	const open = async (id: string) => {
		const done = ctx.commands.run(id);
		const dialog = await waitForDialog(ctx, 'paste-special');
		const labels = [...dialog.querySelectorAll('input')].map((i) => i.getAttribute('aria-label'));
		return { done, dialog, labels };
	};
	send('copy');
	for (const id of ['home.paste-special', 'edit.paste-special']) {
		const { done, dialog, labels } = await open(id);
		expect(labels).toEqual(['Embedded Object', 'Picture']);
		inputByLabel(dialog, 'Picture').click();
		clickButton(dialog, 'OK');
		await done;
	}
	const kinds = sheet.drawings.map((drawing) => drawing.kind);
	expect(kinds).toEqual(['embeddedObject', 'image', 'image']);
	// Something else was copied since, outside the editor: the choices for cells are back.
	data.clear();
	data.set('text/plain', 'Text');
	const { dialog, done, labels } = await open('home.paste-special');
	expect(labels).toContain('Formulas');
	clickButton(dialog, 'Cancel');
	await done;
	expect(sheet.drawings).toHaveLength(3);
});

it('ignores stale object markers and lets a new cell copy replace the object', async () => {
	const { ctx, sheet, send, data, clipboard } = await setup();
	send('copy');
	const old = { html: data.get('text/html')!, text: data.get('text/plain')! };
	send('copy');
	expect(clipboard.paste(old)).toBe(false);
	expect(clipboard.paste({ text: '' })).toBe(false);
	expect(sheet.drawings).toHaveLength(1);
	ctx.selection.set({ drawing: undefined });
	send('copy');
	expect(data.get('text/plain')).toContain('Private cell');
	expect(clipboard.paste(old)).toBe(false);
	const cell = { row: 12, col: 1 };
	ctx.selection.set({ active: cell, ranges: [{ start: cell, end: cell }] });
	send('paste');
	expect(getCell(sheet, cell.row, cell.col)?.value).toBe('Private cell');
	expect(sheet.drawings).toHaveLength(1);
});

it('treats a plain label with no object marker as ordinary text', async () => {
	const { sheet, send, data, ctx, clipboard } = await setup();
	send('copy');
	const label = data.get('text/plain')!;
	vi.stubGlobal('navigator', { clipboard: { readText: async () => label } });
	const cell = { row: 8, col: 4 };
	ctx.selection.set({ drawing: undefined, active: cell, ranges: [{ start: cell, end: cell }] });
	expect(await clipboard.pasteSystem()).toBe(true);
	expect(getCell(sheet, cell.row, cell.col)?.value).toBe(label);
	expect(sheet.drawings).toHaveLength(1);
});

it('pastes the new cell while Page Layout is still replacing the old object on the system clipboard', async () => {
	const { ctx, sheet, clipboard, send, data } = await setup();
	send('copy');
	const stale = { html: data.get('text/html')!, text: data.get('text/plain')! };
	ctx.selection.set({ drawing: undefined });
	let finish!: () => void;
	const delayed = new Promise<void>((resolve) => {
		finish = resolve;
	});
	vi.stubGlobal('navigator', { clipboard: { writeText: () => delayed } });
	const writing = clipboard.writeSystem(false);
	const cell = { row: 3, col: 0 };
	ctx.selection.set({ active: cell, ranges: [{ start: cell, end: cell }] });
	expect(clipboard.paste(stale)).toBe(true);
	expect(getCell(sheet, cell.row, cell.col)?.value).toBe('Private cell');
	finish();
	expect(await writing).toBe(true);
	expect(clipboard.paste(stale)).toBe(false);
	expect(sheet.drawings).toHaveLength(1);
});

it('drops a pending ribbon paste if a different workbook opens during the read', async () => {
	const { ctx, book, clipboard, send, data } = await setup();
	send('copy');
	const later = createTestContext();
	const readText = async () => {
		ctx.session = later.session;
		ctx.workbook = later.workbook;
		ctx.notify();
		return data.get('text/plain')!;
	};
	vi.stubGlobal('navigator', { clipboard: { readText } });
	expect(await clipboard.pasteSystem()).toBe(false);
	expect(book.sheets[0]!.drawings).toHaveLength(1);
	expect(later.workbook()!.sheets[0]!.drawings).toHaveLength(0);
	expect(getCell(later.workbook()!.sheets[0]!, 0, 0)).toBeUndefined();
});
