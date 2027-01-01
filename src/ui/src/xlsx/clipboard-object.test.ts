import { afterEach, expect, it, vi } from 'vitest';
import { encodePng } from 'ooxml-core/drawingml';
import { embeddableOfficePackageFormat } from 'ooxml-core/opc';
import { createWorkbook, getCell, loadXlsx, pictureAnchorAt, saveXlsx } from 'ooxml-core/xlsx';
import { clipboardCommands } from 'ooxml-core/xlsx/ui';
import { createGridClipboard } from './clipboard';
import { gridCommands } from './grid/grid-commands';
import { createTestContext } from './grid/test-context';
import { provideCustomization, resolveExcelCustomization } from './customization';

afterEach(() => {
	document.body.replaceChildren();
	vi.unstubAllGlobals();
});

const preview = encodePng(1, 1, Uint8Array.of(20, 95, 140));

async function setup() {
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
	const data = new Map<string, string>();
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

it('never takes a cut or a mixed selection from the cells beneath an object', async () => {
	const { ctx, sheet, send, data, clipboard } = await setup();
	clipboard.prepareNativeCopy(true);
	send('cut');
	expect(data.size).toBe(0);
	expect(clipboard.internal()).toBeUndefined();
	expect(getCell(sheet, 0, 0)?.value).toBe('Private cell');
	ctx.selection.set({ drawing: 0, drawings: [1, 0] });
	send('copy');
	expect(data.size).toBe(0);
	expect(clipboard.marquee()).toBeUndefined();
	expect(sheet.drawings).toHaveLength(1);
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
