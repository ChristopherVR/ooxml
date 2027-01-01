// @vitest-environment jsdom
import type { OpenEmbeddedDocumentDetail } from 'ooxml-core/embedding';
import { encodePng } from 'ooxml-core/drawingml';
import { createEditSession, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import {
	bindWorkbookSession,
	sharedWorkbook,
	type WorkbookCollabHost,
} from 'ooxml-core/xlsx/collab';
import { afterEach, expect, it, vi } from 'vitest';
import * as Y from 'yjs';
import { localObjectCommands } from './local-object';
import { insertOfficeObject, openEmbeddedObject } from './office-object';
import { createTestContext } from './test-support';

const raster = vi.hoisted(() => ({ invalid: false }));
vi.mock('../../picture-svg', () => ({
	rasterizeSvg: async (svg: Uint8Array) => ({
		png: raster.invalid ? svg : encodePng(1, 1, Uint8Array.of(10, 20, 30)),
		width: 1,
		height: 1,
	}),
}));

afterEach(() => {
	raster.invalid = false;
	document.body.replaceChildren();
});

/** A workbook in a page that opens embedded files in an editor of its own. */
function editor() {
	const ctx = createTestContext();
	const opened: OpenEmbeddedDocumentDetail[] = [];
	ctx.host.addEventListener('file-command', (event) => {
		event.preventDefault();
		opened.push((event as CustomEvent<OpenEmbeddedDocumentDetail>).detail);
	});
	const insert = async () => {
		const done = insertOfficeObject(ctx);
		ctx.root
			.querySelector('office-ui-dialog-footer')!
			.dispatchEvent(new CustomEvent('office-dialog-footer-request', { detail: { id: 'insert' } }));
		await done;
	};
	const object = () => {
		const drawing = ctx.workbook()?.sheets[0]?.drawings[0];
		if (drawing?.kind !== 'embeddedObject') throw new Error('Missing embedded object');
		return drawing;
	};
	const file = () => ctx.workbook()?.source?.parts.get(object().partName);
	return { ctx, opened, insert, object, file };
}

async function withText(bytes: Uint8Array, text: string): Promise<Uint8Array> {
	const workbook = await loadXlsx(bytes);
	createEditSession(workbook).setCellInput(0, 0, 0, text);
	return saveXlsx(workbook);
}

it('creates a worksheet, opens it, and stores each edit as one undo step', async () => {
	const { ctx, opened, insert, object, file } = editor();
	await insert();
	expect(object()).toMatchObject({ progId: 'Excel.Sheet.12', showContent: true });
	expect(ctx.selection.get().drawing).toBe(0);
	expect(ctx.toasts).toEqual([]);
	expect(opened).toHaveLength(1);
	const empty = file();
	expect(opened[0]!.bytes).toEqual(empty);

	const first = await withText(opened[0]!.bytes, 'First');
	await opened[0]!.update!(first);
	expect(file()).toEqual(first);
	const second = await withText(first, 'Second');
	await opened[0]!.update!(second);
	expect(file()).toEqual(second);

	ctx.session()!.undo();
	expect(file()).toEqual(first);
	ctx.session()!.undo();
	expect(file()).toEqual(empty);
	ctx.session()!.redo();
	expect(file()).toEqual(first);
});

it('refuses an edit once the object is deleted', async () => {
	const { ctx, opened, insert } = editor();
	await insert();
	ctx.session()!.undo();
	expect(ctx.workbook()?.sheets[0]?.drawings).toHaveLength(0);
	await expect(opened[0]!.update!(await withText(opened[0]!.bytes, 'Late'))).rejects.toThrow(
		'Save a copy to keep your edits.',
	);
});

it('tells the embedded editor when a newer shared file is still unavailable', async () => {
	const { ctx, insert, opened, file } = editor();
	const doc = new Y.Doc();
	const room = bindWorkbookSession(
		{
			doc,
			synced: true,
			canWrite: () => true,
			on: () => () => undefined,
			updatePresence: () => undefined,
			peers: () => [],
		} as unknown as WorkbookCollabHost,
		ctx.session()!,
	);
	try {
		ctx.isCollaborating = () => true;
		await insert();
		const initial = file();
		const { objects } = sharedWorkbook(doc).parts;
		const key = [...objects.keys()].find((name) => !/[@+]$/.test(name))!;
		const item = objects.get(key) as Record<string, unknown>;
		objects.set(key, { ...item, file: 'f'.repeat(64) });
		const edited = await withText(opened[0]!.bytes, 'Pending');
		await expect(opened[0]!.update!(edited)).rejects.toThrow(
			'The latest shared file is unavailable',
		);
		expect(file()).toEqual(initial);
		expect(objects.size).toBe(3);
		objects.set(key, item);
		await opened[0]!.update!(edited);
		expect(file()).toEqual(edited);
	} finally {
		room.dispose();
		doc.destroy();
	}
});

it('inserts and edits a shareable object without a local-only warning', async () => {
	const { ctx, insert, opened, file } = editor();
	ctx.isCollaborating = () => true;
	await insert();
	const edited = await withText(opened[0]!.bytes, 'Shared');
	await opened[0]!.update!(edited);
	expect(file()).toEqual(edited);
	expect(ctx.toasts).toEqual([]);
});

it('warns when a valid file exceeds the shared sheet’s object limit', async () => {
	const { ctx, insert, object, file } = editor();
	await insert();
	const first = object();
	const book = ctx.workbook()!;
	const bytes = file()!;
	for (let n = 2; n <= 512; n++) {
		const partName = `xl/embeddings/oleObject${n}.xlsx`;
		book.source!.parts.set(partName, bytes);
		book.sheets[0]!.drawings.push({ ...first, partName });
	}
	ctx.isCollaborating = () => true;
	await insert();
	expect(ctx.toasts).toEqual([
		{
			message: 'This object is only on this device. Collaborators do not see it.',
			kind: 'warning',
		},
	]);
});

it('warns once per editing session when the room cannot carry the preview', async () => {
	raster.invalid = true;
	const { ctx, insert, object, opened } = editor();
	const told = {
		message: 'This object is only on this device. Collaborators do not see it.',
		kind: 'warning',
	};
	ctx.isCollaborating = () => true;
	await insert();
	await opened[0]!.update!(await withText(opened[0]!.bytes, 'First'));
	expect(ctx.toasts).toEqual([told]);
	await openEmbeddedObject(ctx, object());
	expect(ctx.toasts).toEqual([told]);
	await opened[1]!.update!(await withText(opened[1]!.bytes, 'Second'));
	expect(ctx.toasts).toEqual([told, told]);
});

it('refuses a new object on a protected sheet, and opens an old one as a copy', async () => {
	const { ctx, opened, insert, object } = editor();
	await insert();
	const command = localObjectCommands().find(({ id }) => id === 'insert.object')!;
	const reason = () => {
		const { unavailable } = command;
		return typeof unavailable === 'function' ? unavailable(ctx) : unavailable;
	};
	expect(reason()).toBeUndefined();
	ctx.workbook()!.sheets[0]!.protection = { sheet: true };
	expect(reason()).toBe('This sheet or workbook is protected.');
	expect(command.enabled?.(ctx)).toBe(false);
	await openEmbeddedObject(ctx, object());
	expect(opened[1]!.bytes).toEqual(opened[0]!.bytes);
	expect(opened[1]!.update).toBeUndefined();
});
