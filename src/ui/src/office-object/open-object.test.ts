// @vitest-environment jsdom
import type { OpenEmbeddedDocumentDetail } from 'ooxml-core/embedding';
import { createOfficeObject } from 'ooxml-core/office-object';
import { createEditSession, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { openOfficeObject, type EditedObject, type OpenOfficeObject } from './index';

vi.mock('../picture-svg', () => ({
	rasterizeSvg: async (svg: Uint8Array) => ({ png: svg, width: 1, height: 1 }),
}));

let host: HTMLElement;
beforeEach(() => {
	host = document.body.appendChild(document.createElement('div'));
});
afterEach(() => {
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const object = (bytes: Uint8Array, more: Partial<OpenOfficeObject> = {}): OpenOfficeObject => ({
	path: 'word/embeddings/one.xlsx',
	name: 'Budget: 2026',
	kind: 'xlsx',
	bytes,
	asIcon: false,
	locale: 'en',
	...more,
});

/** A host that opens embedded files: it takes the request, as the suite does. */
function taking(target: EventTarget): OpenEmbeddedDocumentDetail[] {
	const taken: OpenEmbeddedDocumentDetail[] = [];
	target.addEventListener('file-command', (event) => {
		event.preventDefault();
		taken.push((event as CustomEvent<OpenEmbeddedDocumentDetail>).detail);
	});
	return taken;
}

async function withCell(bytes: Uint8Array, row: number, col: number): Promise<Uint8Array> {
	const workbook = await loadXlsx(bytes);
	createEditSession(workbook).setCellInput(0, row, col, 'Hello');
	return saveXlsx(workbook);
}

it('asks the host for an editor and gives it a copy of the file', async () => {
	const bytes = await createOfficeObject('xlsx');
	const taken = taking(host);
	await openOfficeObject(host, object(bytes, { apply: () => true }));
	expect(taken).toHaveLength(1);
	expect(taken[0]).toMatchObject({
		command: 'openEmbeddedDocument',
		path: 'word/embeddings/one.xlsx',
		fileName: 'Budget  2026.xlsx',
	});
	expect(taken[0]!.bytes).toEqual(bytes);
	expect(taken[0]!.bytes).not.toBe(bytes);
	expect(document.querySelector('office-ui-message-dialog')).toBeNull();
});

it('stores what the editor saves with a new picture and the new size', async () => {
	const bytes = await createOfficeObject('xlsx');
	const taken = taking(host);
	const stored: EditedObject[] = [];
	await openOfficeObject(
		host,
		object(bytes, {
			apply: (edited) => {
				stored.push(edited);
				return true;
			},
		}),
	);
	await taken[0]!.update!(await withCell(bytes, 0, 0));
	// Another save of the same editor: the sheet has grown from A1:G10 to A1:G20.
	await taken[0]!.update!(await withCell(bytes, 19, 0));
	expect(stored.map(({ scaleX, scaleY }) => [scaleX, scaleY])).toEqual([
		[1, 1],
		[1, 2],
	]);
	expect(new TextDecoder().decode(stored[0]!.preview)).toContain('>Hello</text>');
	expect((await loadXlsx(stored[1]!.bytes)).oleSize).toBe('A1:G20');
});

it('refuses what is no such file, and says when the object is gone', async () => {
	const bytes = await createOfficeObject('xlsx');
	const taken = taking(host);
	const apply = vi.fn(() => false);
	await openOfficeObject(host, object(bytes, { apply }));
	await expect(taken[0]!.update!(await createOfficeObject('docx'))).rejects.toThrow('file type');
	await expect(taken[0]!.update!(new Uint8Array())).rejects.toThrow('could not be stored');
	expect(apply).not.toHaveBeenCalled();
	await expect(taken[0]!.update!(bytes)).rejects.toThrow('Save a copy to keep your edits.');
});

it('gives no way to store an object of a document that cannot be edited', async () => {
	const taken = taking(host);
	await openOfficeObject(host, object(await createOfficeObject('xlsx')));
	expect(taken[0]!.update).toBeUndefined();
});

it('says that no host has an editor for it, and saves a copy when asked', async () => {
	const click = vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
	vi.spyOn(URL, 'createObjectURL').mockReturnValue('blob:test');
	const opened = openOfficeObject(host, object(await createOfficeObject('xlsx')));
	await vi.waitFor(() => expect(document.querySelector('office-ui-message-dialog')).not.toBeNull());
	const dialog = document.querySelector<HTMLElement & { heading: string; message: string }>(
		'office-ui-message-dialog',
	)!;
	expect(dialog.heading).toBe('No editor for this object');
	expect(dialog.message).toContain('This page cannot edit "Budget: 2026" (Excel Worksheet).');
	expect(click).not.toHaveBeenCalled();
	await vi.waitFor(() =>
		expect(dialog.shadowRoot?.querySelectorAll('button').length).toBeGreaterThan(0),
	);
	const save = [...dialog.shadowRoot!.querySelectorAll('button')].find(
		(button) => button.textContent?.trim() === 'Save a Copy',
	);
	save!.click();
	await opened;
	expect(click).toHaveBeenCalledOnce();
	expect((click.mock.contexts[0] as HTMLAnchorElement).download).toBe('Budget  2026.xlsx');
});
