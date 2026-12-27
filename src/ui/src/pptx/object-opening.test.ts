// @vitest-environment jsdom
import type { OpenEmbeddedDocumentDetail } from 'ooxml-core/embedding';
import { createOfficeObject } from 'ooxml-core/office-object';
import type { OlePptxElement, PptxElement } from 'ooxml-core/pptx';
import { createEditSession, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { isOpenableObject, openSlideObject, type SlideObjectPorts } from './object-opening';

vi.mock(import('../picture-svg'), () => ({
	rasterizeSvg: async (svg: Uint8Array) => ({ png: svg, width: 1, height: 1 }),
}));

const MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const asDataUrl = (bytes: Uint8Array) =>
	`data:${MIME};base64,${btoa(String.fromCharCode(...bytes))}`;

let bytes: Uint8Array;
let edited: Uint8Array;
beforeAll(async () => {
	bytes = await createOfficeObject('xlsx');
	const workbook = await loadXlsx(bytes);
	createEditSession(workbook).setCellInput(0, 0, 0, 'Edited');
	edited = await saveXlsx(workbook);
	// The code that a first press loads, which takes seconds when nothing is transformed yet.
	await import('./on-demand');
}, 180_000);
afterEach(() => document.body.replaceChildren());

const object = (id: string, more: Partial<OlePptxElement> = {}): OlePptxElement => ({
	id,
	type: 'ole',
	x: 0,
	y: 0,
	width: 448,
	height: 200,
	oleObjectType: 'excel',
	oleProgId: 'Excel.Sheet.12',
	oleFileExtension: 'xlsx',
	oleName: 'Budget',
	oleEmbeddedData: asDataUrl(bytes),
	...more,
});

/** A slide in a page that opens embedded files in an editor of its own. */
function slide(element: OlePptxElement) {
	const elements = new Map<string, PptxElement>([[element.id, element]]);
	const chrome = document.body.appendChild(document.createElement('div'));
	chrome.dataset.pptxEditorChrome = '';
	const node = chrome.appendChild(document.createElement('div'));
	const opened: OpenEmbeddedDocumentDetail[] = [];
	chrome.addEventListener('file-command', (event) => {
		event.preventDefault();
		opened.push((event as CustomEvent<OpenEmbeddedDocumentDetail>).detail);
	});
	const patches: Partial<PptxElement>[] = [];
	const ports: SlideObjectPorts = {
		find: (id) => elements.get(id),
		update(id, patch) {
			patches.push(patch);
			elements.set(id, { ...elements.get(id), ...patch } as PptxElement);
		},
		translate: () => undefined,
	};
	return { elements, node, opened, patches, open: () => openSlideObject(node, element, ports) };
}

describe('opening an embedded object', () => {
	it('opens only a file that an editor here can read', () => {
		expect(isOpenableObject(object('a'))).toBeTruthy();
		expect(isOpenableObject(object('a', { oleFileExtension: 'VSDX' }))).toBeTruthy();
		expect(isOpenableObject(object('a', { oleFileExtension: 'xlsm' }))).toBeFalsy();
		expect(isOpenableObject(object('a', { isLinked: true }))).toBeFalsy();
		expect(isOpenableObject({ ...object('a'), oleEmbeddedData: '' })).toBeFalsy();
		expect(isOpenableObject(undefined)).toBeFalsy();
	});

	it('leaves the press to something else when there is nothing to open', () => {
		const { open, opened } = slide(object('none', { oleFileExtension: 'bin' }));
		expect(open()).toBeFalsy();
		expect(opened).toHaveLength(0);
	});

	it('opens a file once for one double press', async () => {
		const { open, opened } = slide(object('twice'));
		expect(open()).toBeTruthy();
		expect(open()).toBeTruthy();
		await vi.waitFor(() => expect(opened).toHaveLength(1));
		expect(opened[0]!.fileName).toBe('Budget.xlsx');
		expect(opened[0]!.bytes).toStrictEqual(bytes);
		await new Promise((resolve) => {
			setTimeout(resolve, 50);
		});
		expect(opened).toHaveLength(1);
	});

	it('stores each edit with its picture as one change, and none over another one', async () => {
		const { elements, open, opened, patches } = slide(object('edit'));
		open();
		await vi.waitFor(() => expect(opened).toHaveLength(1));
		await opened[0]!.update!(edited);
		expect(patches).toHaveLength(1);
		const stored = elements.get('edit') as OlePptxElement;
		expect(stored.oleEmbeddedData).toBe(asDataUrl(edited));
		const picture = atob(stored.previewImageData!.split(',')[1]!);
		expect(picture).toContain('>Edited</text>');
		expect([stored.width, stored.height]).toStrictEqual([448, 200]);

		// Someone else, or an undo, changes the file while it is open.
		elements.set('edit', object('edit'));
		await expect(opened[0]!.update!(edited)).rejects.toThrow('Save a copy to keep your edits.');
		expect(patches).toHaveLength(1);
	});
});
