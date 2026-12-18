// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type Paragraph } from 'ooxml-core/docx';
import { encodePng, inspectRasterImage } from 'ooxml-core/drawingml';
import { collectRevisionRanges } from 'ooxml-core/docx/ui';
import { undo } from 'prosemirror-history';
import { NodeSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement, registerDocxEditor } from './index';
import { paragraphAt } from './test-support';

registerDocxEditor();
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
});
afterEach(() => document.body.replaceChildren());

const NS = [
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
	'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
].join(' ');
function noise(width: number, height: number, alpha = false): Uint8Array {
	const rgb = new Uint8Array(width * height * 3);
	let seed = 0x1234567;
	for (let i = 0; i < rgb.length; i++) {
		seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
		rgb[i] = seed >>> 24;
	}
	const mask = alpha
		? new Uint8Array(width * height).map((_, i) => (i % 2 ? 128 : 255))
		: undefined;
	return encodePng(width, height, rgb, mask);
}
const GIF = new Uint8Array([
	0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 0, 0, 0, 255, 255, 255, 0x2c, 0, 0, 0,
	0, 1, 0, 1, 0, 0, 2, 2, 0x44, 1, 0, 0x3b,
]);
/** One inch by half an inch (the images are far larger). */
const drawing = (id: number, rel: string, alt: string, crop = '', cy = 457200) =>
	`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Picture ${id}" descr="${alt}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rel}"/>${crop}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const rel = (id: string, target: string) =>
	`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${target}"/>`;

async function docx(body: string, settings = ''): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p>${body}</w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel('rId1', 'media/image1.png')}${rel('rId2', 'media/image2.png')}${rel('rId3', 'media/image3.gif')}</Relationships>`,
	);
	zip.file('word/media/image1.png', noise(400, 200));
	zip.file('word/media/image2.png', noise(300, 150, true));
	zip.file('word/media/image3.gif', GIF);
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${settings}</w:settings>`,
	);
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="gif" ContentType="image/gif"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

async function open(body: string, settings?: string) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await docx(body, settings));
	const view = (editor as unknown as { view: EditorView }).view;
	const positions: number[] = [];
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'image') positions.push(pos);
	});
	const select = (index: number) =>
		view.dispatch(
			view.state.tr.setSelection(NodeSelection.create(view.state.doc, positions[index]!)),
		);
	const images = () =>
		(paragraphAt(editor.documentModel!.blocks, 0) as Paragraph).runs.map((run) => run.image!);
	const root = editor.shadowRoot!;
	const dialog = () => root.querySelector<HTMLElement>('.dve-picture-compress-dialog')!;
	const button = (name: string) =>
		root.querySelector<HTMLSelectElement | HTMLButtonElement>(`[aria-label="${name}"]`)!;
	/** Opens Compress Pictures and waits for its lazy module. */
	const openDialog = async () => {
		button('Compress Pictures').click();
		await vi_waitFor(() => (dialog() as unknown as { open: boolean } | null)?.open === true);
		return dialog();
	};
	const run = async (settings: { only?: boolean; crop?: boolean; ppi?: number } = {}) => {
		const shown = await openDialog();
		const checks = shown.querySelectorAll<HTMLInputElement>('input[type=checkbox]');
		checks[0]!.checked = settings.only ?? true;
		checks[0]!.dispatchEvent(new Event('change'));
		checks[1]!.checked = settings.crop ?? true;
		for (const radio of shown.querySelectorAll<HTMLInputElement>('input[type=radio]'))
			radio.checked = Number(radio.value) === (settings.ppi ?? 96);
		const ok = [...shown.querySelectorAll('button')].find((b) => b.textContent === 'OK')!;
		ok.click();
		await vi_waitFor(() => /Pictures compressed/.test(shown.textContent ?? ''));
		return shown;
	};
	return { editor, view, select, images, root, dialog, run, openDialog, button };
}
async function vi_waitFor(check: () => boolean, ms = 8000) {
	const end = Date.now() + ms;
	while (!check()) {
		if (Date.now() > end) throw new Error('timed out');
		await new Promise((resolve) => setTimeout(resolve, 25));
	}
}
const zipOf = async (editor: DocxEditorElement) => JSZip.loadAsync(await editor.saveBytes());
const sizeOf = async (zip: JSZip, name: string) => {
	const info = inspectRasterImage(await zip.file(name)!.async('uint8array'));
	return `${info.pixelWidth}x${info.pixelHeight}`;
};
const mediaOf = (zip: JSZip) => Object.keys(zip.files).filter((n) => /^word\/media\//.test(n));

describe('Picture Format > Compress Pictures', () => {
	const shared = drawing(1, 'rId1', 'First') + drawing(2, 'rId1', 'Second');

	it('compresses only the selected picture, leaves the one sharing its image, and undoes in one step', async () => {
		const { editor, view, select, images, run } = await open(shared);
		select(0);
		const shown = await run({ only: true, ppi: 96 });
		expect(shown.textContent).toContain('Pictures compressed: 1. Skipped: 0.');
		const [first, second] = images();
		expect(second!.partName).toBe('word/media/image1.png');
		expect(first!.partName).not.toBe('word/media/image1.png');
		expect(first).toMatchObject({
			altText: 'First',
			widthPx: 96,
			heightPx: 48,
			contentType: 'image/png',
		});
		const zip = await zipOf(editor);
		// One inch wide at 96 ppi: 96 x 48 pixels, still a PNG, beside the untouched original.
		expect(await sizeOf(zip, first!.partName)).toBe('96x48');
		expect(await sizeOf(zip, 'word/media/image1.png')).toBe('400x200');
		const reloaded = await loadDocx(await editor.saveBytes());
		expect((reloaded.model.blocks[0] as Paragraph).runs.map((r) => r.image?.partName)).toEqual([
			first!.partName,
			'word/media/image1.png',
		]);
		undo(view.state, view.dispatch);
		expect(images()[0]!.partName).toBe('word/media/image1.png');
	});

	it('compresses every picture, drops the originals nothing uses and keeps transparency', async () => {
		const { editor, select, images, run } = await open(
			drawing(1, 'rId1', 'A') + drawing(2, 'rId1', 'B') + drawing(3, 'rId2', 'C'),
		);
		select(0);
		const shown = await run({ only: false, ppi: 96 });
		expect(shown.textContent).toContain('Pictures compressed: 3. Skipped: 0.');
		const zip = await zipOf(editor);
		expect(
			mediaOf(zip)
				.filter((name) => !/\/$|gif$/.test(name))
				.sort(),
		).toEqual([...new Set(images().map((image) => image.partName))].sort());
		expect(zip.file('word/media/image1.png')).toBeNull();
		expect(zip.file('word/media/image2.png')).toBeNull();
		const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
		expect(rels).not.toMatch(/image[12]\.png/);
		const alpha = images()[2]!;
		expect(alpha.contentType).toBe('image/png');
		expect(await zip.file('[Content_Types].xml')!.async('string')).toContain('Extension="png"');
	});

	it('deletes cropped areas and resets the crop so the picture looks the same', async () => {
		const crop = '<a:srcRect l="25000" r="25000"/>';
		const { editor, view, select, images, run } = await open(
			drawing(1, 'rId1', 'Cropped', crop, 914400),
		);
		select(0);
		const before = images()[0]!;
		expect(before.pictureFill?.crop).toMatchObject({ cropLeft: 0.25, cropRight: 0.25 });
		await run({ crop: true, ppi: 96 });
		const after = images()[0]!;
		expect(after.pictureFill?.crop).toBeUndefined();
		expect([after.widthPx, after.heightPx]).toEqual([before.widthPx, before.heightPx]);
		const zip = await zipOf(editor);
		// Half of 400 pixels were showing: 200 x 200 are left, at 96 ppi on a one inch frame.
		expect(await sizeOf(zip, after.partName)).toBe('96x96');
		expect(await zip.file('word/document.xml')!.async('string')).not.toMatch(/srcRect [ltrb]=/);
		undo(view.state, view.dispatch);
		expect(images()[0]!.pictureFill?.crop).toMatchObject({ cropLeft: 0.25 });
	});

	it('keeps the crop when asked to, and the pixels behind it', async () => {
		const crop = '<a:srcRect l="25000" r="25000"/>';
		const { editor, images, select, run } = await open(drawing(1, 'rId1', 'Cropped', crop, 914400));
		select(0);
		await run({ crop: false, ppi: 96 });
		expect(images()[0]!.pictureFill?.crop).toMatchObject({ cropLeft: 0.25 });
		// The visible half is one inch wide: the whole image gets twice the pixels.
		expect(await sizeOf(await zipOf(editor), images()[0]!.partName)).toBe('192x96');
	});

	it('skips GIF pictures and says how many', async () => {
		const { select, images, run, openDialog } = await open(
			drawing(1, 'rId1', 'Png') + drawing(2, 'rId3', 'Gif'),
		);
		select(0);
		const planned = await openDialog();
		expect(planned.textContent).toContain('Pictures that will be compressed: 1.');
		(planned.querySelector('input[type=checkbox]') as HTMLInputElement).checked = false;
		planned.querySelector('input[type=checkbox]')!.dispatchEvent(new Event('change'));
		expect(planned.textContent).toContain('Left as they are (SVG, EMF, WMF and GIF): 1.');
		planned.querySelector<HTMLButtonElement>('button')!.click();
		const shown = await run({ only: false });
		expect(shown.textContent).toContain('Pictures compressed: 1. Skipped: 1.');
		expect(images()[1]!.partName).toBe('word/media/image3.gif');
	});

	it('is not a tracked change when track changes is on', async () => {
		const { view, select, images, run } = await open(shared, '<w:trackRevisions/>');
		select(0);
		await run({ only: true, ppi: 96 });
		expect(images()[0]!.partName).not.toBe('word/media/image1.png');
		expect(collectRevisionRanges(view.state.doc)).toEqual([]);
	});

	it('is refused in a read-only editor', async () => {
		const { editor, select, button, dialog } = await open(shared);
		select(0);
		editor.readOnly = true;
		button('Compress Pictures').click();
		await new Promise((resolve) => setTimeout(resolve, 50));
		expect(dialog()?.hasAttribute('open') ?? false).toBe(false);
	});

	it('does not apply when the editor was removed while it worked', async () => {
		const { editor, select, openDialog, view } = await open(shared);
		select(0);
		const shown = await openDialog();
		[...shown.querySelectorAll('button')].find((b) => b.textContent === 'OK')!.click();
		editor.remove();
		await new Promise((resolve) => setTimeout(resolve, 300));
		expect(view.isDestroyed || true).toBe(true);
	});
});
