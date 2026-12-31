// @vitest-environment jsdom
import { signedTwips, twips } from 'ooxml-core/docx';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { createDocument } from 'ooxml-core/docx';
import { DocxEditorElement, registerDocxEditor } from './index';
import { ImageMediaCache } from './image-media';
import type { EditorCore } from './editor-core';
import { placementClass } from 'ooxml-core/docx/ui';
import { at } from './test-support';
import { PNG_SIGNATURE, tiffTestPicture } from '../tiff-picture.fixtures';

registerDocxEditor();

describe('inline picture rendering', () => {
	afterEach(() => {
		document.body.replaceChildren();
		vi.restoreAllMocks();
	});

	it('renders pictures from package media and releases object URLs on disconnect', () => {
		const created: string[] = [];
		const revoked: string[] = [];
		URL.createObjectURL = vi.fn(() => {
			created.push(`blob:image-${created.length}`);
			return created.at(-1)!;
		});
		URL.revokeObjectURL = vi.fn((url: string) => void revoked.push(url));
		const model = createDocument();
		model.blocks[0] = {
			type: 'paragraph',
			id: 'p1',
			runs: [
				{
					text: '',
					image: {
						relId: 'rId5',
						partName: 'word/media/image1.png',
						contentType: 'image/png',
						widthPx: 40,
						heightPx: 20,
						altText: 'Logo',
					},
				},
				{ text: ' caption' },
			],
		};
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.setLoadedDocument({
			model,
			media: new Map([['word/media/image1.png', new Uint8Array([137, 80, 78, 71])]]),
			save: async () => new Uint8Array(),
		});
		document.body.append(editor);
		const image = editor.shadowRoot!.querySelector<HTMLImageElement>('img[data-docx-image]')!;
		expect(image.getAttribute('src')).toBe('blob:image-0');
		expect(image.getAttribute('alt')).toBe('Logo');
		expect(image.getAttribute('width')).toBe('40');
		editor.remove();
		expect(revoked).toEqual(['blob:image-0']);
	});
});

describe('TIFF pictures', () => {
	afterEach(() => {
		document.body.replaceChildren();
		vi.restoreAllMocks();
	});

	it('shows a TIFF picture on the page as a PNG and saves the TIFF untouched', async () => {
		const blobs: Blob[] = [];
		URL.createObjectURL = vi.fn((blob: Blob) => {
			blobs.push(blob);
			return `blob:picture-${blobs.length}`;
		});
		URL.revokeObjectURL = vi.fn();
		const tiff = tiffTestPicture();
		const model = createDocument();
		model.blocks[0] = {
			type: 'paragraph',
			id: 'p1',
			runs: [
				{
					text: '',
					image: {
						relId: 'rId5',
						partName: 'word/media/image1.tif',
						contentType: 'image/tiff',
						widthPx: 40,
						heightPx: 20,
						altText: 'Scan',
					},
				},
			],
		};
		const media = new Map([['word/media/image1.tif', tiff]]);
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.setLoadedDocument({ model, media, save: async () => new Uint8Array() });
		document.body.append(editor);
		const image = () => editor.shadowRoot!.querySelector<HTMLImageElement>('img[data-docx-image]')!;
		await vi.waitFor(() => expect(image().getAttribute('src')).toBe('blob:picture-1'));
		expect(blobs.map((blob) => blob.type)).toEqual(['image/png']);
		expect([...new Uint8Array(await blobs[0]!.arrayBuffer()).slice(0, 8)]).toEqual(PNG_SIGNATURE);
		expect(media.get('word/media/image1.tif')).toBe(tiff);
		expect([...tiff.slice(0, 4)]).toEqual([0x49, 0x49, 42, 0]);
	});

	it('draws the PNG on the pages of Print Layout once it is ready', async () => {
		const blobs: Blob[] = [];
		URL.createObjectURL = vi.fn((blob: Blob) => {
			blobs.push(blob);
			return `blob:picture-${blobs.length}`;
		});
		URL.revokeObjectURL = vi.fn();
		const model = createDocument();
		model.blocks[0] = {
			type: 'paragraph',
			id: 'p1',
			runs: [
				{
					text: '',
					image: {
						relId: 'rId5',
						partName: 'word/media/image1.tif',
						contentType: 'image/tiff',
						widthPx: 40,
						heightPx: 20,
						altText: 'Scan',
					},
				},
			],
		};
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.setLoadedDocument({
			model,
			media: new Map([['word/media/image1.tif', tiffTestPicture()]]),
			save: async () => new Uint8Array(),
		});
		document.body.append(editor);
		const core = (editor as unknown as { core: EditorCore }).core;
		core.pages.setViewMode('print');
		const printLayout = core.shell.printLayout!;
		await vi.waitFor(() => {
			const picture = printLayout.element.querySelector<HTMLImageElement>('img.dve-print-picture');
			expect(picture?.getAttribute('src')).toBe('blob:picture-1');
		});
		expect(blobs.map((blob) => blob.type)).toEqual(['image/png']);
	});
});

describe('hyperlink rendering', () => {
	afterEach(() => document.body.replaceChildren());

	it('never renders a non-web link target as a navigable href', () => {
		const model = createDocument();
		model.blocks[0] = {
			type: 'paragraph',
			id: 'p1',
			runs: [
				{ text: 'safe', link: { href: 'https://example.com/' } },
				{ text: ' unsafe', link: { href: 'javascript:alert(1)' } },
			],
		};
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.documentModel = model;
		document.body.append(editor);
		const links = [...editor.shadowRoot!.querySelectorAll<HTMLAnchorElement>('a[data-docx-link]')];
		expect(links.map((link) => link.getAttribute('href'))).toEqual(['https://example.com/', '']);
		const runs = (editor.documentModel!.blocks[0] as { runs: { link?: { href?: string } }[] }).runs;
		expect(at(runs, 1).link?.href).toBe('javascript:alert(1)');
	});
});

describe('pictures in headers', () => {
	afterEach(() => {
		document.body.replaceChildren();
		vi.restoreAllMocks();
	});

	it('shows header pictures from package media in the header preview', () => {
		URL.createObjectURL = vi.fn(() => 'blob:header-logo');
		URL.revokeObjectURL = vi.fn();
		const model = createDocument();
		model.sections = [
			{
				endsAtBlockId: 'p1',
				type: 'nextPage',
				pageWidthTwips: twips(12240),
				pageHeightTwips: twips(15840),
				orientation: 'portrait',
				marginTopTwips: signedTwips(1440),
				marginRightTwips: twips(1440),
				marginBottomTwips: signedTwips(1440),
				marginLeftTwips: twips(1440),
				columns: { count: 1, equalWidth: true },
				headers: {
					default: {
						partName: 'word/header1.xml',
						blocks: [
							{
								type: 'paragraph',
								id: 'h1',
								runs: [
									{
										text: '',
										image: {
											relId: 'rId7',
											partName: 'word/media/logo.png',
											contentType: 'image/png',
											widthPx: 30,
											heightPx: 30,
										},
									},
								],
							},
						],
					},
				},
			},
		];
		const editor = document.createElement('docx-editor') as DocxEditorElement;
		editor.setLoadedDocument({
			model,
			media: new Map([['word/media/logo.png', new Uint8Array([137, 80, 78, 71])]]),
			save: async () => new Uint8Array(),
		});
		document.body.append(editor);
		const image = editor.shadowRoot!.querySelector<HTMLImageElement>(
			'.dve-header img[data-docx-image]',
		);
		expect(image?.getAttribute('src')).toBe('blob:header-logo');
	});
});

describe('floating picture classes', () => {
	it('approximates Word wrapping with floats and blocks', () => {
		const json = (value: object) => JSON.stringify(value);
		expect(placementClass(json({ wrap: 'square', align: 'right' }))).toBe('dve-float-right');
		expect(placementClass(json({ wrap: 'tight', offsetXPx: 20 }))).toBe('dve-float-left');
		expect(placementClass(json({ wrap: 'topAndBottom', align: 'center' }))).toBe(
			'dve-float-block dve-float-block-center',
		);
		expect(placementClass(json({ wrap: 'none', behindText: true }))).toBe('');
		expect(placementClass(null)).toBe('');
	});
});

describe('ImageMediaCache', () => {
	afterEach(() => {
		vi.restoreAllMocks();
	});

	it('creates picture URLs with an image type, whatever type a node claims', () => {
		const types: string[] = [];
		URL.createObjectURL = vi.fn((blob: Blob) => {
			types.push(blob.type);
			return `blob:${types.length}`;
		});
		const cache = new ImageMediaCache(() => new Uint8Array([1, 2, 3]));
		cache.urlFor('word/media/a.png', 'image/png');
		cache.urlFor('word/media/b.png', 'text/html');
		// Neither a page-origin blob nor the claimed type: an opaque data URL of the part's type.
		expect(cache.urlFor('word/media/c.bin', 'application/xhtml+xml')).toBe(
			'data:application/octet-stream;base64,AQID',
		);
		expect(types).toEqual(['image/png', 'image/png']);
	});

	it('draws a TIFF from a PNG of it once that is ready, and tells the views', async () => {
		const blobs: Blob[] = [];
		URL.createObjectURL = vi.fn((blob: Blob) => {
			blobs.push(blob);
			return `blob:${blobs.length}`;
		});
		const tiff = tiffTestPicture();
		// A lookup may hand out a new copy of the same bytes each time.
		const cache = new ImageMediaCache(() => tiff.slice());
		const changed = vi.fn();
		cache.onChange(changed);
		expect(cache.urlFor('word/media/image1.tif', 'image/tiff')).toBeUndefined();
		await vi.waitFor(() => expect(changed).toHaveBeenCalledTimes(1));
		expect(cache.urlFor('word/media/image1.tif', 'image/tiff')).toBe('blob:1');
		expect(blobs.map((blob) => blob.type)).toEqual(['image/png']);
		expect([...new Uint8Array(await blobs[0]!.arrayBuffer()).slice(0, 8)]).toEqual(PNG_SIGNATURE);
	});

	it('keeps a TIFF it cannot convert as it is, for a browser that draws it', async () => {
		URL.createObjectURL = vi.fn(() => 'blob:tiff');
		const damaged = tiffTestPicture().slice(0, 40);
		const cache = new ImageMediaCache(() => damaged);
		const changed = vi.fn();
		cache.onChange(changed);
		expect(cache.urlFor('word/media/image1.tiff', 'image/tiff')).toBeUndefined();
		await vi.waitFor(() => expect(changed).toHaveBeenCalled());
		// The URL it had before TIFF pictures were converted: its own bytes, as data.
		const url = cache.urlFor('word/media/image1.tiff', 'image/tiff')!;
		expect(url.startsWith('data:image/tiff;base64,SUkqAA')).toBe(true);
	});

	it('drops a PNG that arrives after the cache was released', async () => {
		URL.createObjectURL = vi.fn(() => 'blob:png');
		const cache = new ImageMediaCache(() => tiffTestPicture());
		const changed = vi.fn();
		cache.onChange(changed);
		cache.urlFor('word/media/image1.tif', 'image/tiff');
		cache.release();
		await new Promise((resolve) => setTimeout(resolve, 50));
		expect(changed).not.toHaveBeenCalled();
		expect(URL.createObjectURL).not.toHaveBeenCalled();
	});

	it('gives an SVG picture an opaque-origin data URL, never a blob of this origin', () => {
		const created = vi.fn(() => 'blob:svg');
		URL.createObjectURL = created;
		const svg = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>');
		const cache = new ImageMediaCache(() => svg);
		const url = cache.urlFor('word/media/image1.svg', 'image/svg+xml')!;
		expect(created).not.toHaveBeenCalled();
		expect(url.startsWith('data:image/svg+xml;base64,')).toBe(true);
		expect(atob(url.slice(url.indexOf(',') + 1))).toBe('<svg xmlns="http://www.w3.org/2000/svg"/>');
	});
});
