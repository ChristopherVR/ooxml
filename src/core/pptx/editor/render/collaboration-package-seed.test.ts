import { readFileSync } from 'node:fs';
import JSZip from 'jszip';
import { PptxHandler, type ChartPptxElement, type PptxSlide } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import { createSlideClipboardDeck } from '../../__tests__/helpers/slide-clipboard-deck';
import {
	backgroundDeck,
	joinRoom,
	masterBackgroundDeck,
	otherPixel,
	pixel,
} from '../../__tests__/helpers/package-collaboration';
import { renameFixtureParts } from '../../__tests__/helpers/rename-package-parts';
import { stampPackageFingerprint } from '../../core/utils/package-fingerprint';
import { indexZipArchive } from '../../../opc/zip-archive';
import { packagePictureView, preparePackageSlides } from './collaboration-package';
import { mergeSlidePatch } from './slide-background-patch';

describe('package backed collaboration seeding', () => {
	it('declines an incomplete seed and keeps edited image data out of the lookup', async () => {
		const source = await createSlideClipboardDeck(true);
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(source.slice(0), { eagerDecodeImages: true });
			const picture = slides[0]!.elements.find(
				(el) => el.type === 'picture' || el.type === 'image',
			);
			if (!picture?.imagePath) throw new Error('missing picture');
			const edited = [{ ...slides[0]!, elements: [{ ...picture, imageDataEdited: true }] }];
			expect(preparePackageSlides(slides, undefined, 1024)).toBe('unsupported-media');
			expect(preparePackageSlides(edited, new Uint8Array(source), 1024)).toBe('unsupported-media');
			expect(packagePictureView(edited).missing.size).toBe(0);
		} finally {
			handler.dispose();
		}
	});

	it('declines a loaded picture bullet that would need an asynchronous upload', async () => {
		const zip = await JSZip.loadAsync(await createSlideClipboardDeck(true));
		const path = 'ppt/slides/slide1.xml';
		const xml = await zip.file(path)!.async('string');
		const id = xml.match(/r:embed="([^"]+)"/u)?.[1];
		if (!id) throw Error('Missing embedded picture');
		const list = `<p:sp><p:nvSpPr><p:cNvPr id="902" name="List"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="457200"/></a:xfrm></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:buBlip><a:blip r:embed="${id}"/></a:buBlip></a:pPr>
<a:r><a:t>Item</a:t></a:r></a:p></p:txBody></p:sp>`;
		zip.file(path, xml.replace('</p:spTree>', list + '</p:spTree>'));
		const file = await zip.generateAsync({ type: 'uint8array' });
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(Uint8Array.from(file).buffer);
			expect(JSON.stringify(slides)).toContain('"imageDataUrl":"blob:');
			expect(preparePackageSlides(slides, file, 1024)).toBe('unsupported-media');
		} finally {
			handler.dispose();
		}
	});

	it('declines missing and unsupported picture parts even on lazy loads', async () => {
		const bytes = await createSlideClipboardDeck(true);
		const editor = new PptxHandler();
		try {
			const { slides } = await editor.load(bytes.slice(0));
			const picture = slides[0]!.elements.find(
				(el) => el.type === 'image' || el.type === 'picture',
			);
			if (!picture?.imagePath) throw Error('Missing picture');
			expect(preparePackageSlides(slides, new Uint8Array(bytes), 0)).toBeInstanceOf(Array);
			for (const path of ['ppt/media/gone.png', 'ppt/assets/image1.png', 'ppt/media/x.svg']) {
				const seed = [
					{ ...slides[0]!, elements: [{ ...picture, imagePath: path, imageData: undefined }] },
				];
				expect(preparePackageSlides(seed, new Uint8Array(bytes), 0)).toBe('unsupported-media');
			}
		} finally {
			editor.dispose();
		}
	});

	it.each(['ppt/Media/image1.png', 'ppt/images/image1.png', 'ppt/MEDIA/pictures/image1.png'])(
		'shares a slide picture stored as %s by path',
		async (part) => {
			const source = new Uint8Array(await createSlideClipboardDeck(true));
			const file = await renameFixtureParts(source, new Map([['ppt/media/image1.png', part]]));
			const handler = new PptxHandler();
			try {
				const { slides } = await handler.load(file.slice().buffer, { eagerDecodeImages: true });
				const seed = preparePackageSlides(slides, file, 0);
				if (typeof seed === 'string') throw Error(seed);
				const picture = seed[0]!.elements.find((el) => el.type === 'picture');
				expect(picture).toMatchObject({ imagePath: part });
				expect(picture).not.toHaveProperty('imageData');
				const { display, missing } = packagePictureView(seed);
				expect([...missing]).toEqual([part]);
				const url = await handler.getImageData(part);
				expect(url).toBeTruthy();
				const shown = packagePictureView(seed, new Map([[part, url]])).display;
				expect(shown[0]!.elements.find((el) => el.type === 'picture')).toMatchObject({
					imageData: url,
				});
				expect(display[0]).toBe(seed[0]);
			} finally {
				handler.dispose();
			}
		},
	);

	it.each(['blob', 'data'])(
		'shares an inherited master picture by path instead of inlining it per slide (%s URLs)',
		async (urls) => {
			const file = await masterBackgroundDeck(30);
			const handler = new PptxHandler(),
				reader = new PptxHandler();
			const doc = new Y.Doc(),
				join = new Y.Doc();
			try {
				const { slides } = await handler.load(file.slice().buffer, {
					preferDataUrls: urls === 'data',
				});
				const path = slides[0]!.backgroundImagePath;
				expect(path).toMatch(/^ppt\/media\//u);
				expect(slides.every((slide) => slide.backgroundImage?.startsWith(urls + ':'))).toBe(true);
				// No inline conversion is needed, so even a budget of zero bytes is enough.
				const seed = preparePackageSlides(slides, file, 0);
				if (typeof seed === 'string') throw Error(seed);
				expect(seed).toHaveLength(30);
				for (const slide of seed) {
					expect(slide).not.toHaveProperty('backgroundImage');
					expect(slide.backgroundImagePath).toBe(path);
				}
				const room = joinRoom(seed, doc, join);
				expect(new TextDecoder().decode(room.update)).not.toContain('base64');
				expect(room.slides.map((slide) => slide.backgroundImagePath)).toEqual(seed.map(() => path));
				const url = await handler.getImageData(path!);
				const { display } = packagePictureView(room.slides, new Map([[path!, url]]));
				expect(display.map((slide) => slide.backgroundImage)).toEqual(seed.map(() => url));
				const saved = await handler.save(room.slides.map((slide) => ({ ...slide, isDirty: true })));
				const reopened = await reader.load(Uint8Array.from(saved).buffer, { preferDataUrls: true });
				expect(reopened.slides.map((slide) => slide.backgroundImage)).toEqual(
					seed.map(() => pixel),
				);
			} finally {
				handler.dispose();
				reader.dispose();
				doc.destroy();
				join.destroy();
			}
		},
	);

	it('keeps a replaced data URL background inline and charges it', async () => {
		const file = await masterBackgroundDeck(2);
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer, { preferDataUrls: true });
			const path = slides[0]!.backgroundImagePath;
			expect(slides[0]!.backgroundImage).toBe(pixel);
			const input = [mergeSlidePatch(slides[0]!, { backgroundImage: otherPixel }), slides[1]!];
			expect(preparePackageSlides(input, file, otherPixel.length - 1)).toBe('size-limit');
			const seed = preparePackageSlides(input, file, otherPixel.length);
			if (typeof seed === 'string') throw Error(seed);
			expect(seed[0]).toMatchObject({ backgroundImage: otherPixel });
			expect(seed[0]).not.toHaveProperty('backgroundImagePath');
			expect(seed[1]).not.toHaveProperty('backgroundImage');
			expect(seed[1]!.backgroundImagePath).toBe(path);
		} finally {
			handler.dispose();
		}
	});

	it('keeps an edited background inline and drops the path it no longer comes from', async () => {
		const file = await masterBackgroundDeck(2);
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer);
			const path = slides[0]!.backgroundImagePath;
			expect(path).toBeDefined();
			const edited = 'data:image/png;base64,AAAA';
			const input = [
				mergeSlidePatch(slides[0]!, { backgroundImage: edited }),
				mergeSlidePatch(slides[1]!, { backgroundImage: undefined }),
			];
			const seed = preparePackageSlides(input, file, edited.length);
			if (typeof seed === 'string') throw Error(seed);
			expect(seed[0]).toMatchObject({ backgroundImage: edited });
			expect(seed[0]).not.toHaveProperty('backgroundImagePath');
			expect(seed[1]).not.toHaveProperty('backgroundImage');
			expect(seed[1]).not.toHaveProperty('backgroundImagePath');
			expect(packagePictureView(seed).missing.size).toBe(0);
		} finally {
			handler.dispose();
		}
	});

	it('charges every inline copy of a local picture against the budget', async () => {
		const file = await (await backgroundDeck()).generateAsync({ type: 'uint8array' });
		const archive = indexZipArchive(file)!;
		const poster = (id: string) => ({
			id,
			type: 'media',
			posterFrameData: 'blob:poster',
			posterFramePath: 'ppt/media/image1.png',
		});
		const slides = (count: number) => {
			const list = [
				{ id: 's', elements: Array.from({ length: count }, (_, i) => poster(String(i))) },
			] as unknown as PptxSlide[];
			// As if a load of this package returned them: only then is the path trusted.
			stampPackageFingerprint(list, archive);
			return list;
		};
		const copied = [{ id: 's', elements: [poster('0')] }] as unknown as PptxSlide[];
		expect(preparePackageSlides(copied, file, 1 << 20)).toBe('unsupported-media');
		const one = preparePackageSlides(slides(1), file, pixel.length);
		if (typeof one === 'string') throw Error(one);
		expect(one[0]!.elements[0]).toMatchObject({ posterFrameData: pixel });
		expect(preparePackageSlides(slides(2), file, pixel.length)).toBe('size-limit');
		expect(preparePackageSlides(slides(1), file, 4)).toBe('size-limit');
	});

	it('keeps values JSON cannot hold and drops only undefined fields', async () => {
		const file = await (await backgroundDeck()).generateAsync({ type: 'uint8array' });
		const shared = { a: 1 };
		const extra = {
			when: new Date(0),
			map: new Map([['k', 'v']]),
			bytes: new Uint8Array([1, 2, 3]),
			left: shared,
			right: shared,
			gone: undefined,
			nan: Number.NaN,
		};
		const seed = preparePackageSlides(
			[{ id: 's', elements: [], extra } as unknown as PptxSlide],
			file,
			0,
		);
		if (typeof seed === 'string') throw Error(seed);
		const copy = (seed[0] as unknown as { extra: typeof extra }).extra;
		expect(Object.keys(copy)).toEqual(['when', 'map', 'bytes', 'left', 'right', 'nan']);
		expect(copy.when).toBeInstanceOf(Date);
		expect(copy.map).toBeInstanceOf(Map);
		expect(copy.bytes).toBeInstanceOf(Uint8Array);
		expect(copy.left).toBe(copy.right);
		expect(copy.nan).toBeNaN();
	});

	it('keeps an embedded chart workbook as bytes in the prepared slides', async () => {
		const fixture = readFileSync(
			new URL('../../__tests__/fixtures/e2e/chart-data-fidelity.pptx', import.meta.url),
		);
		const file = Uint8Array.from(fixture);
		const handler = new PptxHandler();
		try {
			const { slides } = await handler.load(file.slice().buffer);
			const charts = (list: typeof slides) =>
				list.flatMap((slide) =>
					slide.elements.filter((el): el is ChartPptxElement => el.type === 'chart'),
				);
			const workbook = charts(slides).find(
				(chart) => chart.chartData?.externalData?.embeddedWorkbookData,
			)?.chartData?.externalData?.embeddedWorkbookData;
			expect(workbook).toBeInstanceOf(Uint8Array);
			const seed = preparePackageSlides(slides, file, Number.MAX_SAFE_INTEGER);
			if (typeof seed === 'string') throw Error(seed);
			const copied = charts(seed).map((chart) => chart.chartData?.externalData);
			const prepared = copied.find((data) => data?.embeddedWorkbookData)?.embeddedWorkbookData;
			expect(prepared).toBeInstanceOf(Uint8Array);
			expect(Array.from(prepared!)).toEqual(Array.from(workbook!));
			// The copy is new where it can be edited.
			expect(seed[0]).not.toBe(slides[0]);
			expect(seed[0]!.elements).not.toBe(slides[0]!.elements);
			// Saving the seed before the room syncs keeps every workbook byte for byte.
			const [saved, original] = await Promise.all([
				handler.save(seed).then((bytes) => JSZip.loadAsync(bytes)),
				JSZip.loadAsync(file),
			]);
			const books = Object.keys(original.files).filter((name) => name.endsWith('.xlsx'));
			expect(books.length).toBeGreaterThan(0);
			for (const name of books)
				expect(await saved.file(name)?.async('base64')).toBe(
					await original.file(name)!.async('base64'),
				);
		} finally {
			handler.dispose();
		}
	});
});
