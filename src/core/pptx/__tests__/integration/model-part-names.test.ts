import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const VIDEO = 'data:video/mp4;base64,AAAAGGZ0eXBtcDQy';

async function deck() {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	data.slides.push(createSlide('Blank').build(), createSlide('Blank').build());
	const bytes = await handler.save(data.slides);
	const opened = new PptxHandler();
	const loaded = await opened.load(bytes.buffer as ArrayBuffer);
	return { handler: opened, slides: loaded.slides, bytes };
}

const text = async (bytes: Uint8Array, path: string) =>
	(await JSZip.loadAsync(bytes)).file(path)?.async('string');

const box = { x: 0, y: 0, width: 100, height: 50 };

describe('a part name in the model', () => {
	it('never makes customer data another part of the package', async () => {
		const { handler, slides, bytes } = await deck();
		const entries = [
			'ppt/slides/slide2.xml',
			'[Content_Types].xml',
			'ppt/_rels/presentation.xml.rels',
			'customXml/..\\ppt/presentation.xml',
		].map((id) => ({
			id,
			data: '<mine/>',
			contentType:
				'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
		}));
		slides[0]!.customerData = entries;
		const saved = await handler.save(slides);
		expect(entries.map(({ id }) => id)).toEqual([
			'customXml/item1.xml',
			'customXml/item2.xml',
			'customXml/item3.xml',
			'customXml/item4.xml',
		]);
		expect(entries.every(({ contentType }) => contentType === 'application/xml')).toBe(true);
		expect(await text(saved, 'customXml/item1.xml')).toBe('<mine/>');
		expect(await text(saved, 'ppt/slides/slide2.xml')).toBe(
			await text(bytes, 'ppt/slides/slide2.xml'),
		);
		const again = await new PptxHandler().load(saved.buffer as ArrayBuffer);
		expect(again.slides[0]!.customerData).toHaveLength(4);
	});

	it('gives customer data that names the item of another slide an item of its own', async () => {
		const { handler, slides } = await deck();
		slides[0]!.customerData = [{ data: '<first/>' }];
		await handler.save(slides);
		slides[1]!.customerData = [{ ...slides[0]!.customerData[0]!, data: '<second/>' }];
		const saved = await handler.save(slides);
		expect(await text(saved, 'customXml/item1.xml')).toBe('<first/>');
		expect(slides[1]!.customerData[0]!.id).toBe('customXml/item2.xml');
	});

	it('leaves the layout relationship alone when an entry claims its id', async () => {
		const { handler, slides } = await deck();
		slides[0]!.customerData = [{ data: '<mine/>', relId: 'rId1' }];
		const saved = await handler.save(slides);
		expect(slides[0]!.customerData[0]!.relId).not.toBe('rId1');
		expect(await text(saved, 'ppt/slides/_rels/slide1.xml.rels')).toMatch(/slideLayout\d+\.xml/u);
	});

	it.each([
		['a picture', { type: 'picture', imagePath: 'ppt/slides/slide2.xml', imageData: PNG }],
		[
			'a video',
			{ type: 'media', mediaType: 'video', mediaPath: 'ppt/slides/slide2.xml', mediaData: VIDEO },
		],
	])('keeps the bytes of %s in the media folder', async (_name, fields) => {
		const { handler, slides, bytes } = await deck();
		slides[0]!.elements.push({ id: 'new', ...box, ...fields } as unknown as PptxElement);
		const saved = await handler.save(slides);
		expect(await text(saved, 'ppt/slides/slide2.xml')).toBe(
			await text(bytes, 'ppt/slides/slide2.xml'),
		);
		const names = Object.keys((await JSZip.loadAsync(saved)).files);
		expect(names.some((name) => /^ppt\/media\/\w+\.(?:png|mp4)$/u.test(name))).toBe(true);
	});

	it('keeps comments, ink and sync data out of other parts, and removes none', async () => {
		const { handler, slides, bytes } = await deck();
		const slide = slides[0]! as PptxSlide;
		slide.modernCommentPart = { path: 'ppt/slides/slide2.xml' } as PptxSlide['modernCommentPart'];
		slide.slideSynchronization = {
			serverSlideId: '1',
			serverSlideModifiedTime: '2026-01-01T00:00:00Z',
			clientInsertedTime: '2026-01-01T00:00:00Z',
			partPath: 'ppt/slides/slide2.xml',
			relationshipId: 'rId1',
		} as PptxSlide['slideSynchronization'];
		slide.elements.push({
			id: 'ink',
			type: 'contentPart',
			...box,
			inkPartPath: 'ppt/slides/slide2.xml',
			inkStrokes: [{ path: 'M 0 0 L 10 10', color: '#000000', width: 1, opacity: 1 }],
		} as unknown as PptxElement);
		const saved = await handler.save(slides);
		expect(await text(saved, 'ppt/slides/slide2.xml')).toBe(
			await text(bytes, 'ppt/slides/slide2.xml'),
		);
		expect(await text(saved, 'ppt/ink/ink1.xml')).toContain('trace');
		expect(slide.slideSynchronization!.partPath).toBe('ppt/slideSyncData/slideSyncData1.xml');
	});

	it('keeps customer data where the file has it, whatever its name and type', async () => {
		const { handler, slides } = await deck();
		slides[0]!.customerData = [{ data: '<mine/>' }];
		const zip = await JSZip.loadAsync(await handler.save(slides));
		const rename = async (path: string, from: RegExp, to: string) =>
			zip.file(path, (await zip.file(path)!.async('string')).replace(from, to));
		zip.file('customXml/data.item', '<mine/>');
		zip.remove('customXml/item1.xml');
		await rename(
			'ppt/slides/_rels/slide1.xml.rels',
			/customXml\/item1\.xml/u,
			'customXml/data.item',
		);
		await rename(
			'[Content_Types].xml',
			/<Override PartName="\/customXml\/item1\.xml"[^>]*>(?:<\/Override>)?/u,
			'<Override PartName="/customXml/data.item" ContentType="application/vnd.ms-example+xml"/>',
		);
		const opened = new PptxHandler();
		const loaded = await opened.load(await zip.generateAsync({ type: 'arraybuffer' }));
		loaded.slides[0]!.isDirty = true;
		const saved = await JSZip.loadAsync(await opened.save(loaded.slides));
		const names = Object.keys(saved.files).filter((name) => /^customXml\/[^/]+$/u.test(name));
		expect(names).toEqual(['customXml/data.item']);
		expect(await saved.file('[Content_Types].xml')!.async('string')).toContain(
			'application/vnd.ms-example+xml',
		);
	});

	it('does not take a part as its own because an entry without data named it', async () => {
		const { handler, slides } = await deck();
		slides[1]!.customerData = [{ data: '<theirs/>' }];
		await handler.save(slides);
		const id = slides[1]!.customerData[0]!.id!;
		slides[0]!.customerData = [{ id }, { id, data: '<mine/>' }];
		const saved = await handler.save(slides);
		expect(await text(saved, id)).toBe('<theirs/>');
	});

	it('does not write media over a part that another object of the same save named', async () => {
		const { handler, slides, bytes } = await deck();
		const path = 'ppt/slideLayouts/slideLayout1.xml';
		const video = { type: 'media', mediaType: 'video', mediaPath: path, ...box };
		slides[0]!.elements.push(
			{ ...video, id: 'first' } as unknown as PptxElement,
			{ ...video, id: 'second', mediaData: VIDEO } as unknown as PptxElement,
		);
		expect(await text(await handler.save(slides), path)).toBe(await text(bytes, path));
	});

	it.each(['slide', 'summary'])(
		'keeps the preview of a %s zoom in the media folder',
		async (zoomType) => {
			const { handler, slides, bytes } = await deck();
			const preview = { imagePath: 'ppt/presentation.xml', imageData: PNG };
			slides[0]!.elements.push({
				id: 'zoom',
				type: 'zoom',
				zoomType,
				targetSlideIndex: 1,
				...box,
				...preview,
				summaryTargets: [
					{
						...box,
						...preview,
						targetSlideIndex: 1,
						sectionId: '{11111111-1111-1111-1111-111111111111}',
					},
				],
			} as unknown as PptxElement);
			const saved = await handler.save(slides);
			expect(await text(saved, 'ppt/presentation.xml')).toContain('p:sldIdLst');
			expect(await text(bytes, 'ppt/presentation.xml')).toContain('p:sldIdLst');
			const names = Object.keys((await JSZip.loadAsync(saved)).files);
			expect(names.filter((name) => /^ppt\/media\/[^/]+$/u.test(name))).toHaveLength(1);
		},
	);

	it.each([
		[
			'ink',
			{ type: 'contentPart', inkStrokes: [{ path: 'M 0 0 L 9 9', color: '#000000', width: 1 }] },
			{ '@_r:id': 'rId1' },
		],
		[
			'a video',
			{ type: 'media', mediaType: 'video', mediaData: VIDEO },
			{ 'p:nvPicPr': { 'p:nvPr': { 'a:videoFile': { '@_r:link': 'rId1' } } }, 'p:blipFill': {} },
		],
		[
			'a model',
			{ type: 'model3d', modelData: 'data:model/gltf-binary;base64,Z2xURg==', posterImage: PNG },
			{ 'p16:model3Drel': { '@_r:id': 'rId1' }, 'p16:posterImage': { '@_r:embed': 'rId1' } },
		],
		[
			'a zoom',
			{ type: 'zoom', zoomType: 'slide', targetSlideIndex: 1, imageData: PNG },
			{
				'pslz:sldZmObj': {
					'pslz:zmPr': { 'p166:blipFill': { 'a:blip': { '@_r:embed': 'rId1' } } },
				},
			},
		],
	])('leaves the layout of the slide alone when %s names its relationship', async (_n, el, raw) => {
		const { handler, slides } = await deck();
		const layouts = /Type="[^"]*\/slideLayout"/gu;
		slides[0]!.elements.push({ id: 'new', ...box, ...el, rawXml: raw } as unknown as PptxElement);
		const rels = await text(await handler.save(slides), 'ppt/slides/_rels/slide1.xml.rels');
		expect(rels!.match(layouts)).toHaveLength(1);
		expect(rels).toMatch(/Id="rId1"[^>]*slideLayout|slideLayout[^>]*Id="rId1"/u);
	});

	it('shows a picture changed on one of two slides that share its part after every save', async () => {
		const other =
			'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGMIYGAAAAD0AFHPAznNAAAAAElFTkSuQmCC';
		const { handler: builder, data, createSlide } = await PresentationBuilder.create();
		for (let i = 0; i < 2; i++)
			data.slides.push(
				createSlide('Blank')
					.addImage(PNG, { ...box })
					.build(),
			);
		const made = await builder.save(data.slides);
		const load = async (bytes: Uint8Array) => {
			const handler = new PptxHandler();
			const { slides } = await handler.load(Uint8Array.from(bytes).buffer, {
				eagerDecodeImages: true,
				preferDataUrls: true,
			});
			return { handler, slides };
		};
		const pictures = (slides: PptxSlide[]) =>
			slides.map(({ elements: [element] }) => (element as { imageData?: string }).imageData);
		const { handler, slides } = await load(made);
		expect(pictures(slides)).toEqual([PNG, PNG]);
		(slides[0]!.elements[0] as { imageData?: string }).imageData = other;
		const saves = [];
		for (let i = 0; i < 3; i++) {
			slides[0]!.isDirty = true;
			const saved = await handler.save(slides);
			expect(pictures((await load(saved)).slides)).toEqual([other, PNG]);
			saves.push(Object.keys((await JSZip.loadAsync(saved)).files));
		}
		// The changed picture has one new part, however often the deck is saved.
		expect(saves[2]).toEqual(saves[0]);
	});
});
