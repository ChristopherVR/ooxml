import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { createLayout } from '../../core/builders/sdk/layout-operations';
import { renameLayout } from '../../core/builders/sdk/master-layout-crud-layout';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, PptxSlide } from '../../core/types';
import { shareModel } from '../../core/utils/shared-model';

const DECK = resolve(__dirname, '../fixtures/e2e/accessibility-images.pptx');
const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jHuoAAAAASUVORK5CYII=';
const box = { x: 0, y: 0, width: 10, height: 10 };

/** Two pictures on one slide that show the same part, `ppt/media/image1.png`. */
async function open() {
	const bytes = readFileSync(DECK);
	const handler = new PptxHandler();
	const data = await handler.load(new Uint8Array(bytes).buffer);
	const { slides } = data;
	const media = async (by = handler): Promise<string[]> => {
		const saved = await by.save(slides);
		const zip = await JSZip.loadAsync(saved);
		return Object.keys(zip.files).filter((name) => name.startsWith('ppt/media/'));
	};
	return { handler, data, slides, slide: slides[0]!, media };
}

/** The pictures that the first slide of a saved file shows, as the bytes they have there. */
async function shownPictures(saved: Uint8Array): Promise<(string | undefined)[]> {
	const { slides } = await new PptxHandler().load(saved.slice().buffer, {
		eagerDecodeImages: true,
		preferDataUrls: true,
	});
	return slides[0]!.elements
		.filter(({ type }) => type === 'picture')
		.map((element) => (element as { imageData?: string }).imageData);
}

const own = (elements: PptxElement[]) => elements.filter(({ type }) => type !== 'picture');

describe('pictures that a saved file no longer shows', () => {
	it('leaves out a deleted picture once nothing shows it, and has it again after an undo', async () => {
		const { handler, slides, slide, media } = await open();
		const { elements } = slide;
		expect(await media()).toEqual(['ppt/media/image1.png']);
		slide.elements = elements.slice(0, -1);
		expect(await media()).toEqual(['ppt/media/image1.png']);
		slide.elements = own(elements);
		expect(await media()).toEqual([]);
		// The slide is not written again by this save.
		expect(await media()).toEqual([]);

		slide.elements = elements;
		const undone = await shownPictures(await handler.save(slides));
		expect(undone).toHaveLength(2);
		for (const picture of undone) expect(picture).toMatch(/^data:image\/png;base64,./u);
	});

	it('has a deleted picture again when the deck was opened anew before the undo', async () => {
		const { handler, data, slides, slide, media } = await open();
		const { elements } = slide;
		slide.elements = own(elements);
		// Slide Master commands save the deck and open it in another handler; the slides stay.
		const inserted = await createLayout(handler, data, { name: 'Mine', type: 'blank' });
		const layout = inserted.data.slideMasters![0]!.layouts![0]!.path;
		const renamed = await renameLayout(
			inserted.handler,
			{ ...inserted.data, slides },
			layout,
			'Yours',
		);
		if (!renamed.ok) throw new Error(renamed.reason);
		expect(await media(renamed.handler)).toEqual([]);
		slide.elements = elements;
		const undone = await shownPictures(await renamed.handler.save(slides));
		expect(undone).toHaveLength(2);
		for (const picture of undone) expect(picture).toMatch(/^data:image\/png;base64,./u);
	});

	it('has the pictures of a deleted slide again when the deck was opened anew', async () => {
		const { handler, data, slides, slide, media } = await open();
		const before = [...slides];
		const copy = { ...slide, id: 'copy', rId: '', slideNumber: 2, elements: own(slide.elements) };
		data.slides = [...slides.slice(1), copy];
		const { handler: next } = await createLayout(handler, data, { name: 'Mine', type: 'blank' });
		const undone = await shownPictures(await next.save(before));
		expect(undone).toHaveLength(2);
		for (const picture of undone) expect(picture).toMatch(/^data:image\/png;base64,./u);
		expect(await media(next)).toEqual(['ppt/media/image1.png']);
	});

	it('keeps a deleted picture in a file saved from a shared session', async () => {
		const { handler, slides, slide, media } = await open();
		slide.elements = own(slide.elements);
		const saved = await JSZip.loadAsync(await handler.save(slides, { sharedSession: true }));
		expect(saved.file('ppt/media/image1.png')).not.toBeNull();
		// Outside the session the next save leaves it out.
		expect(await media()).toEqual([]);
	});

	it('leaves out a picture whose insertion was undone after a save', async () => {
		const { slide, media } = await open();
		const { elements } = slide;
		slide.elements = [
			...elements,
			{ ...box, id: 'new', type: 'picture', imageData: PNG } as PptxElement,
		];
		expect(await media()).toEqual(['ppt/media/image1.png', 'ppt/media/image2.png']);
		slide.elements = elements;
		expect(await media()).toEqual(['ppt/media/image1.png']);
	});

	it('leaves out a picture fill that was undone after a save', async () => {
		const { slide, media } = await open();
		const shape = (shapeStyle: Record<string, unknown>) =>
			({ ...box, id: 'filled', type: 'shape', shapeType: 'rect', shapeStyle }) as PptxElement;
		const { elements } = slide;
		slide.elements = [...elements, shape({ fillMode: 'image', fillImageUrl: PNG })];
		expect(await media()).toHaveLength(2);
		slide.elements = [...elements, shape({ fillMode: 'solid', fillColor: '#ff0000' })];
		expect(await media()).toEqual(['ppt/media/image1.png']);
	});

	it('leaves out the pictures of a deleted slide, unless another slide shows them', async () => {
		const { slides, slide, media } = await open();
		const copy: PptxSlide = {
			...slide,
			id: 'copy',
			rId: '',
			slideNumber: 2,
			sourceSlideId: slide.id,
			elements: slide.elements.map((element) => ({ ...element })),
		};
		slides.push(copy);
		expect(await media()).toContain('ppt/media/image1.png');
		slides.shift();
		expect((await media()).length).toBeGreaterThan(0);
		copy.elements = own(copy.elements);
		expect(await media()).toEqual([]);
	});
});

describe('sounds and videos that a saved file no longer plays', () => {
	const CLIP = 'data:video/mp4;base64,AAAAGGZ0eXBtcDQyAAAAAGlzb21tcDQy';
	const clips = (zip: JSZip) =>
		Object.keys(zip.files).filter((name) => /^ppt\/media\/.*\.mp4$/u.test(name));

	/** Slides that each play one video; the clips of the first two share a part. */
	async function openClips() {
		const { handler, data, createSlide } = await PptxHandler.createBlank();
		data.slides = [
			createSlide('Blank').addMedia('video', CLIP, { name: 'A' }).build(),
			createSlide('Blank').addText('Text').build(),
		];
		const bytes = await handler.save(data.slides);
		handler.dispose();
		const open = new PptxHandler();
		const { slides } = await open.load(bytes.slice().buffer);
		return {
			handler: open,
			slides,
			save: async (options?: { sharedSession: boolean }) =>
				JSZip.loadAsync(await open.save(slides, options)),
		};
	}

	it('leaves out the clip of a deleted object and has it again after an undo', async () => {
		const { handler, slides, save } = await openClips();
		const [slide] = slides;
		const { elements } = slide!;
		const [path] = clips(await save());
		expect(path).toBeDefined();
		const bytes = await (await save()).file(path!)!.async('uint8array');

		slide!.elements = elements.filter(({ type }) => type !== 'media');
		expect(clips(await save())).toEqual([]);
		expect(clips(await save())).toEqual([]);

		slide!.elements = elements;
		const undone = await save();
		expect(clips(undone)).toHaveLength(1);
		expect(await undone.file(clips(undone)[0]!)!.async('uint8array')).toEqual(bytes);
		const { slides: reopened } = await new PptxHandler().load(
			await undone.generateAsync({ type: 'arraybuffer' }),
		);
		expect(reopened[0]!.elements.map(({ type }) => type)).toEqual(['media']);
		handler.dispose();
	});

	it('keeps a clip while another object still plays the part', async () => {
		const { handler, slides, save } = await openClips();
		const [slide, other] = slides;
		other!.elements = [...other!.elements, { ...slide!.elements[0]!, id: 'copy' }];
		await save();
		const { elements } = slide!;
		slide!.elements = [];
		const kept = clips(await save());
		expect(kept.length).toBeGreaterThan(0);
		other!.elements = other!.elements.filter(({ type }) => type !== 'media');
		expect(clips(await save())).toEqual([]);
		slide!.elements = elements;
		expect(clips(await save()).length).toBeGreaterThan(0);
		handler.dispose();
	});

	it('leaves out the clip of a deleted slide', async () => {
		const { handler, slides, save } = await openClips();
		slides.shift();
		expect(clips(await save())).toEqual([]);
		handler.dispose();
	});

	it('leaves out the sound of a removed transition and has it again after an undo', async () => {
		const { handler: maker, data, createSlide } = await PptxHandler.createBlank();
		data.slides = [createSlide('Blank').addText('Text').build()];
		const zip = await JSZip.loadAsync(await maker.save(data.slides));
		maker.dispose();
		const edit = async (path: string, from: string, to: string) => {
			const xml = await zip.file(path)!.async('string');
			expect(xml).toContain(from);
			zip.file(path, xml.replace(from, to + from));
		};
		await edit(
			'ppt/slides/slide1.xml',
			'</p:sld>',
			'<p:transition><p:fade/><p:sndAc><p:stSnd><p:snd r:embed="rIdS" name="ding.wav"/></p:stSnd></p:sndAc></p:transition>',
		);
		await edit(
			'ppt/slides/_rels/slide1.xml.rels',
			'</Relationships>',
			'<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio" Target="../media/ding.wav"/>',
		);
		await edit(
			'[Content_Types].xml',
			'</Types>',
			'<Default Extension="wav" ContentType="audio/wav"/>',
		);
		zip.file('ppt/media/ding.wav', 'RIFF');
		const handler = new PptxHandler();
		const { slides } = await handler.load(await zip.generateAsync({ type: 'arraybuffer' }));
		const sound = async () =>
			(await JSZip.loadAsync(await handler.save(slides))).file('ppt/media/ding.wav');
		const { transition } = slides[0]!;
		expect(await sound()).not.toBeNull();
		slides[0]!.transition = { type: 'none' };
		expect(await sound()).toBeNull();
		slides[0]!.transition = transition;
		expect(await sound()).not.toBeNull();
		handler.dispose();
	});

	it('keeps the clip in a file saved from a shared session', async () => {
		const { handler, slides, save } = await openClips();
		slides[0]!.elements = [];
		expect(clips(await save({ sharedSession: true }))).toHaveLength(1);
		expect(clips(await save())).toEqual([]);
		handler.dispose();
	});

	it('saves a clip that is new in a shared session once, and not after its undo', async () => {
		const { handler, createSlide } = await PptxHandler.createBlank();
		const told = createSlide('Blank').addMedia('video', CLIP, { name: 'A' }).build();
		(told.elements[0] as { posterFrameData?: string }).posterFrameData = PNG;
		const rest = createSlide('Blank').addText('Text').build();
		// The session gives every save the slides anew, without the parts of an earlier one.
		const media = async (...slides: PptxSlide[]) => {
			const room = slides.map((slide) => shareModel({ ...structuredClone(slide), isDirty: true }));
			const zip = await JSZip.loadAsync(await handler.save(room, { sharedSession: true }));
			return Object.keys(zip.files).filter((name) => /^ppt\/media\/./u.test(name));
		};
		const parts = await media(told, rest);
		expect(parts).toHaveLength(2);
		expect(await media(told, rest)).toEqual(parts);
		expect(await media({ ...told, elements: [] }, rest)).toEqual([]);
		expect(await media(told, rest)).toHaveLength(2);
		expect(await media(rest)).toEqual([]);
		handler.dispose();
	});

	it('writes no timing for a clip that a shared session could not take', async () => {
		const { handler, createSlide } = await PptxHandler.createBlank();
		const slide = createSlide('Blank').addMedia('audio', CLIP, { name: 'A' }).build();
		Object.assign(slide.elements[0]!, {
			mediaData: `ooxml-media:${'0'.repeat(32)}`,
			isNarration: true,
			autoPlay: true,
		});
		const zip = await JSZip.loadAsync(await handler.save([slide]));
		const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
		expect(xml).not.toContain('<p:pic>');
		expect(xml).not.toContain('<p:timing');
		handler.dispose();
	});
});
