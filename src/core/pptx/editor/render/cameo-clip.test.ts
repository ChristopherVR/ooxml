import JSZip from 'jszip';
import type { MediaPptxElement, PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import { must } from '../../test-support/access';
import { clipInCameo, clipsToCameo, findCameo } from './cameo-clip';
import { CAMERA_CLIP_EXTENSION } from './slide-operations';

const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==';

const cameo = (id: string, over: object = {}) => ({
	...{ type: 'image' as const, id, name: 'Cameo', liveFeed: true, imageData: PNG },
	...{ x: 480, y: 260, width: 144, height: 144, rotation: 5, shapeType: 'ellipse' },
	shapeStyle: { strokeColor: '#FF0000', strokeWidth: 4 },
	...over,
});
const clip = (id: string): MediaPptxElement => ({
	...{ type: 'media', mediaType: 'video', mediaData: 'data:video/webm;base64,GkXfow==' },
	...{ id, name: 'Clip', x: 1, y: 1, width: 640, height: 360, posterFrameData: PNG },
	extensionXml: [CAMERA_CLIP_EXTENSION],
});
const box = (id: string, x = 0) => ({
	...{ type: 'shape' as const, id, shapeType: 'rect', x, y: 0, width: 10, height: 10 },
});
const slide = (elements: PptxElement[]): PptxSlide => ({
	...{ id: 's', rId: 'r', slideNumber: 1, elements },
});
const PLACE = { x: 480, y: 260, width: 144, height: 144, rotation: 5, shapeType: 'ellipse' };

it('puts a clip in the frame of the Cameo, also in a group, and leaves other slides alone', () => {
	const group = { ...box('group'), type: 'group' as const, children: [cameo('cam'), box('in')] };
	const placed = must(clipInCameo(slide([box('low'), group, box('top')]), clip('clip')));
	expect(placed.elements.map(({ id }) => id)).toStrictEqual(['low', 'group', 'top']);
	const [first, second] = (placed.elements[1] as typeof group).children;
	expect(first).toMatchObject({ ...PLACE, id: 'clip', type: 'media', startMode: 'auto' });
	expect(second).toStrictEqual(box('in'));
	expect(clipInCameo(slide([box('low')]), clip('clip'))).toBeUndefined();
	const free = clipInCameo(slide([cameo('cam', { shapeType: 'custom' })]), clip('clip'));
	expect(must(free).elements[0]).toMatchObject({ shapeType: 'rect' });
});

it('turns the first clip into a Cameo and takes the others off', () => {
	const reset = clipsToCameo(slide([box('low'), clip('a'), clip('b')]), () => cameo('new'));
	expect(reset.elements.map(({ id }) => id)).toStrictEqual(['low', 'new']);
	expect(reset.elements[1]).toMatchObject({ x: 1, width: 640, shapeType: 'rect', liveFeed: true });
	const kept = clipsToCameo(slide([cameo('cam'), clip('a')]), () => cameo('new'));
	expect(kept.elements.map(({ id }) => id)).toStrictEqual(['cam']);
	expect(findCameo(kept.elements)?.id).toBe('cam');
});

it('saves the clip and the Cameo after it with their style and effects, and no stale playback', async () => {
	const { handler, data, createSlide } = await PresentationBuilder.create();
	const authored = createSlide('Blank').build();
	authored.elements.push(cameo('cam'), box('top'));
	authored.animations = [
		{ elementId: 'cam', entrance: 'fadeIn', durationMs: 500, order: 0, trigger: 'onClick' },
		{
			...{ elementId: 'top', emphasis: 'spin', durationMs: 500, order: 1 },
			...{ trigger: 'onShapeClick', triggerShapeId: 'cam' },
		},
	];
	data.slides.push(authored);
	const read = async (bytes: Uint8Array) => {
		const from = new PptxHandler();
		const deck = await from.load(bytes);
		const zip = await JSZip.loadAsync(bytes);
		const xml = await must(zip.file('ppt/slides/slide1.xml')).async('string');
		return { from, xml, slide: must(deck.slides[0]) };
	};
	const before = await read(await handler.save(data.slides));
	const placed = must(clipInCameo(before.slide, clip('clip')));
	const recorded = await read(await before.from.save([placed]));
	expect(recorded.slide.elements[0]).toMatchObject({ ...PLACE, type: 'media', autoPlay: true });
	expect(recorded.slide.elements[0]).toMatchObject({ shapeStyle: { strokeWidth: 4 } });
	const effects = ({ elements, animations }: PptxSlide) => [
		must(animations)[0]?.elementId === elements[0]?.id,
		must(animations)[0]?.entrance,
		must(animations)[1]?.triggerShapeId === elements[0]?.id,
	];
	expect(effects(recorded.slide)).toStrictEqual([true, 'fadeIn', true]);
	expect(recorded.xml).toContain('<p:video');

	const back = clipsToCameo(recorded.slide, () => cameo('new'));
	const reset = await read(await recorded.from.save([back]));
	expect(reset.slide.elements[0]).toMatchObject({ ...PLACE, type: 'picture', liveFeed: true });
	expect(effects(reset.slide)).toStrictEqual([true, 'fadeIn', true]);
	expect(reset.xml).not.toMatch(/<p:video|mediacall/u);
});
