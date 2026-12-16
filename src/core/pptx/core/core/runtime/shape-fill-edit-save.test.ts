/**
 * Format Shape > Fill edits made on a LOADED shape, saved and reloaded: a
 * solid shape switched to a tiled or offset picture fill, and gradient stop
 * brightness and opacity edits on plain and theme stops.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../builders/sdk/PresentationBuilder';
import type { FillInput } from '../../builders/sdk/types';
import { gradientStopBrightness, withGradientStopBrightness } from '../../color';
import { PptxHandler } from '../../PptxHandler';
import type { PptxElement, PptxImageLayout, PptxSlide, ShapeStyle } from '../../types';
import { shapePictureFillLayout } from './save-picture-fill';

/** 1x1 red PNG. */
const PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

/** The bytes' own `ArrayBuffer`, as the loader takes. */
function arrayBufferOf(bytes: Uint8Array): ArrayBuffer {
	return bytes.slice().buffer as ArrayBuffer;
}

type Loaded = PptxElement & PptxImageLayout & { shapeStyle?: ShapeStyle };

/** A one-slide deck with a single shape, saved once and loaded again. */
async function loadedDeck(fill: FillInput) {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank');
	slide.addShape('rect', { x: 10, y: 10, width: 100, height: 80, fill });
	const bytes = await handler.save([slide.build()]);
	const loader = new PptxHandler();
	const data = await loader.load(arrayBufferOf(bytes));
	return { handler: loader, slides: data.slides };
}

/** Edit the first element's style, save, and return the slide XML and the reloaded element. */
async function saveEdited(
	handler: PptxHandler,
	slides: PptxSlide[],
	edit: (style: ShapeStyle) => ShapeStyle,
): Promise<{ xml: string; element: Loaded | undefined }> {
	const [slide] = slides;
	if (!slide) throw new Error('no slide');
	const [element] = slide.elements as Loaded[];
	if (!element?.shapeStyle) throw new Error('no shape');
	const next = { ...slide, elements: [{ ...element, shapeStyle: edit(element.shapeStyle) }] };
	const bytes = await handler.save([next as PptxSlide]);
	const zip = await JSZip.loadAsync(bytes);
	const raw = (await zip.file('ppt/slides/slide1.xml')?.async('string')) ?? '';
	// The writer spells empty elements `<x></x>`; compare them as `<x/>`.
	const xml = raw.replace(/<([\w:]+)([^<>]*)><\/\1>/gu, '<$1$2/>');
	const reloaded = await new PptxHandler().load(arrayBufferOf(bytes));
	return { xml, element: reloaded.slides[0]?.elements[0] as Loaded | undefined };
}

describe('a loaded shape switched to a picture fill', () => {
	it('saves a tiled picture fill with its placement in place of the solid fill', async () => {
		const { handler, slides } = await loadedDeck({ type: 'solid', color: '#336699' });
		const { xml, element } = await saveEdited(handler, slides, (style) => ({
			...style,
			fillMode: 'image',
			fillImageUrl: PNG,
			fillImageMode: 'tile',
			fillImageLayout: {
				tileOffsetX: 4,
				tileOffsetY: 2,
				tileScaleX: 0.5,
				tileScaleY: 0.25,
				tileAlignment: 'ctr',
				tileFlip: 'xy',
			},
		}));
		const spPr = /<p:spPr>.*?<\/p:spPr>/su.exec(xml)?.[0] ?? '';
		expect(spPr).not.toContain('a:solidFill');
		const tile = /<a:tile\b[^>]*>/u.exec(spPr)?.[0] ?? '';
		for (const attr of [
			'tx="38100"',
			'ty="19050"',
			'sx="50000"',
			'sy="25000"',
			'algn="ctr"',
			'flip="xy"',
		]) {
			expect(tile).toContain(attr);
		}
		expect(element).toMatchObject({
			type: 'picture',
			tileOffsetX: 4,
			tileOffsetY: 2,
			tileScaleX: 0.5,
			tileScaleY: 0.25,
			tileAlignment: 'ctr',
			tileFlip: 'xy',
		});
	});

	it('saves stretch offsets as a:fillRect', async () => {
		const { handler, slides } = await loadedDeck({ type: 'solid', color: '#336699' });
		const { xml, element } = await saveEdited(handler, slides, (style) => ({
			...style,
			fillMode: 'image',
			fillImageUrl: PNG,
			fillImageMode: 'stretch',
			fillImageLayout: {
				fillRectLeft: 0.1,
				fillRectTop: 0,
				fillRectRight: -0.2,
				fillRectBottom: 0,
			},
		}));
		expect(xml).toMatch(/<a:stretch><a:fillRect l="10000" t="0" r="-20000" b="0"\s*\/?>/u);
		expect(element).toMatchObject({ type: 'picture', fillRectLeft: 0.1, fillRectRight: -0.2 });
	});
});

describe('shapePictureFillLayout', () => {
	const layout: PptxImageLayout = { tileScaleX: 2, fillRectLeft: 0.1 };
	it('writes a bare tile for a tiled fill without placement fields', () => {
		expect(shapePictureFillLayout({ fillImageMode: 'tile' }, 9525)).toEqual({ tile: {} });
	});
	it('keeps only the tile fields of a tiled fill', () => {
		expect(
			shapePictureFillLayout({ fillImageMode: 'tile', fillImageLayout: layout }, 9525),
		).toEqual({ tile: { scaleX: 2 } });
	});
	it('writes the fill rectangle of a stretched fill', () => {
		expect(
			shapePictureFillLayout(
				{ fillImageMode: 'stretch', fillImageLayout: { fillRectLeft: 0.1 } },
				9525,
			),
		).toEqual({ fillRect: { l: 0.1, t: 0, r: 0, b: 0 } });
	});
});

describe('gradient stop brightness and opacity edits', () => {
	const gradient: FillInput = {
		type: 'gradient',
		stops: [
			{ color: '#336699', position: 0 },
			{ color: '#ffffff', position: 100 },
		],
	};

	it('saves a plain stop brightness as lumMod/lumOff on its base colour and reads it back', async () => {
		const { handler, slides } = await loadedDeck(gradient);
		const { xml, element } = await saveEdited(handler, slides, (style) => ({
			...style,
			fillGradientStops: (style.fillGradientStops ?? []).map((stop, index) =>
				index === 0 ? withGradientStopBrightness(stop, 40) : stop,
			),
		}));
		expect(xml).toMatch(
			/<a:gs pos="0"><a:srgbClr val="336699"><a:lumMod val="60000"\/><a:lumOff val="40000"\/><\/a:srgbClr><\/a:gs>/u,
		);
		const stop = element?.shapeStyle?.fillGradientStops?.[0];
		expect(stop && gradientStopBrightness(stop)).toBe(40);
	});

	it('saves an opacity edited on a theme stop', async () => {
		const { handler, slides } = await loadedDeck(gradient);
		const { xml } = await saveEdited(handler, slides, (style) => ({
			...style,
			fillGradientStops: (style.fillGradientStops ?? []).map((stop, index) =>
				index === 0 ? { ...stop, colorRef: { scheme: 'accent1' }, opacity: 0.5 } : stop,
			),
		}));
		expect(xml).toMatch(
			/<a:gs pos="0"><a:schemeClr val="accent1"><a:alpha val="50000"\/><\/a:schemeClr><\/a:gs>/u,
		);
	});

	it('saves an opacity edited on a preserved colour', async () => {
		const { handler, slides } = await loadedDeck(gradient);
		const { xml } = await saveEdited(handler, slides, (style) => ({
			...style,
			fillGradientStops: (style.fillGradientStops ?? []).map((stop, index) =>
				index === 1 ? { ...stop, opacity: 0.25 } : stop,
			),
		}));
		expect(xml).toMatch(
			/<a:gs pos="100000"><a:srgbClr val="FFFFFF"><a:alpha val="25000"\/><\/a:srgbClr><\/a:gs>/iu,
		);
	});
});

describe('gradientStopBrightness', () => {
	it('reads a theme ref pair and edits it through the theme map', () => {
		const stop = { color: '#000000', position: 0, colorRef: { scheme: 'accent1' as const } };
		const lighter = withGradientStopBrightness(stop, 50, { accent1: '#4472c4' });
		expect(lighter.colorRef).toEqual({ scheme: 'accent1', lumMod: 0.5, lumOff: 0.5 });
		expect(gradientStopBrightness(lighter)).toBe(50);
		const darker = withGradientStopBrightness(lighter, -25, { accent1: '#4472c4' });
		expect(darker.colorRef).toEqual({ scheme: 'accent1', lumMod: 0.75 });
		expect(gradientStopBrightness(darker)).toBe(-25);
		const reset = withGradientStopBrightness(darker, 0, { accent1: '#4472c4' });
		expect(reset.colorRef).toEqual({ scheme: 'accent1' });
		expect(reset.color).toBe('#4472c4');
	});

	it('returns to the base colour of a plain stop', () => {
		const stop = { color: '#336699', position: 0, opacity: 1 };
		const lighter = withGradientStopBrightness(stop, 30);
		expect(lighter.color).not.toBe('#336699');
		expect(withGradientStopBrightness(lighter, 0).color).toBe('#336699');
	});
});
