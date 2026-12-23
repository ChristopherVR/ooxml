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
import { replacePicturePatch } from '../../utils/picture-edits';
import { readPictureTile } from './picture-tile-parse';
import {
	applyExistingPictureLayout,
	isSwitchedToPictureFill,
	pictureFingerprint,
	restoreInheritedFill,
	shapePictureFillLayout,
} from './save-picture-fill';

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

/** Save a one-shape deck filled with `fill`, reload it, edit its picture fields and save again. */
async function editedPlacement(fill: FillInput, layout: PptxImageLayout) {
	const { handler, slides } = await loadedDeck(fill);
	const [slide] = slides;
	const [element] = slide!.elements as Loaded[];
	const next = { ...slide!, elements: [{ ...element!, ...layout }] };
	const bytes = await handler.save([next as PptxSlide]);
	const zip = await JSZip.loadAsync(bytes);
	const raw = (await zip.file('ppt/slides/slide1.xml')?.async('string')) ?? '';
	const xml = raw.replace(/<([\w:]+)([^<>]*)><\/\1>/gu, '<$1$2/>');
	return /<a:blipFill\b.*?<\/a:blipFill>/su.exec(xml)?.[0] ?? '';
}

/** An editor's patch clears a field by setting it to `undefined`. */
const NO_TILE = {
	tileOffsetX: undefined,
	tileOffsetY: undefined,
	tileScaleX: undefined,
	tileScaleY: undefined,
	tileFlip: undefined,
	tileAlignment: undefined,
} as unknown as PptxImageLayout;

describe('a loaded picture-filled shape', () => {
	it('switches from stretch to tile', async () => {
		const fill = await editedPlacement(
			{ type: 'image', url: PNG },
			{ tileScaleX: 0.5, tileScaleY: 0.5, tileAlignment: 'ctr' },
		);
		expect(fill).toMatch(/<a:blip r:embed="rId\d+"\/><a:tile\b/u);
		expect(fill).toContain('sx="50000"');
		expect(fill).toContain('algn="ctr"');
		expect(fill).not.toContain('a:stretch');
	});

	it('switches from tile to an offset stretch', async () => {
		const fill = await editedPlacement(
			{ type: 'image', url: PNG, mode: 'tile' },
			{ ...NO_TILE, fillRectLeft: 0.25, fillRectBottom: -0.1 },
		);
		expect(fill).not.toContain('a:tile');
		expect(fill).toContain('<a:stretch><a:fillRect l="25000" t="0" r="0" b="-10000"/></a:stretch>');
	});

	it('saves edited stretch offsets, and clears them', async () => {
		const offset: FillInput = {
			type: 'image',
			url: PNG,
			fillRect: { l: 0.1, t: 0, r: 0, b: 0 },
		};
		expect(await editedPlacement(offset, { fillRectLeft: 0.2 })).toContain('l="20000"');
		expect(await editedPlacement(offset, { fillRectLeft: 0 })).not.toContain('l="10000"');
	});

	it('saves another picture chosen for it in place, as a shape with the same tile', async () => {
		const { handler, slides } = await loadedDeck({ type: 'image', url: PNG, mode: 'tile' });
		const slide = slides[0]!;
		const element = slide.elements[0] as Loaded;
		const bytes = await handler.save([
			{
				...slide,
				elements: [
					{
						...element,
						tileScaleX: 0.5,
						...replacePicturePatch(OTHER_PNG),
					},
				],
			} as PptxSlide,
		]);
		const zip = await JSZip.loadAsync(bytes);
		const xml = (await zip.file('ppt/slides/slide1.xml')?.async('string')) ?? '';
		expect(xml).toContain('<p:sp>');
		expect(xml).not.toContain('<p:pic>');
		const reloaded = (await new PptxHandler().load(arrayBufferOf(bytes))).slides[0]!
			.elements[0] as Loaded & { imagePath?: string };
		expect(reloaded).toMatchObject({ type: 'picture', tileScaleX: 0.5 });
		expect(await zip.file(reloaded.imagePath!)!.async('base64')).toBe(OTHER_PNG.split(',')[1]);
	});
});

describe('applyExistingPictureLayout', () => {
	const ctx = {
		emuPerPx: 9525,
		parse: () => {
			throw new Error('an unedited placement must not be rebuilt');
		},
		embed: () => undefined,
		warn: () => {},
	};

	it('saves stretch insets edited over a bare tile', () => {
		const bare = { 'a:blip': {}, 'a:tile': '' };
		const stretch = { 'a:fillRect': { '@_l': '25000' } };
		applyExistingPictureLayout(
			bare as never,
			{ fillRectLeft: 0.25 },
			{
				...ctx,
				parse: () => ({ 'a:blipFill': { 'a:blip': {}, 'a:stretch': stretch } }),
			},
		);
		expect(bare).toEqual({ 'a:blip': {}, 'a:stretch': stretch });
	});

	it('switches a bare tile to a plain stretch', () => {
		const bare = { 'a:blip': {}, 'a:tile': '' };
		const stretch = { 'a:fillRect': '' };
		applyExistingPictureLayout(bare as never, NO_TILE, {
			...ctx,
			parse: () => ({ 'a:blipFill': { 'a:blip': {}, 'a:stretch': stretch } }),
		});
		expect(bare).toEqual({ 'a:blip': {}, 'a:stretch': stretch });
	});

	it('keeps a bare tile for an element an older version put in a room without its fields', () => {
		const bare = { 'a:blip': {}, 'a:tile': '' };
		applyExistingPictureLayout(bare as never, {}, ctx);
		expect(bare).toEqual({ 'a:blip': {}, 'a:tile': '' });
	});

	it('keeps an unedited bare tile and an unedited stretch as written', () => {
		const bare = { 'a:blip': {}, 'a:tile': '' };
		applyExistingPictureLayout(bare as never, readPictureTile(bare as never, 9525), {
			...ctx,
			parse: () => ({ 'a:blipFill': { 'a:tile': { '@_sx': '100000', '@_sy': '100000' } } }),
		});
		expect(bare).toEqual({ 'a:blip': {}, 'a:tile': {} });
		const strict = { 'a:stretch': { 'a:fillRect': { '@_l': '10%' } } };
		applyExistingPictureLayout(strict, { fillRectLeft: 0.1 }, ctx);
		expect(strict).toEqual({ 'a:stretch': { 'a:fillRect': { '@_l': '10%' } } });
	});
});

/** 1x1 PNG with other bytes than {@link PNG}. */
const OTHER_PNG =
	'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';

describe('a theme-styled shape given a picture and saved again', () => {
	/** A loaded deck whose only shape takes its fill from `a:fillRef`. */
	async function themedDeck() {
		const { handler, createSlide } = await PresentationBuilder.create();
		const slide = createSlide('Blank');
		slide.addShape('rect', {
			x: 10,
			y: 10,
			width: 100,
			height: 80,
			fill: { type: 'solid', color: '#336699' },
		});
		const zip = await JSZip.loadAsync(await handler.save([slide.build()]));
		const part = 'ppt/slides/slide1.xml';
		const xml = (await zip.file(part)!.async('string'))
			.replace(/<a:solidFill>.*?<\/a:solidFill>/su, '')
			.replace(/<p:style>.*?<\/p:style>/su, '')
			.replace(
				'</p:spPr>',
				'</p:spPr><p:style><a:lnRef idx="0"><a:schemeClr val="accent1"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"/></p:style>',
			);
		zip.file(part, xml);
		const loader = new PptxHandler();
		const data = await loader.load(await zip.generateAsync({ type: 'arraybuffer' }));
		return { handler: loader, slide: data.slides[0]! };
	}

	/** Save the shape with `style`, and give its `p:spPr` and the bytes of the picture it uses. */
	async function savedWith(handler: PptxHandler, slide: PptxSlide, style: ShapeStyle) {
		const [element] = slide.elements as Loaded[];
		const next = { ...slide, elements: [{ ...element!, shapeStyle: style }] };
		const zip = await JSZip.loadAsync(await handler.save([next as PptxSlide]));
		const xml = await zip.file('ppt/slides/slide1.xml')!.async('string');
		const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string');
		const spPr = /<p:spPr>.*?<\/p:spPr>/su.exec(xml)![0];
		const id = /r:embed="([^"]+)"/u.exec(spPr)?.[1];
		const rel = id && rels.match(/<Relationship [^>]*>/gu)?.find((it) => it.includes(`"${id}"`));
		const target = rel && /Target="\.\.\/([^"]+)"/u.exec(rel)?.[1];
		return { spPr, id, picture: target && (await zip.file(`ppt/${target}`)!.async('base64')) };
	}

	it('gives the theme fill back when the picture is undone', async () => {
		const { handler, slide } = await themedDeck();
		const style = (slide.elements[0] as Loaded).shapeStyle!;
		const picture: ShapeStyle = { ...style, fillMode: 'image', fillImageUrl: PNG };
		expect((await savedWith(handler, slide, picture)).spPr).toContain('a:blipFill');
		const undone = await savedWith(handler, slide, style);
		expect(undone.spPr).not.toMatch(/<a:(?:blip|solid|no|grad)Fill/u);
	});

	it('keeps an empty fill element the file came with', async () => {
		const { handler, slide } = await themedDeck();
		const [element] = slide.elements as Loaded[];
		const spPr = (element!.rawXml as Record<string, Record<string, unknown>>)['p:spPr']!;
		spPr['a:gradFill'] = '';
		expect((await savedWith(handler, slide, element!.shapeStyle!)).spPr).toContain('a:gradFill');
	});

	it('saves a tile and another picture chosen after the first save', async () => {
		const { handler, slide } = await themedDeck();
		const style = (slide.elements[0] as Loaded).shapeStyle!;
		const picture: ShapeStyle = { ...style, fillMode: 'image', fillImageUrl: PNG };
		const first = await savedWith(handler, slide, picture);
		const tiled: ShapeStyle = {
			...picture,
			fillImageMode: 'tile',
			fillImageLayout: { tileScaleX: 0.5 },
		};
		const second = await savedWith(handler, slide, tiled);
		expect(second.spPr).toContain('sx="50000"');
		// The same picture keeps its relationship instead of another copy.
		expect(second.id).toBe(first.id);
		const other = await savedWith(handler, slide, { ...tiled, fillImageUrl: OTHER_PNG });
		expect(other.id).not.toBe(first.id);
		expect(other.picture).toBe(OTHER_PNG.slice(OTHER_PNG.indexOf(',') + 1));
		expect(other.spPr.match(/<a:blipFill/gu)).toHaveLength(1);
	});

	it('stores a picture once for two shapes, and not again when an undo is redone', async () => {
		const { handler, slide } = await themedDeck();
		const [element] = slide.elements as Loaded[];
		const filled: ShapeStyle = {
			...element!.shapeStyle!,
			fillMode: 'image',
			fillImageUrl: PNG,
		};
		const media = async (elements: Loaded[]) => {
			const saved = await handler.save([{ ...slide, elements } as PptxSlide]);
			const zip = await JSZip.loadAsync(saved);
			return zip.file(/^ppt\/media\//u).length;
		};
		const plain = await media([element!]);
		const pair = [
			{ ...element!, shapeStyle: filled },
			{ ...element!, id: 'second', shapeStyle: filled },
		];
		expect(await media(pair)).toBe(plain + 1);
		await media([element!]);
		expect(await media(pair)).toBe(plain + 1);
	});
});

describe('restoreInheritedFill', () => {
	const solid: ShapeStyle = { fillMode: 'solid', fillColor: '#ff0000' };

	it('gives a:grpFill back only to a child authored with it', () => {
		const written = () => ({ 'a:solidFill': { 'a:srgbClr': { '@_val': '00FF00' } } });
		const child = written();
		restoreInheritedFill(child, { ...solid, inheritsGroupFill: true }, solid);
		expect(child).toEqual({ 'a:grpFill': {} });
		const own = written();
		restoreInheritedFill(own, solid, solid);
		expect(own).toEqual(written());
		const edited = written();
		restoreInheritedFill(
			edited,
			{ ...solid, fillColor: '#00ff00', inheritsGroupFill: true },
			solid,
		);
		expect(edited).toEqual(written());
	});

	it('takes the written fill off a placeholder painted by its layout, not an authored empty one', () => {
		const style: ShapeStyle = {
			fillMode: 'image',
			fillImageUrl: PNG,
			inheritedFillImage: { fingerprint: pictureFingerprint(PNG) },
		};
		const spPr = { 'a:solidFill': {}, 'a:gradFill': '', 'a:ln': {} };
		restoreInheritedFill(spPr, style);
		expect(spPr).toEqual({ 'a:gradFill': '', 'a:ln': {} });
	});
});

describe('isSwitchedToPictureFill', () => {
	const picture: ShapeStyle = { fillMode: 'image', fillImageUrl: PNG };
	const placeholder = { 'p:nvSpPr': { 'p:nvPr': { 'p:ph': '' } }, 'p:spPr': {} };

	it('saves a picture on a shape whose fill came only from its theme style', () => {
		const styled = { ...picture, inheritedFillStyle: { fillMode: 'solid' as const } };
		expect(isSwitchedToPictureFill({ 'p:spPr': {} }, styled)).toBe(true);
		expect(isSwitchedToPictureFill(placeholder, styled)).toBe(true);
	});

	it('saves a picture on a shape with no fill at all, unless its layout gave it', () => {
		expect(isSwitchedToPictureFill({ 'p:spPr': {} }, picture)).toBe(true);
		expect(isSwitchedToPictureFill(placeholder, picture)).toBe(true);
		const inherited = { ...picture, inheritedFillImage: { fingerprint: pictureFingerprint(PNG) } };
		expect(isSwitchedToPictureFill(placeholder, inherited)).toBe(false);
		expect(isSwitchedToPictureFill(placeholder, { ...inherited, fillImageMode: 'tile' })).toBe(
			true,
		);
		expect(isSwitchedToPictureFill(placeholder, { ...inherited, fillImageUrl: OTHER_PNG })).toBe(
			true,
		);
	});

	it('leaves a placeholder without the record alone when its layout has a picture', () => {
		const layout = () => true;
		expect(isSwitchedToPictureFill(placeholder, picture, undefined, layout)).toBe(false);
		// A fill of its own, or a record of a picture that could not be read, says otherwise.
		const filled = { 'p:spPr': { 'a:blipFill': {} } };
		expect(isSwitchedToPictureFill(filled, picture, undefined, layout)).toBe(true);
		const unread = { ...picture, inheritedFillImage: {} };
		expect(isSwitchedToPictureFill(placeholder, unread, undefined, layout)).toBe(true);
	});

	it('keeps a:grpFill on a child its group still paints, and not on one given another picture', () => {
		const child = { 'p:spPr': { 'a:grpFill': '' } };
		expect(isSwitchedToPictureFill(child, picture, { ...picture })).toBe(false);
		expect(isSwitchedToPictureFill(child, picture, { ...picture, fillImageUrl: 'other' })).toBe(
			true,
		);
	});

	it('writes the fill of an earlier save again', () => {
		expect(isSwitchedToPictureFill({ 'p:spPr': { 'a:blipFill': {} } }, picture)).toBe(true);
	});
});
