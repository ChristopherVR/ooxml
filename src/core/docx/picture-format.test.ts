import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { PICTURE_STYLES } from '../drawingml/picture-styles-catalog';
import { pictureRecolorOf } from '../drawingml/picture-recolor';
import { loadDocx, type Paragraph } from './index';
import {
	formatPictureLook as formatPicture,
	type PictureLookEdit as PictureFormatEdit,
} from './picture-look-edit/index';
import { setDrawingWrap } from './drawing-wrap';
import { inlinePicture, picturePackage } from './test-support/picture-package';

const pictures = (loaded: Awaited<ReturnType<typeof loadDocx>>) =>
	loaded.model.blocks.map((block) => (block as Paragraph).runs[0]!);

async function roundTrip(edits: PictureFormatEdit[], floating = false) {
	const ext = '<a:extLst><a:ext uri="keep-me"/></a:extLst>';
	const loaded = await loadDocx(await picturePackage(`<w:p>${inlinePicture('', ext)}</w:p>`));
	const run = pictures(loaded)[0]!;
	const source = run.image!;
	const image = edits.reduce(formatPicture, floating ? setDrawingWrap(source, 'square') : source);
	run.image = image;
	const saved = await loaded.save(loaded.model);
	const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
	expect(xml).toContain('uri="keep-me"');
	expect(source.outline).toBeUndefined();
	return { xml, image: pictures(await loadDocx(saved))[0]!.image! };
}

describe('Word Picture Format', () => {
	it('saves the shared gallery including 3-D, guides, mat fills and effect lists', async () => {
		const loaded = await loadDocx(
			await picturePackage(`<w:p>${inlinePicture()}</w:p>`.repeat(PICTURE_STYLES.length)),
		);
		pictures(loaded).forEach((run, i) => {
			run.image = formatPicture(run.image!, { key: 'style', value: PICTURE_STYLES[i]!.key });
		});
		const reopened = pictures(await loadDocx(await loaded.save(loaded.model)));
		expect(reopened).toHaveLength(28);
		PICTURE_STYLES.forEach((style, i) => {
			const image = reopened[i]!.image!;
			expect(image.geometry?.preset ?? 'rect', style.key).toBe(style.geom);
			expect(image.geometry?.adjustments, style.key).toEqual(style.adj);
			expect(image.outline?.widthEmu, style.key).toBe(style.line?.w);
			expect(image.frameFill?.kind, style.key).toBe(style.fill ? 'solid' : undefined);
			expect(image.picture3d?.shape?.bevelTopHeight, style.key).toBe(style.sp3d?.bevelH);
			if (style.outer)
				expect(image.effects?.effects.some((e) => e.kind === 'outerShadow')).toBe(true);
			if (style.softEdge)
				expect(image.effects?.effects).toContainEqual(
					expect.objectContaining({ kind: 'softEdge', radiusEmu: style.softEdge }),
				);
		});
	});

	it.each([false, true])(
		'keeps independent photo adjustments, frame edits and size, floating %s',
		async (floating) => {
			const { image, xml } = await roundTrip(
				[
					{ key: 'width', value: 2 },
					{ key: 'border', value: '#ac1234' },
					{ key: 'weight', value: 3 },
					{ key: 'effect', value: 'shadow' },
					{ key: 'effect', value: 'glow' },
					{ key: 'effect', value: 'reflection' },
					{ key: 'color', value: 'blackWhite' },
					{ key: 'corrections', brightness: 0.2, contrast: -0.4 },
					{ key: 'transparency', value: 0.25 },
				],
				floating,
			);
			expect(image).toMatchObject({
				widthPx: 192,
				heightPx: 96,
				outline: { widthEmu: 38100, fill: { color: { value: 'AC1234' } } },
			});
			expect(image.effects?.effects.map((e) => e.kind)).toEqual([
				'glow',
				'outerShadow',
				'reflection',
			]);
			expect(image.pictureFill?.effects).toMatchObject([
				{ kind: 'standard', name: 'biLevel', values: { threshold: 0.5 } },
				{ kind: 'luminance', brightness: 0.2, contrast: -0.4 },
				{ kind: 'alphaModFix', amount: 0.75 },
				{ kind: 'unsupported', name: 'extLst' },
			]);
			expect(xml.indexOf('<a:alphaModFix')).toBeLessThan(xml.indexOf('keep-me'));
			expect(floating ? image.placement?.effectExtentPx : image.inlineEffectExtentPx).toEqual({
				left: 4,
				top: 4,
				right: 4,
				bottom: 4,
			});
		},
	);

	it('removes style and adjustments on reset without losing the extension list or resizing', async () => {
		const { image } = await roundTrip([
			{ key: 'height', value: 1 },
			{ key: 'style', value: 'metalOval' },
			{ key: 'color', value: 'sepia' },
			{ key: 'reset' },
		]);
		expect(image.widthPx).toBe(192);
		expect(image.geometry).toBeUndefined();
		expect(image.effects).toBeUndefined();
		expect(image.pictureFill?.effects).toMatchObject([{ kind: 'unsupported', name: 'extLst' }]);
	});
});

describe('Word Picture Format presets', () => {
	it('replaces one effect slot at a time and keeps the others', async () => {
		const { image } = await roundTrip([
			{ key: 'effectPreset', slot: 'shadow', value: 'perspectiveUpperLeft' },
			{ key: 'effectPreset', slot: 'glow', value: '8 accent2' },
			{ key: 'effectPreset', slot: 'reflection', value: 'half4pt' },
			{ key: 'effectPreset', slot: 'softEdge', value: '2.5' },
			{ key: 'effectPreset', slot: 'shadow', value: 'insideTop' },
			{ key: 'effectPreset', slot: 'softEdge', value: 'none' },
		]);
		expect(image.effects?.effects).toMatchObject([
			{ kind: 'glow', radiusEmu: 101600, color: { kind: 'scheme', value: 'accent2' } },
			{ kind: 'innerShadow', directionAngle: 16200000 },
			{ kind: 'reflection', distanceEmu: 50800, endPosition: 55500 },
		]);
	});

	it('sets a bevel and a camera and takes either off alone', async () => {
		const both = await roundTrip([
			{ key: 'effectPreset', slot: 'bevel', value: 'cross' },
			{ key: 'effectPreset', slot: 'rotation', value: 'perspectiveLeft' },
		]);
		expect(both.image.picture3d).toMatchObject({
			scene: { cameraPreset: 'perspectiveLeft', lightRigType: 'threePt' },
			shape: { bevelTopType: 'cross' },
		});
		const flat = formatPicture(both.image, {
			key: 'effectPreset',
			slot: 'rotation',
			value: 'none',
		});
		expect(flat.picture3d?.scene?.cameraPreset).toBe('orthographicFront');
		expect(
			formatPicture(flat, { key: 'effectPreset', slot: 'bevel', value: 'none' }).picture3d,
		).toBeUndefined();
	});

	it('refuses presets that are not in the menus', async () => {
		const loaded = await loadDocx(await picturePackage(`<w:p>${inlinePicture()}</w:p>`));
		const image = pictures(loaded)[0]!.image!;
		for (const [slot, value] of [
			['shadow', 'nowhere'],
			['glow', '9 accent1'],
			['glow', '8 accent9'],
			['softEdge', '3'],
			['bevel', 'round'],
			['rotation', 'orthographicFront'],
		] as const)
			expect(() => formatPicture(image, { key: 'effectPreset', slot, value })).toThrow(RangeError);
		expect(() =>
			formatPicture(image, { key: 'reset', size: { widthPx: NaN, heightPx: 1 } }),
		).toThrow(RangeError);
	});

	it('recolours with theme accents and one recolour replaces another', async () => {
		const { xml, image } = await roundTrip([
			{ key: 'recolor', value: 'washout' },
			{ key: 'recolor', value: 'accent2Light' },
		]);
		expect(xml).not.toContain('<a:lum ');
		expect(xml).toMatch(/<a:schemeClr [^>]*val="accent2"><a:lumMod val="55000"\/>/);
		expect(pictureRecolorOf(image.pictureFill?.effects ?? [])).toBe('accent2Light');
	});

	it('resets the picture and its size', async () => {
		const { image } = await roundTrip([
			{ key: 'height', value: 1 },
			{ key: 'effectPreset', slot: 'glow', value: '5 accent1' },
			{ key: 'reset', size: { widthPx: 8, heightPx: 4 } },
		]);
		expect(image).toMatchObject({ widthPx: 8, heightPx: 4 });
		expect(image.effects).toBeUndefined();
	});
});
