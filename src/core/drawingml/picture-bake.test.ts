import { describe, expect, it } from 'vitest';
import { loadDocx, type Paragraph } from '../docx/index';
import { inlinePicture, picturePackage } from '../docx/test-support/picture-package';
import { applyBakedEffects, pictureEffectBakeSpec } from './picture-bake';
import type { DrawingColor } from './types';

const hex = (value: DrawingColor) => (value.kind === 'srgb' ? `#${value.value}` : undefined);

async function effectsOf(blip: string) {
	const { model } = await loadDocx(await picturePackage(`<w:p>${inlinePicture('', blip)}</w:p>`));
	return (model.blocks[0] as Paragraph).runs[0]?.image?.pictureFill?.effects;
}

describe('pictureEffectBakeSpec', () => {
	it('turns Recolor presets into a bake spec', async () => {
		expect(pictureEffectBakeSpec(await effectsOf('<a:biLevel thresh="50000"/>'), hex)).toEqual({
			biLevel: 50,
			brightness: 0,
			contrast: 0,
		});
		expect(
			pictureEffectBakeSpec(
				await effectsOf(
					'<a:duotone><a:srgbClr val="000000"/><a:srgbClr val="FF8000"/></a:duotone>',
				),
				hex,
			),
		).toMatchObject({
			duotone: [
				[0, 0, 0],
				[255, 128, 0],
			],
		});
	});

	it('reads Set Transparent Color and bakes it into the alpha', async () => {
		const spec = pictureEffectBakeSpec(
			await effectsOf(
				'<a:clrChange><a:clrFrom><a:srgbClr val="FF0000"/></a:clrFrom><a:clrTo><a:srgbClr val="FF0000"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>',
			),
			hex,
		);
		expect(spec?.clrChange).toEqual({ from: [255, 0, 0], transparent: true });
		const raster: Parameters<typeof applyBakedEffects>[0] = {
			width: 2,
			height: 1,
			data: Uint8Array.of(255, 0, 0, 0, 0, 255),
		};
		const baked = applyBakedEffects(raster, spec!);
		expect([...(baked.alpha?.data ?? [])]).toEqual([0, 255]);
	});

	it('leaves the picture alone for transparency and cached artistic effects only', async () => {
		expect(pictureEffectBakeSpec(await effectsOf('<a:alphaModFix amt="50000"/>'), hex)).toBe(
			undefined,
		);
		expect(pictureEffectBakeSpec(undefined, hex)).toBeUndefined();
	});
});
