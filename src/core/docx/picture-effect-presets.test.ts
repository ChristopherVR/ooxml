import { describe, expect, it } from 'vitest';
import type { InlineImage } from './inline-model';
import {
	PICTURE_EFFECT_PRESETS,
	pictureEffectPresetOf,
	type PictureEffectSlot,
} from './picture-effect-presets';
import { formatPictureLook as formatPicture } from './picture-look-edit/index';

const picture = {
	relId: 'rId1',
	partName: 'word/media/image1.png',
	contentType: 'image/png',
	widthPx: 100,
	heightPx: 50,
	pictureFill: { kind: 'picture' },
} as InlineImage;
const slots = Object.keys(PICTURE_EFFECT_PRESETS) as PictureEffectSlot[];

describe('the presets of Picture Effects', () => {
	it.each(slots)('%s: every preset is recognised once applied, and none clears it', (slot) => {
		expect(pictureEffectPresetOf(picture, slot)).toBe('none');
		for (const value of PICTURE_EFFECT_PRESETS[slot]) {
			const styled = formatPicture(picture, { key: 'effectPreset', slot, value });
			expect(pictureEffectPresetOf(styled, slot), value).toBe(value);
			const plain = formatPicture(styled, { key: 'effectPreset', slot, value: 'none' });
			expect(pictureEffectPresetOf(plain, slot), value).toBe('none');
		}
	});

	it('keeps the other menus’ effects', () => {
		const both = (['glow', 'softEdge'] as const).reduce(
			(image, slot) =>
				formatPicture(image, {
					key: 'effectPreset',
					slot,
					value: PICTURE_EFFECT_PRESETS[slot][0]!,
				}),
			picture,
		);
		expect(pictureEffectPresetOf(both, 'glow')).toBe(PICTURE_EFFECT_PRESETS.glow[0]);
		expect(pictureEffectPresetOf(both, 'softEdge')).toBe(PICTURE_EFFECT_PRESETS.softEdge[0]);
	});
});
