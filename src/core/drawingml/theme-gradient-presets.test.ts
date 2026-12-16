import { describe, expect, it } from 'vitest';

import { rectGradientTileRect, withDrawingGradientGeometry } from './gradient-geometry';
import {
	gradientFocusFillToRect,
	THEME_GRADIENT_PRESET_ACCENTS,
	THEME_GRADIENT_PRESET_KINDS,
	THEME_GRADIENT_PRESETS,
	themeGradientPreset,
} from './theme-gradient-presets';

describe('theme gradient presets', () => {
	it('has one preset per kind and accent, in gallery order', () => {
		expect(THEME_GRADIENT_PRESETS).toHaveLength(
			THEME_GRADIENT_PRESET_KINDS.length * THEME_GRADIENT_PRESET_ACCENTS.length,
		);
		expect(THEME_GRADIENT_PRESETS[0]?.id).toBe('light-accent1');
		expect(THEME_GRADIENT_PRESETS[6]?.id).toBe('topSpotlight-accent1');
		expect(new Set(THEME_GRADIENT_PRESETS.map((preset) => preset.id)).size).toBe(30);
	});

	it('keeps every stop inside the box with sorted positions and canonical luminance', () => {
		for (const preset of THEME_GRADIENT_PRESETS) {
			expect(preset.stops.length).toBeGreaterThanOrEqual(2);
			const positions = preset.stops.map((stop) => stop.position);
			expect(positions).toEqual([...positions].sort((a, b) => a - b));
			for (const stop of preset.stops) {
				expect(stop.position).toBeGreaterThanOrEqual(0);
				expect(stop.position).toBeLessThanOrEqual(1);
				if (stop.lumOff !== undefined) {
					// "Lighter N%": lumMod + lumOff = 1, so the brightness reads back.
					expect((stop.lumMod ?? 1) + stop.lumOff).toBeCloseTo(1, 6);
				}
			}
		}
	});

	it('finds a preset by id', () => {
		expect(themeGradientPreset('radial-accent6')?.accent).toBe('accent6');
		expect(themeGradientPreset('nope')).toBeUndefined();
	});

	it('turns a focus into fillToRect insets', () => {
		expect(gradientFocusFillToRect({ x: 0.5, y: 0 })).toEqual({ l: 0.5, t: 0, r: 0.5, b: 1 });
	});
});

describe('rectGradientTileRect', () => {
	it('is empty from the centre and pulls the far edges from a corner', () => {
		expect(rectGradientTileRect('center')).toEqual({ l: 0, t: 0, r: 0, b: 0 });
		expect(rectGradientTileRect('top-left')).toEqual({ l: -1, t: -1, r: 0, b: 0 });
		expect(rectGradientTileRect('bottom-right')).toEqual({ l: 0, t: 0, r: -1, b: -1 });
	});

	it('is what a geometry change writes', () => {
		const fill = withDrawingGradientGeometry(
			{ kind: 'gradient', stops: [], angle: 90 },
			'rect',
			'top-right',
		);
		expect(fill.tileRect).toEqual(rectGradientTileRect('top-right'));
	});
});
