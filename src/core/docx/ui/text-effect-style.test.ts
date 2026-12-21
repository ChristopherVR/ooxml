import { describe, expect, it } from 'vitest';
import { defaultWordTheme } from '../default-theme';
import { layoutTextEffects } from '../layout/text-effects';
import { textEffectColorCss, textEffectStyle, typographyStyle } from './text-effect-style';

const theme = {
	...defaultWordTheme(),
	colors: { ...defaultWordTheme().colors, accent1: '#12AB34', dk2: '#010203' },
	colorMapping: { tx1: 'dk2' as const },
};
const shadow = { blurRad: 0, dist: 38100, dir: 0 };

describe('text effect colours', () => {
	it('takes alpha as transparency: 60000 is 60 % transparent', () => {
		expect(textEffectColorCss({ srgb: '112233', alpha: 60000 })).toBe('#11223366');
		expect(textEffectColorCss({ srgb: '112233', alpha: 0 })).toBe('#112233');
		expect(textEffectColorCss({ srgb: '112233', alpha: 100000 })).toBe('#11223300');
	});

	it('resolves theme colours through the document theme and applies their modifiers', () => {
		expect(textEffectColorCss({ scheme: 'accent1' }, theme)).toBe('#12ab34');
		expect(textEffectColorCss({ scheme: 'tx1' }, theme)).toBe('#010203');
		expect(textEffectColorCss({ srgb: '808080', lumMod: 50000 }, theme)).toBe('#404040');
		expect(
			textEffectStyle({ textShadow: { ...shadow, color: { scheme: 'accent1' } } }, theme),
		).toBe('text-shadow:4px 0px 0px #12ab34');
	});

	it('never lets a string that is not a colour into the CSS', () => {
		const hostile = 'red;background:url(https://evil.test/x)';
		expect(textEffectColorCss({ srgb: hostile })).toBe('#000000');
		expect(textEffectColorCss({ scheme: hostile, lumMod: hostile as never })).toBe('#000000');
		const css = textEffectStyle({
			textGlow: { rad: hostile as never, color: { srgb: hostile, alpha: hostile as never } },
			textOutline: { widthEmu: hostile as never, color: { scheme: hostile } },
			textFill: { color: { srgb: hostile } },
		});
		expect(css).not.toMatch(/url|NaN/);
	});

	it('draws nothing for an effect of size 0, as Word', () => {
		expect(textEffectStyle({ textShadow: { ...shadow, none: true }, textGlow: { rad: 0 } })).toBe(
			'',
		);
	});

	it('gives Print Layout the effects with their colours resolved', () => {
		expect(
			layoutTextEffects(
				{
					textGlow: { rad: 5, color: { scheme: 'accent1', lumMod: 100000, alpha: 60000 } },
					textShadow: { ...shadow, none: true },
					textFill: { custom: true },
				},
				theme,
			),
		).toEqual({ textGlow: { rad: 5, color: { srgb: '12AB34', alpha: 60000 } } });
		expect(layoutTextEffects({ textFill: { custom: true } }, theme)).toBeUndefined();
	});
});

it('draws nothing for effects a collaborator shared that are none', () => {
	for (const effects of [
		{ stylisticSets: 5 },
		{ stylisticSets: [null] },
		{ textFill: 5 },
		{ textFill: { color: { srgb: 'red' } } },
		{ textShadow: null, textGlow: 5, textOutline: 'x' },
		{ textGlow: { rad: 'big' } },
	]) {
		expect(typographyStyle(effects as never)).toEqual([]);
		expect(textEffectStyle(effects as never)).toBe('');
	}
});
