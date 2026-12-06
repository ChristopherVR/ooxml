import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseTheme } from '../theme';
import { withParagraphThemeColors } from './paragraph-theme-colors';

const theme = parseTheme(
	readFileSync(new URL('../__fixtures__/word-theme-native.xml', import.meta.url), 'utf8'),
);

describe('paragraph theme colours in the editor', () => {
	it("resolves theme-coloured shading and borders to Word's cached colours", () => {
		const resolved = withParagraphThemeColors(
			{
				shadingFill: '#FF00FF',
				shadingThemeFill: { token: 'accent2', shade: 0xbf / 255 },
				borders: {
					bottom: {
						style: 'single',
						color: '#FF00FF',
						themeColor: 'accent6',
						themeTint: 0x99 / 255,
					},
					top: { style: 'single', color: '#123456' },
				},
			},
			theme,
		);
		expect(resolved.shadingFill).toBe('#C45911');
		expect(resolved.borders?.bottom?.color).toBe('#A8D08D');
		expect(resolved.borders?.top?.color).toBe('#123456');
	});

	it('leaves formatting without a theme or theme references unchanged', () => {
		const plain = { shadingFill: '#D9D9D9' };
		expect(withParagraphThemeColors(plain, theme)).toBe(plain);
		const themed = { shadingThemeFill: { token: 'accent1' as const } };
		expect(withParagraphThemeColors(themed, undefined)).toBe(themed);
	});
});
