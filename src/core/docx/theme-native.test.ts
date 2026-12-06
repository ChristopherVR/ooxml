import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import native from './__fixtures__/word-theme-colors.json';
import {
	applyThemeShade,
	applyThemeTint,
	isThemeColorToken,
	resolveThemeColorReference,
	themeByteToFraction,
} from './theme-color';
import type { ThemeColorReference } from './theme-model';
import { parseTheme } from './theme';

const theme = parseTheme(
	readFileSync(new URL('./__fixtures__/word-theme-native.xml', import.meta.url), 'utf8'),
);
interface NativeColor {
	themeColor: string;
	expected: string;
	themeTint?: string;
	themeShade?: string;
}
function reference(entry: NativeColor): ThemeColorReference {
	if (!isThemeColorToken(entry.themeColor)) throw new Error('Unexpected native theme token.');
	const result: ThemeColorReference = { token: entry.themeColor };
	const tint = themeByteToFraction(entry.themeTint);
	const shade = themeByteToFraction(entry.themeShade);
	if (tint !== undefined) result.tint = tint;
	if (shade !== undefined) result.shade = shade;
	return result;
}

describe('native Word theme colours', () => {
	it.each([
		['5B9BD5', 0x66, '#BDD6EE'],
		['5B9BD5', 0x99, '#9CC2E5'],
		['5B9BD5', 0xcc, '#7BAEDD'],
		['4EA72E', 0x99, '#8DD873'],
	])('matches the native tint of %s for byte %i', (base, tint, expected) => {
		expect(applyThemeTint(base, tint / 255)).toBe(expected);
	});

	it.each(native.backgrounds)('matches a native page background: $expected', (entry) => {
		expect(resolveThemeColorReference(reference(entry), theme)).toBe(`#${entry.expected}`);
	});

	it('matches every native text tint and shade exactly', () => {
		expect(native.colors).toHaveLength(90);
		for (const entry of native.colors)
			expect(resolveThemeColorReference(reference(entry), theme), JSON.stringify(entry)).toBe(
				`#${entry.expected}`,
			);
	});

	it('gives tint precedence over shade as Word does', () => {
		expect(
			resolveThemeColorReference({ token: 'accent2', tint: 127 / 255, shade: 0.25 }, theme),
		).toBe('#F6BE98');
		// Word 16 saved accent2 with themeTint 80 and themeShade 80 as F6BD97, tint 80 alone.
		expect(
			resolveThemeColorReference({ token: 'accent2', tint: 128 / 255, shade: 128 / 255 }, theme),
		).toBe('#F6BD97');
	});

	it('matches the worked examples of MS-OI29500 17.3.2.6', () => {
		expect(applyThemeShade('C0504D', 0xbf / 255)).toBe('#943634');
		expect(applyThemeTint('4F81BD', 0x99 / 255)).toBe('#95B3D7');
	});
});
