import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import corpus from './__fixtures__/word-theme-picker-variants.json';
import { parseTheme } from './theme';
import { fractionToThemeByte, resolveThemeColorReference } from './theme-color';
import type { ThemeColorReference } from './theme-model';
import {
	WORD_THEME_PICKER_TOKENS,
	wordThemePickerPalette,
	wordThemePickerReference,
} from './theme-picker';

const theme = parseTheme(
	readFileSync(new URL('./__fixtures__/word-theme-native.xml', import.meta.url), 'utf8'),
);
const COLUMNS = [
	'Background 1',
	'Text 1',
	'Background 2',
	'Text 2',
	...[1, 2, 3, 4, 5, 6].map((n) => `Accent ${n}`),
];
const written = (reference: ThemeColorReference) =>
	reference.tint !== undefined
		? `themeTint=${fractionToThemeByte(reference.tint)}`
		: reference.shade !== undefined
			? `themeShade=${fractionToThemeByte(reference.shade)}`
			: '';

describe("Word's Theme Colors grid", () => {
	// Theme references in 2,744 Word-saved documents (issue attachments and the docx corpus):
	// the bytes Word's grid writes for its steps, with the colour cached in the Office theme.
	it.each([
		['Text 1', 'lighter', 50, 'themeTint=80', '7F7F7F'],
		['Text 1', 'lighter', 35, 'themeTint=A6', '595959'],
		['Text 1', 'lighter', 25, 'themeTint=BF', '404040'],
		['Text 1', 'lighter', 15, 'themeTint=D9', '262626'],
		['Text 1', 'lighter', 5, 'themeTint=F2', '0D0D0D'],
		['Background 1', 'darker', 50, 'themeShade=80', '808080'],
		['Background 1', 'darker', 35, 'themeShade=A6', 'A6A6A6'],
		['Background 1', 'darker', 25, 'themeShade=BF', 'BFBFBF'],
		['Background 1', 'darker', 15, 'themeShade=D9', 'D9D9D9'],
		['Background 1', 'darker', 5, 'themeShade=F2', 'F2F2F2'],
		['Accent 1', 'lighter', 80, 'themeTint=33', 'D9E2F3'],
		['Accent 6', 'darker', 50, 'themeShade=80', '385623'],
		['Accent 2', 'darker', 25, 'themeShade=BF', 'C45911'],
		['Text 2', 'lighter', 75, 'themeTint=40', undefined],
	] as const)('%s, %s %d%% is %s', (name, kind, percent, step, cached) => {
		const reference = wordThemePickerReference(COLUMNS.indexOf(name), { kind, percent })!;
		expect(written(reference)).toBe(step);
		if (cached) expect(resolveThemeColorReference(reference, theme)).toBe(`#${cached}`);
	});

	// Rows from generate-word-theme-picker-variants.py: the token Word 16 saves for each column and
	// the colour it caches for each byte, through the object model.
	it.each(corpus.rows)('caches the colour Word saves: %s', (row) => {
		const [name, , token, step, cached] = row.split('|') as [
			string,
			string,
			string,
			string,
			string,
		];
		const base = wordThemePickerReference(COLUMNS.indexOf(name))!;
		expect(base.token).toBe(token);
		const [attr, byte] = step.split('=');
		const fraction = byte ? Number.parseInt(byte, 16) / 255 : undefined;
		const reference: ThemeColorReference =
			fraction === undefined
				? base
				: attr === 'themeTint'
					? { ...base, tint: fraction }
					: { ...base, shade: fraction };
		expect(resolveThemeColorReference(reference, theme)).toBe(`#${cached}`);
	});

	it('builds the grid from the document theme, each swatch the colour it applies', () => {
		const palette = wordThemePickerPalette(theme);
		expect(palette.map((column) => column.base.hex)).toEqual([
			'#ffffff',
			'#000000',
			'#e7e6e6',
			'#44546a',
			'#4472c4',
			'#ed7d31',
			'#a5a5a5',
			'#ffc000',
			'#5b9bd5',
			'#70ad47',
		]);
		expect(palette[4]!.variants.map((swatch) => swatch.hex)).toEqual([
			'#d9e2f3',
			'#b4c6e7',
			'#8eaadb',
			'#2f5496',
			'#1f3864',
		]);
		expect(palette[1]!.variants[0]!.label).toBe('Text 1, Lighter 50%');
		const other = parseTheme(
			readFileSync(
				new URL('./__fixtures__/word-theme-native.xml', import.meta.url),
				'utf8',
			).replace(/<a:accent1>.*?<\/a:accent1>/, '<a:accent1><a:srgbClr val="196B24" /></a:accent1>'),
		);
		expect(wordThemePickerPalette(other)[4]!.base.hex).toBe('#196b24');
		expect(WORD_THEME_PICKER_TOKENS).toHaveLength(10);
	});
});
