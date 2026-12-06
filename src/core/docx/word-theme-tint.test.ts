import { describe, expect, it } from 'vitest';
import corpus from './__fixtures__/word-theme-tints.json';
import { applyWordThemeTransform } from './word-theme-tint';

// Recorded by __fixtures__/generate-word-theme-tints.py: the colour Word 16 caches when it saves
// a theme reference, for every tint and shade byte of the Office theme and a sample of bytes
// over seven other themes (grey, saturated, near-white and random colours).
const SLOT: Record<string, string> = {
	dark1: 'dk1',
	light1: 'lt1',
	dark2: 'dk2',
	light2: 'lt2',
	hyperlink: 'hlink',
	followedHyperlink: 'folHlink',
};
interface Case {
	base: string;
	toward: 'white' | 'black';
	byte: number;
	expected: string;
}
function cases(): Case[] {
	const out: Case[] = [];
	for (const theme of corpus.themes) {
		const colors = theme.colors as Record<string, string>;
		for (const [key, list] of Object.entries(theme.color as Record<string, string>)) {
			const [, token, attr] = /^(\w+?)(Tint|Shade)$/.exec(key)!;
			const base = colors[SLOT[token!] ?? token!]!;
			for (const item of list.split(' '))
				out.push({
					base,
					toward: attr === 'Tint' ? 'white' : 'black',
					byte: Number.parseInt(item.slice(0, 2), 16),
					expected: item.slice(2),
				});
		}
		for (const kind of ['shd', 'bdr', 'u', 'tc'] as const) {
			for (const line of ((theme as Record<string, unknown>)[kind] as string[] | undefined) ?? []) {
				const [token, attr, byte, expected] = line.split(' ');
				out.push({
					base: colors[SLOT[token!] ?? token!]!,
					toward: attr === 'Tint' ? 'white' : 'black',
					byte: Number.parseInt(byte!, 16),
					expected: expected!,
				});
			}
		}
	}
	return out;
}

describe("Word's theme tint and shade", () => {
	const all = cases();

	it('reproduces every colour Word cached in the corpus', () => {
		expect(all.length).toBeGreaterThan(8000);
		const misses = all.filter(
			(entry) =>
				applyWordThemeTransform(entry.base, entry.toward, entry.byte) !== `#${entry.expected}`,
		);
		expect(misses.slice(0, 5)).toEqual([]);
	});

	it('covers paragraph shading, borders, underlines and table cells with the same rule', () => {
		expect(corpus.themes.some((theme) => 'shd' in theme && 'bdr' in theme && 'u' in theme)).toBe(
			true,
		);
		expect(corpus.themes.some((theme) => 'tc' in theme)).toBe(true);
	});

	it('keeps chromatic near-white tints that floating-point HSL rounds away', () => {
		// Light 2 of the Office theme: HSL gives FFFFFF / FDFDFD here, Word keeps the red cast.
		expect(applyWordThemeTransform('E7E6E6', 'white', 1)).toBe('#FFFEFE');
		expect(applyWordThemeTransform('E7E6E6', 'white', 9)).toBe('#FEFDFD');
		expect(applyWordThemeTransform('44546A', 'black', 11)).toBe('#030304');
	});

	it('leaves the colour unchanged at byte FF and reaches white or black at 00', () => {
		expect(applyWordThemeTransform('#4472C4', 'white', 255)).toBe('#4472C4');
		expect(applyWordThemeTransform('#4472C4', 'white', 0)).toBe('#FFFFFF');
		expect(applyWordThemeTransform('#4472C4', 'black', 0)).toBe('#000000');
		expect(applyWordThemeTransform('auto', 'black', 10)).toBe('auto');
	});
});
