import { describe, expect, it } from 'vitest';
import { arabicForms } from '../arabic-joining';
import { arabicGlyphs } from './arabic-glyphs';
import type { TrueTypeFont } from './parse';

const be16 = (...values: number[]) => values.flatMap((value) => [(value >> 8) & 255, value & 255]);
const tag = (name: string) => [...name].map((char) => char.charCodeAt(0));

/** A GSUB table with one script, whose `features` each have one lookup: [tag, type, subtable]. */
function gsub(script: string, features: readonly [string, 1 | 4, number[]][]): Uint8Array {
	const count = features.length;
	const scripts = [
		...be16(1),
		...tag(script),
		...be16(8),
		...be16(4, 0),
		...be16(0, 0xffff, count, ...features.keys()),
	];
	const featureList = [
		...be16(count),
		...features.flatMap(([name], index) => [...tag(name), ...be16(2 + count * 6 + index * 6)]),
		...features.flatMap((_, index) => be16(0, 1, index)),
	];
	const lookups: number[] = [];
	const offsets: number[] = [];
	for (const [, type, subtable] of features) {
		offsets.push(2 + count * 2 + lookups.length);
		lookups.push(...be16(type, 0, 1, 8), ...subtable);
	}
	const lookupList = [...be16(count, ...offsets), ...lookups];
	return Uint8Array.from([
		...be16(1, 0, 10, 10 + scripts.length, 10 + scripts.length + featureList.length),
		...scripts,
		...featureList,
		...lookupList,
	]);
}

/** Replace `from` with `to`: single substitution, format 2. */
const single = (from: number, to: number) => be16(2, 8, 1, to, 1, 1, from);
/** `first` followed by `second` becomes `ligature`. */
const ligature = (first: number, second: number, glyph: number) =>
	be16(1, 18, 1, 8, 1, 4, glyph, 2, second, 1, 1, first);

const font = (map: Record<number, number>, table?: Uint8Array) =>
	({
		data: table ?? new Uint8Array(),
		tables: new Map(table ? [['GSUB', { offset: 0, length: table.length }]] : []),
		glyphCount: 100,
		glyphFor: (code: number) => map[code] ?? 0,
	}) as unknown as TrueTypeFont;

const shape = (text: string, face: TrueTypeFont) => {
	const chars = [...text];
	return arabicGlyphs(face, chars, arabicForms(chars));
};

const BEH = 0x628;
const LAM = 0x644;
const ALEF = 0x627;

describe('arabicGlyphs', () => {
	it('takes the joined forms from the features of the Arabic script', () => {
		const table = gsub('arab', [
			['init', 1, single(1, 11)],
			['medi', 1, single(1, 12)],
			['fina', 1, single(1, 13)],
		]);
		expect(shape('ببب ب', font({ [BEH]: 1, 32: 3 }, table))).toEqual([
			{ glyph: 11, text: 'ب' },
			{ glyph: 12, text: 'ب' },
			{ glyph: 13, text: 'ب' },
			{ glyph: 3, text: ' ' },
			{ glyph: 1, text: 'ب' },
		]);
	});

	it('falls back on the presentation forms in the character map', () => {
		const face = font({ [BEH]: 1, 0xfe91: 21, 0xfe90: 23 });
		expect(shape('بب', face).map(({ glyph }) => glyph)).toEqual([21, 23]);
		// A font with neither keeps the letters apart rather than dropping them.
		expect(shape('بب', font({ [BEH]: 1 })).map(({ glyph }) => glyph)).toEqual([1, 1]);
	});

	it('joins lam and alef into one glyph that stands for both', () => {
		const table = gsub('arab', [
			['init', 1, single(1, 11)],
			['fina', 1, single(2, 12)],
			['rlig', 4, ligature(11, 12, 30)],
		]);
		expect(shape('لا', font({ [LAM]: 1, [ALEF]: 2 }, table))).toEqual([{ glyph: 30, text: 'لا' }]);
		const mapped = font({ [LAM]: 1, [ALEF]: 2, [BEH]: 3, 0xfefb: 40, 0xfefc: 41 });
		expect(shape('لا', mapped)).toEqual([{ glyph: 40, text: 'لا' }]);
		expect(shape('بلا', mapped).map(({ glyph }) => glyph)).toEqual([3, 41]);
	});
});
