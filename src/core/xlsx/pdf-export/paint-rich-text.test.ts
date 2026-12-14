import { expect, it } from 'vitest';
import { staticPdfFonts, staticPdfText } from '../../pdf/write';
import type { FontView } from '../layout/types';
import { layoutRichLines } from './paint-rich-text';
import { stackedRichRuns } from './rich-text-orientation';

const fonts = staticPdfFonts({});
const font = (patch: Partial<FontView> = {}): FontView => ({
	family: 'Arial',
	sizePx: 16,
	bold: false,
	italic: false,
	strike: false,
	color: '#000000',
	...patch,
});
const width = (text: string, patch: Partial<FontView> = {}) =>
	staticPdfText(text, { family: 'Arial', size: 16, bold: !!patch.bold }, fonts).width;
const texts = (lines: ReturnType<typeof layoutRichLines>) =>
	lines.map((line) => line.pieces.map((piece) => piece.text));

it('keeps every run of an unwrapped cell on one line with its own font', () => {
	const bold = font({ bold: true });
	const lines = layoutRichLines(
		[
			{ text: 'Bold ', font: bold },
			{ text: 'plain', font: font() },
		],
		10,
		false,
		fonts,
	);
	expect(texts(lines)).toEqual([['Bold ', 'plain']]);
	expect(lines[0]!.pieces[0]!.font).toBe(bold);
	expect(lines[0]!.width).toBeCloseTo(width('Bold ', { bold: true }) + width('plain'));
});

it('wraps at spaces across runs and keeps a word split between runs together', () => {
	const runs = [
		{ text: 'alpha be', font: font() },
		{ text: 'ta gamma', font: font({ bold: true }) },
	];
	const available = width('alpha beta') + 1;
	const lines = layoutRichLines(runs, available, true, fonts);
	expect(texts(lines)).toEqual([['alpha be', 'ta'], ['gamma']]);
	// Trailing spaces of a wrapped line take no room.
	expect(lines[0]!.width).toBeLessThanOrEqual(available);
});

it('starts a new line at each paragraph break, wrapped or not', () => {
	const runs = [
		{ text: 'First line\n', font: font() },
		{ text: 'second', font: font({ bold: true }) },
		{ text: ' line', font: font() },
	];
	expect(texts(layoutRichLines(runs, 1000, true, fonts))).toEqual([
		['First line'],
		['second', ' line'],
	]);
	expect(texts(layoutRichLines(runs, 1000, false, fonts))).toEqual([
		['First line'],
		['second', ' line'],
	]);
});

it('stacks whole graphemes and treats a CRLF across runs as a single break', () => {
	const runs = [
		{ text: 'Ae', font: font() },
		{ text: '\u0301\r', font: font({ italic: true }) },
		{ text: '\nBC', font: font({ bold: true }) },
	];
	const stacked = stackedRichRuns('Ae\u0301\r\nBC', runs);
	expect(texts(layoutRichLines(stacked, 1000, false, fonts))).toEqual([
		['A'],
		['e', '\u0301'],
		['B'],
		['C'],
	]);
});

it('breaks a word wider than the cell between characters', () => {
	const lines = layoutRichLines(
		[{ text: 'abcdefgh', font: font() }],
		width('abc') + 0.5,
		true,
		fonts,
	);
	expect(lines.map((line) => line.pieces.map((piece) => piece.text).join(''))).toEqual([
		'abc',
		'def',
		'gh',
	]);
});

it('prints script runs at two thirds of their size, raised or lowered as Excel does', () => {
	const lines = layoutRichLines(
		[
			{ text: 'mc', font: font() },
			{ text: '2', font: font({ vertAlign: 'super' }) },
			{ text: 'H', font: font() },
			{ text: '2', font: font({ vertAlign: 'sub' }) },
		],
		1000,
		false,
		fonts,
	);
	const [, superscript, , subscript] = lines[0]!.pieces;
	expect(superscript!.size).toBeCloseTo((16 * 2) / 3);
	expect(superscript!.shift).toBeCloseTo(-8);
	expect(subscript!.size).toBeCloseTo((16 * 2) / 3);
	expect(subscript!.shift).toBeCloseTo(3.2);
	// The line keeps the unscripted size for its height.
	expect(lines[0]!.size).toBe(16);
});

it('scales every run for shrink to fit', () => {
	const runs = [{ text: 'Shrink', font: font({ sizePx: 20 }) }];
	const [line] = layoutRichLines(runs, 1000, false, fonts, 0.5);
	expect(line!.pieces[0]!.size).toBe(10);
	expect(line!.size).toBe(10);
});

it('wraps a cell of the maximum length in linear work', () => {
	const text = 'word '.repeat(6553);
	const lines = layoutRichLines([{ text, font: font() }], 4000, true, fonts);
	expect(lines.length).toBeGreaterThan(1);
	expect(lines.every((line) => line.width <= 4000)).toBe(true);
});
