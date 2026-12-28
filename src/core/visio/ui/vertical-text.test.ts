import { expect, it } from 'vitest';
import type { VisioShape, VisioText, VisioTextRun } from '../model';
import { visioTextRoom } from './shape-box';
import {
	verticalPieces,
	visioVerticalFrame,
	visioVerticalLetters,
	visioVerticalMeasure,
} from './vertical-text';

const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 1,
	color: '#000000',
	bold: false,
	italic: false,
	underline: false,
	...extra,
});
const ASIAN = [0.1, 0.05, 0.1, 0.05, 0.4, 0.36, 0.3, 0.5, 0.859, 1] as const;
const stands = (text: string, extra?: Partial<VisioTextRun>) =>
	verticalPieces(run(text, extra)).map((piece) => [piece.text, !!piece.upright]);

it('stands East Asian characters upright and turns the others', () => {
	expect(stands('ab \u65e5\u672c\u3042\uff21 c')).toEqual([
		['ab ', false],
		['\u65e5\u672c\u3042\uff21', true],
		[' c', false],
	]);
	// Half-width forms are turned; a voicing mark stays with its letter.
	expect(stands('\uff71\u304b\u3099')).toEqual([
		['\uff71', false],
		['\u304b\u3099', true],
	]);
	// So does any other mark, on an upright letter or a turned one.
	expect(stands('e\u0301\u65e5\u0301b')).toEqual([
		['e\u0301', false],
		['\u65e5\u0301', true],
		['b', false],
	]);
	expect(stands('\u65e5e\u3099')).toEqual([
		['\u65e5', true],
		['e\u3099', false],
	]);
	// Hangul has cells of its own.
	const [hangul, han] = verticalPieces(run('\ud55c\u65e5'));
	expect(hangul!.upright!.cell).toBeGreaterThan(han!.upright!.cell);
});

it('stands symbols upright only in a font for Asian text', () => {
	const symbols = '\u25cb\u2605\u2460';
	expect(stands(`${symbols}\u00a7`)).toEqual([[`${symbols}\u00a7`, false]]);
	expect(stands(`${symbols}\u00a7`, { letterLines: ASIAN })).toEqual([
		[symbols, true],
		['\u00a7', false],
	]);
	// Arrows are turned, but in the form such a font has for vertical text.
	const forms = (extra?: Partial<VisioTextRun>) =>
		verticalPieces(run('a\u2192b', extra)).map((piece) => [piece.text, !!piece.forms]);
	expect(forms()).toEqual([['a\u2192b', false]]);
	expect(forms({ letterLines: ASIAN })).toEqual([['a\u2192b', true]]);
	expect(stands('\u203b\u2025')).toEqual([['\u203b\u2025', true]]);
});

const half = (text: string, { fontSize, letterSpacing = 0 }: VisioTextRun) =>
	text.length * (fontSize / 2 + letterSpacing);

it('counts a cell for each upright character, and steps through them', () => {
	const measure = visioVerticalMeasure(half);
	expect(measure('ab', run(''))).toBe(1);
	expect(measure('a\u65e5\u672c', run(''))).toBe(2.5);
	expect(measure('\u65e5\u672c', run('', { letterSpacing: 0.25 }))).toBe(2.5);
	expect(measure('\u65e5\u672c', run('', { fontScale: 0.5 }))).toBe(1);
	expect(measure('\u65e5\u672c', run('', { letterSpacing: -3 }))).toBe(0);
	const part = {
		runs: [run('a\u65e5\u672c', { letterLines: ASIAN })],
		x: 2,
		width: 2.5,
		rtl: false,
		scale: 1,
		wordSpacing: 0,
		letterSpacing: 0.5,
	};
	const letters = visioVerticalLetters(part as never, measure);
	expect(letters.map(({ text, x, y, step }) => ({ text, x, y, step }))).toEqual([
		{ text: 'a', x: 2, y: 0.36, step: 1 },
		{ text: '\u65e5\u672c', x: 3, y: 0.5, step: 1.5 },
	]);
});

it('turns the box, its margins included', () => {
	const text = {
		width: 3,
		height: 1,
		margins: { left: 1, right: 2, top: 3, bottom: 4 },
	} as VisioText;
	expect(visioVerticalFrame(text)).toEqual({
		width: 1,
		height: 3,
		margins: { left: 3, right: 4, top: 2, bottom: 1 },
	});
});

it('gives the lines of vertical text room beside each other', () => {
	const text = {
		plainText: 'x'.repeat(40),
		runs: [],
		fontSize: 0.1,
		width: 1,
		height: 1,
		transform: [1, 0, 0, 1, 0, 0],
	} as unknown as VisioText;
	const room = (own: VisioText) => visioTextRoom({ text: own } as VisioShape, [1, 0, 0, 1, 0, 0])!;
	const [left, bottom, right, top] = room(text);
	expect(top - bottom).toBeGreaterThan(right - left);
	expect(room({ ...text, vertical: true })).toEqual([bottom, left, top, right]);
});
