import { expect, it } from 'vitest';
import type { VisioShape, VisioTextRun } from '../model';
import { visioTextFormattingState } from './formatting';
import { visioCaretShape, visioDraftShape, visioFormattedSpansShape } from './text-range-format';

const run = (text: string, bold = false): VisioTextRun => ({
	text,
	bold,
	italic: false,
	underline: false,
	fontFamily: 'Arial',
	fontSize: 12 / 72,
	color: '#000000',
});
const shape = (...runs: VisioTextRun[]) =>
	({
		text: { ...run(''), plainText: runs.map((item) => item.text).join(''), runs },
	}) as unknown as VisioShape;

it('lays formats over the runs they cut into', () => {
	const { runs } = visioFormattedSpansShape(shape(run('one '), run('two', true)), [
		{ start: 2, end: 5, patch: { italic: true, fontSize: 24, fontColor: '#ff0000' } },
	]).text;
	expect(runs.map((item) => [item.text, item.bold, item.italic, item.fontSize * 72])).toEqual([
		['on', false, false, 12],
		['e ', false, true, 24],
		['t', true, true, 24],
		['wo', true, false, 12],
	]);
	expect(runs[1]!.color).toBe('#ff0000');
});

it('reads the format of the text typed next from the character before the insertion point', () => {
	const mixed = shape(run('one '), run('two', true));
	const bold = (at: number, patch = {}) =>
		visioTextFormattingState([visioCaretShape(mixed, at, patch)]).bold;
	expect([bold(0), bold(4), bold(5), bold(7)]).toEqual([false, false, true, true]);
	expect(bold(7, { bold: false })).toBe(false);
	expect(visioTextFormattingState([visioCaretShape(shape(), 0, { bold: true })]).bold).toBe(true);
});

it('lays many formats over many runs in one pass, each where it belongs', () => {
	const spans = [
		{ start: 1, end: 2, patch: { italic: true } },
		{ start: 2, end: 5, patch: { underline: true } },
		{ start: 6, end: 6, patch: { italic: true } },
		{ start: 6, end: 9, patch: { italic: true } },
	];
	const { runs } = visioFormattedSpansShape(
		shape(run('abc'), run('d', true), run('efg')),
		spans,
	).text;
	expect(runs.map((item) => [item.text, item.bold, item.italic, item.underline])).toEqual([
		['a', false, false, false],
		['b', false, true, false],
		['c', false, false, true],
		['d', true, false, true],
		['e', false, false, true],
		['f', false, false, false],
		['g', false, true, false],
	]);
});

it('gives text typed in a shape without any the formats of the shape', () => {
	const empty = shape();
	Object.assign(empty.text, { horizontalAlign: 'right', bold: true, letterSpacing: 0.1 });
	const draft = visioDraftShape(empty, { type: 'replace-plain-text' }, 'a\nb');
	expect(draft.text.runs).toEqual([{ ...run('a\nb', true), letterSpacing: 0.1 }]);
	expect(
		draft.text.paragraphs!.map((item) => [item.start, item.end, item.horizontalAlign]),
	).toEqual([
		[0, 1, 'right'],
		[2, 3, 'right'],
	]);
	expect(visioDraftShape(empty, { type: 'replace-plain-text' }, '').text.runs).toEqual([]);
});
