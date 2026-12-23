import { expect, it } from 'vitest';
import type { VisioShape, VisioTextRun } from '../model';
import { visioTextFormattingState } from './formatting';
import { visioCaretShape, visioFormattedSpansShape } from './text-range-format';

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
