import { describe, expect, it } from 'vitest';
import type { TextSegment } from '../core/types/text';
import { drawPlacedLine } from './svg-placed-line';
import { displayOrder, markLineDirections } from './svg-line-direction';

const ALEF = '\u05d0';
const BEH = '\u0628';
const run = (text: string, style: TextSegment['style'] = {}): TextSegment => ({ text, style });
const marked = (texts: readonly string[], rtl: boolean) => {
	const lines = texts.map((text) => [run(text)]);
	markLineDirections(lines, rtl);
	return lines;
};
const textOf = (line: readonly TextSegment[]) => line.map(({ text }) => text).join('');

describe('the direction marks of broken lines', () => {
	it('stands in for the word after a line break', () => {
		// "hello, world": the comma belongs to the Latin words on both of its sides.
		expect(marked(['hello,', 'world'], true).map(textOf)).toEqual(['hello,\u200e', 'world']);
		expect(marked([`(${ALEF}`, `${BEH})`], false)[0]!.at(-1)!.style.fontSize ?? 0).toBe(0);
	});

	it('keeps to the line at a break after a sign in a right-to-left language', () => {
		// As PowerPoint 16 draws it; a line that was full goes by the paragraph in every language.
		const ends = (language: string | undefined, isLineBreak: true | undefined) => {
			const style = language ? { language } : {};
			const lines = [[run('hello,', style)], [run('world', style)]];
			const between = { ...run(isLineBreak ? '\n' : ' ', style), isLineBreak };
			markLineDirections(lines, true, [lines[0]![0]!, between, lines[1]![0]!]);
			return lines.map(textOf);
		};
		for (const language of ['he-IL', 'ar-SA', 'fa-IR'])
			expect(ends(language, true), language).toEqual(['hello,', 'world']);
		for (const language of ['en-US', undefined])
			expect(ends(language, true), language).toEqual(['hello,\u200e', 'world']);
		expect(ends('he-IL', undefined)).toEqual(['hello,\u200e', 'world']);
	});

	it('asks the run of the sign for its language', () => {
		const broken = (first: string, last: string) => {
			const line = [run('abc', { language: first }), run(',', { language: last })];
			const source = [...line, { ...run('\n'), isLineBreak: true as const }, run('def')];
			markLineDirections([line, [run('def')]], true, source);
			return textOf(line);
		};
		expect(broken('en-US', 'he-IL')).toBe('abc,');
		expect(broken('he-IL', 'en-US')).toBe('abc,\u200e');
	});

	it('gives a number the letters before it', () => {
		// After an Arabic letter a number and its signs are Arabic, on the next line too.
		expect(textOf(marked([BEH, '1+2'], false)[1]!)).toBe('\u061c1+2');
	});

	it('leaves text alone that reads the same without them', () => {
		for (const [texts, rtl] of [
			[['one,', 'two'], false],
			[[`${ALEF} one`, 'two'], false],
			[[`${ALEF}, ${ALEF}`, ALEF], true],
			[['one,'], true],
		] as const)
			expect(marked(texts, rtl).map((line) => line.length)).toEqual(texts.map(() => 1));
	});

	it('uses runs without a size, so they take no room', () => {
		const [line] = marked(['hello,', 'world'], true);
		expect(line![1]!.style.fontSize).toBe(0);
	});
});

describe('the runs of a line in the order they are shown', () => {
	it('cuts a run where the direction changes', () => {
		const order = displayOrder([run(`${ALEF} ab `, { bold: true }), run('12')], true);
		expect(order.map(({ run, rtl }) => [run.text, rtl])).toEqual([
			['ab ', false],
			['12', false],
			[`${ALEF} `, true],
		]);
		expect(order[0]!.run.style.bold).toBe(true);
	});

	it('returns left-to-right runs themselves', () => {
		const runs = [run('a'), run('(12)')];
		expect(displayOrder(runs, false).map(({ run }) => run)).toEqual(runs);
		expect(displayOrder(runs, false)[0]!.run).toBe(runs[0]!);
	});

	it('puts a highlight behind the words it belongs to', () => {
		const runs = [run(ALEF), run('ab', { highlightColor: '#ffff00' })];
		const line = {
			runs,
			x: 100,
			anchor: 'end',
			baseline: 20,
			rtl: true,
			fontSize: 10,
			color: '#000000',
		};
		const width = ({ text }: TextSegment) => text.length * 10;
		const svg = drawPlacedLine(line, width, () => '', displayOrder);
		// The first run is at the right (90 to 100), the second to the left of it.
		expect(svg).toContain('x="70"');
		expect(svg).toContain('width="20"');
	});
});
