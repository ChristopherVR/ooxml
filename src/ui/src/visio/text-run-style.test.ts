import { expect, it } from 'vitest';
import { visioDisplayText, type VisioText, type VisioTextRun } from 'ooxml-core/visio';
import { mixedFontRise } from './paragraph-layout';
import { renderText } from './render-text';

const run = (text: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text,
	fontFamily: 'Arial',
	fontSize: 0.15,
	color: '#000000',
	bold: false,
	italic: false,
	underline: false,
	...extra,
});
const text = (runs: VisioTextRun[]): VisioText => ({
	plainText: runs.map((item) => item.text).join(''),
	runs,
	fontFamily: 'Arial',
	fontSize: 0.15,
	color: '#000000',
	horizontalAlign: 'left',
	verticalAlign: 'top',
	transform: [1, 0, 0, 1, 0, 0],
	width: 4,
	height: 1,
	margins: { left: 0, right: 0, top: 0, bottom: 0 },
});

it('draws case, letter spacing and super/subscript runs and restores the baseline', () => {
	const group = renderText(
		text([
			run('E=mc'),
			run('2', { position: 'superscript' }),
			run(' word', { textCase: 'all-caps', letterSpacing: 0.02 }),
			run('x', { textCase: 'small-caps' }),
		]),
		new Set(),
	);
	const spans = [...group.querySelectorAll('tspan tspan')];
	expect(spans.map((span) => span.textContent)).toEqual(['E=mc', '2', ' WORD', 'X']);
	expect(Number(spans[1]!.getAttribute('font-size'))).toBeCloseTo(0.0975);
	expect(Number(spans[1]!.getAttribute('dy'))).toBeCloseTo(-0.0716, 3);
	expect(Number(spans[2]!.getAttribute('dy'))).toBeCloseTo(0.0716, 3);
	expect(spans[2]!.getAttribute('letter-spacing')).toBe('0.02');
	// Visio 16 draws small caps as capitals at 0.8 of the size, not as the font's small-cap glyphs.
	expect(Number(spans[3]!.getAttribute('font-size'))).toBeCloseTo(0.12);
	expect(spans[3]!.hasAttribute('font-variant')).toBe(false);
});

it('fills the text background with one rectangle behind all lines', () => {
	const value = { ...text([run('one\nlonger line')]), backgroundColor: '#ff0000' };
	const group = renderText({ ...value, verticalAlign: 'middle' }, new Set());
	const [rectangle, ...others] = group.querySelectorAll('rect');
	expect(others).toEqual([]);
	// Two lines of 1.2 times 0.15, centred in the box, as wide as the longer one.
	expect(Number(rectangle!.getAttribute('height'))).toBeCloseTo(0.36);
	expect(Number(rectangle!.getAttribute('y'))).toBeCloseTo(0.32);
	expect(Number(rectangle!.getAttribute('width'))).toBeCloseTo(11 * 0.15 * 0.55);
});

it('draws initial capitals without touching the letters after an apostrophe', () => {
	expect(visioDisplayText("it's a test", { textCase: 'initial-caps' })).toBe("It's A Test");
});

it('keeps the space where a line wraps in the text, but out of its alignment', () => {
	for (const horizontalAlign of ['left', 'center', 'right'] as const) {
		const value = { ...text([run('Typed on canvas')]), width: 0.8, horizontalAlign };
		const lines = [...renderText(value, new Set()).querySelectorAll('text > tspan')];
		expect(lines.map((line) => line.textContent).join('')).toBe('Typed on canvas');
		if (horizontalAlign === 'left') continue;
		expect(lines.map((line) => line.textContent)).toEqual(['Typed on', ' ', 'canvas']);
		// It starts where the letters end.
		const end = 0.8 / (horizontalAlign === 'center' ? 2 : 1);
		const half = horizontalAlign === 'center' ? (8 * 0.15 * 0.55) / 2 : 0;
		expect(Number(lines[1]!.getAttribute('x'))).toBeCloseTo(end + half);
		expect(lines[1]!.getAttribute('y')).toBe(lines[0]!.getAttribute('y'));
	}
});

it('sizes and moves superscript and subscript by the numbers of their font', () => {
	const calibri = { fontFamily: 'Calibri', positionSize: 0.667 };
	const group = renderText(
		text([
			run('a', { position: 'superscript', positionShift: 0.3, ...calibri }),
			run('b', { position: 'subscript', positionShift: -0.14, ...calibri }),
		]),
		new Set(),
	);
	const [up, down] = group.querySelectorAll('tspan tspan');
	expect(Number(up!.getAttribute('font-size'))).toBeCloseTo(0.1);
	expect(Number(up!.getAttribute('dy'))).toBeCloseTo(-0.045);
	expect(Number(down!.getAttribute('dy'))).toBeCloseTo(0.045 + 0.021);
});

it('puts the lines of mixed fonts and the background behind them where the fonts reach', () => {
	const mixed = text([
		run('one ', { ascent: 0.776 }),
		run('two', { fontFamily: 'Calibri', ascent: 0.75 }),
	]);
	const group = renderText({ ...mixed, backgroundColor: '#ff0000' }, new Set());
	const height = 1.2 * 0.15 * (0.776 + 0.25);
	expect(Number(group.querySelector('rect')!.getAttribute('height'))).toBeCloseTo(height, 6);
	const [line] = group.querySelectorAll('text > tspan');
	expect(Number(line!.getAttribute('y'))).toBeCloseTo(height * 0.75, 6);
	expect(mixedFontRise(mixed)).toBeCloseTo(1.026, 6);
	expect(mixedFontRise(text([run('one'), run('two', { bold: true })]))).toBe(1);
});
