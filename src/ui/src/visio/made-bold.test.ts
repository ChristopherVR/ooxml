import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseVsdx, type VisioText, type VisioTextRun } from 'ooxml-core/visio';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { measureBrowserText } from './text-layout';
import { renderText } from './render-text';

// Chrome on Windows makes the bold of MS PGothic, which has none, and moves its letters 0.02 em
// apart. Of the other fonts here only that one is played. The real bold of Arial widens each letter by its own amount. Visio 16 adds 1/256 em only.
vi.mock('../fonts/reference-measure', () => ({
	createReferenceTextMeasurer: () => ({
		referencePx: 100,
		widthPerPx(text: string, font: (px: number) => string) {
			const bold = font(1).includes('bold');
			const extra = font(1).includes('MS PGothic') ? { i: 0.02 } : { i: 0.056, W: 0 };
			return Array.from(text).reduce(
				(sum, letter) =>
					sum + 0.5 + (bold ? ((extra as Record<string, number>)[letter] ?? extra.i) : 0),
				0,
			);
		},
	}),
}));

beforeEach(() => {
	vi.stubGlobal('CanvasRenderingContext2D', class {});
	vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({} as never);
});
afterEach(() => {
	vi.unstubAllGlobals();
	vi.restoreAllMocks();
});

const run = (fontFamily: string, extra: Partial<VisioTextRun> = {}): VisioTextRun => ({
	text: 'aaaa',
	fontFamily,
	fontSize: 1,
	color: '#000000',
	bold: true,
	italic: false,
	underline: false,
	...extra,
});
const spacing = (value: VisioTextRun) => {
	const text = {
		plainText: value.text,
		runs: [value],
		fontFamily: value.fontFamily,
		fontSize: value.fontSize,
		color: value.color,
		horizontalAlign: 'left',
		verticalAlign: 'top',
		transform: [1, 0, 0, 1, 0, 0],
		width: 60,
		height: 10,
		margins: { left: 0, right: 0, top: 0, bottom: 0 },
	} as VisioText;
	return renderText(text, new Set()).querySelector('tspan tspan')!.getAttribute('letter-spacing');
};

it('measures a bold that the browser makes as wide as the regular font, as Visio does', () => {
	expect(measureBrowserText('aaaa', run('MS PGothic'))).toBeCloseTo(2, 9);
	expect(measureBrowserText('aaaa', run('MS PGothic', { bold: false }))).toBeCloseTo(2, 9);
	expect(measureBrowserText('aaaa', run('MS PGothic', { letterSpacing: 0.1 }))).toBeCloseTo(2.4, 9);
	expect(measureBrowserText('aaaa', run('Arial'))).toBeCloseTo(4 * 0.556, 9);
});
it('paints it without the room that the browser adds between the letters', () => {
	expect(Number(spacing(run('MS PGothic')))).toBeCloseTo(-0.02, 9);
	expect(Number(spacing(run('MS PGothic', { fontSize: 2, letterSpacing: 0.1 })))).toBeCloseTo(
		0.06,
		9,
	);
	expect(spacing(run('MS PGothic', { bold: false }))).toBeNull();
	expect(spacing(run('Arial'))).toBeNull();
});
it('does so for a drawing made with Visio', async () => {
	const file = resolve(process.cwd(), '../core/visio/__fixtures__/fonts-without-bold-native.vsdx');
	const { pages } = await parseVsdx(new Uint8Array(readFileSync(file)));
	const runs = pages[0]!.shapes.flatMap(({ text }) => text.runs).filter(({ bold }) => bold);
	expect(runs.map((item) => [item.fontFamily, spacing(item) !== null])).toEqual([
		['MS PGothic', true],
		['MS Gothic', false],
		['SimSun', false],
		['Lucida Console', false],
		['Arial', false],
	]);
});
