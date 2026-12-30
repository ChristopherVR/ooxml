import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import {
	childElements,
	descendantElements,
	directedText,
	drawSvgText,
	parseSvgMarkup,
	PdfFontSet,
	PdfVectorPage,
	prepareSvgText,
} from './index';
import { drawSvgTextOnPath } from './pdf-svg-letters';

const [ALEF, BET, GIMEL] = ['\u05d0', '\u05d1', '\u05d2'] as const;
const BEH = '\u0628';

/** Letters of 0.6 em (glyph 1) or 0.7 em (glyph 2); a space of 0.3 em (glyph 3). */
const data = syntheticTrueType([
	[0x5d0, 1],
	[0x5d1, 2],
	[0x5d2, 1],
	[0x5bc, 3],
	[0x2e, 3],
	[0x28, 1],
	[0x29, 2],
	[0x31, 1],
	[0x32, 2],
	[0x61, 1],
	[0x62, 2],
	[0x628, 3],
	// Beh at the end and at the start of a word.
	[0xfe90, 1],
	[0xfe91, 2],
]);

interface Shown {
	text: string;
	x: number;
	character: number;
	glyphs: number[];
}

const shown: Shown[] = [];

const parsedPath = (d: string) =>
	({ getAttribute: (name: string) => (name === 'd' ? d : null) }) as unknown as Element;

beforeEach(() => {
	shown.length = 0;
	vi.spyOn(PdfVectorPage.prototype, 'embeddedText').mockImplementation(
		(_font, _size, x, _y, text, spacing) => {
			shown.push({
				text,
				x: Math.round(x * 1000) / 1000,
				character: spacing?.character ?? 0,
				glyphs: spacing?.glyphs?.map(({ glyph }) => glyph) ?? [],
			});
		},
	);
});
afterEach(() => {
	vi.restoreAllMocks();
});

const parse = async (body: string) =>
	(await parseSvgMarkup(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`))!;

/** What each piece of the text of `body` shows, from left to right. */
async function draw(body: string) {
	const svg = await parse(body);
	const fonts = new PdfFontSet([{ family: 'Test', data }]);
	await prepareSvgText(svg, fonts);
	const page = new PdfVectorPage(100, 100);
	for (const text of childElements(svg)) drawSvgText(page, text, 1, fonts);
	return shown;
}

const line = (text: string, attributes = '') =>
	`<text x="50" y="10" font-size="10" font-family="Test" ${attributes}>${text}</text>`;
const all = (pieces: readonly Shown[]) => pieces.map(({ text }) => text).join('');
const RTL = 'direction="rtl"';

describe('right-to-left text of a page SVG', () => {
	it('draws the letters from the right, among words that run from the left', async () => {
		expect(all(await draw(line(`a ${ALEF}${BET} b`)))).toBe(`a ${BET}${ALEF} b`);
		expect(shown[0]!.x).toBe(50);
	});

	it('keeps numbers readable and mirrors brackets', async () => {
		expect(all(await draw(line(`${ALEF} (12) ab`, RTL)))).toBe(`ab (12) ${ALEF}`);
	});

	it('orders a right-to-left line without right-to-left letters', async () => {
		expect(all(await draw(line('ab (12) a.', RTL)))).toBe('.ab (12) a');
	});

	it('leaves a row that says so in the order it is written in', async () => {
		const override = 'direction="ltr" unicode-bidi="bidi-override"';
		expect(all(await draw(line(`a \u0628\u0628${ALEF}.`, override)))).toBe(
			`a \u0628\u0628${ALEF}.`,
		);
	});

	it('starts a right-to-left line at its right end', async () => {
		// Two letters of 6 and 7 units.
		await draw(line(ALEF + BET, RTL));
		await draw(line(ALEF + BET, `${RTL} text-anchor="end"`));
		await draw(line(ALEF + BET, `${RTL} text-anchor="middle"`));
		expect(shown.map(({ x }) => x)).toEqual([37, 50, 43.5]);
	});

	it('takes the direction of a plaintext line from its first letter', async () => {
		const plain = 'unicode-bidi="plaintext"';
		expect(all(await draw(line(`${ALEF} a`, plain)))).toBe(`a ${ALEF}`);
		shown.length = 0;
		expect(all(await draw(line(`a ${ALEF}`, `${plain} ${RTL}`)))).toBe(`a ${ALEF}`);
	});

	it('joins Arabic letters, also across runs', async () => {
		expect(all(await draw(line(BEH + BEH)))).toBe(BEH + BEH);
		// The final form is drawn first: glyph 1; the initial one is glyph 2.
		expect(shown.flatMap(({ glyphs }) => glyphs)).toEqual([1, 2]);
		shown.length = 0;
		await draw(line(`<tspan>${BEH}</tspan><tspan fill="#ff0000">${BEH}</tspan>`));
		expect(shown.map(({ glyphs }) => glyphs)).toEqual([[1], [2]]);
	});

	it('spaces Hebrew letters, and leaves joined letters and points together', async () => {
		await draw(line(ALEF + BET, 'letter-spacing="2"'));
		await draw(line(BEH + BEH, 'letter-spacing="2"'));
		await draw(line(`${BET}\u05bc${ALEF}`, 'letter-spacing="2"'));
		expect(shown.map(({ character }) => character)).toEqual([2, 0, 0]);
	});

	it('puts the runs of a line in order together', async () => {
		const runs = `<tspan>${ALEF} </tspan><tspan font-weight="bold">a </tspan><tspan>${BET}</tspan>`;
		expect(all(await draw(line(runs, RTL)))).toBe(`${BET} a ${ALEF}`);
		expect(shown.map(({ x }) => x)).toEqual(shown.map(({ x }) => x).sort((a, b) => a - b));
	});

	it('keeps each row of a text at its place', async () => {
		const rows = `<tspan x="0" y="10">${ALEF}${BET}</tspan><tspan x="0" y="20">ab</tspan><tspan x="5" y="30">${GIMEL} a</tspan>`;
		expect(all(await draw(line(rows)))).toBe(`${BET}${ALEF}ab${GIMEL} a`);
		expect(shown[0]!.x).toBe(0);
	});

	it('leaves the page as it is without such text', async () => {
		const svg = await parse(line('<tspan>ab</tspan><tspan> 12</tspan>'));
		const before = descendantElements(svg);
		await prepareSvgText(svg);
		expect(descendantElements(svg)).toEqual(before);
	});

	it('reports letters no font has', async () => {
		const svg = await parse(line(ALEF));
		await prepareSvgText(svg);
		const page = new PdfVectorPage(100, 100);
		expect(() => drawSvgText(page, childElements(svg)[0]!, 1)).toThrow('WinAnsi');
	});

	it('orders long and deeply embedded lines in reasonable time', async () => {
		const started = performance.now();
		await draw(line(`${'\u202b\u202a'.repeat(5000)}${ALEF}`, RTL));
		await draw(line(`${ALEF} 12 a (`.repeat(3000), RTL));
		expect(performance.now() - started).toBeLessThan(10_000);
	});

	it('orders a page once, however often it is asked to', async () => {
		const svg = await parse(line(`${ALEF}${BET} ab`));
		await prepareSvgText(svg);
		const before = svg.textContent;
		await prepareSvgText(svg);
		expect(svg.textContent).toBe(before);
	});

	it('orders many lines in a time that grows with their number', async () => {
		const started = performance.now();
		const svg = await parse(line(ALEF).repeat(30_000));
		await prepareSvgText(svg);
		expect(performance.now() - started).toBeLessThan(10_000);
	});

	it('keeps a line on its path, in display order', async () => {
		const svg = await parse(
			`<text font-family="Test" direction="rtl"><textPath href="#bend" startOffset="50%">${ALEF}${BET} (12)</textPath></text>`,
		);
		await prepareSvgText(svg, new PdfFontSet([{ family: 'Test', data }]));
		const [text] = childElements(svg);
		const [path, extra] = childElements(directedText(text!)!);
		expect(extra).toBeUndefined();
		expect(path!.localName).toBe('textPath');
		expect(path!.getAttribute('href')).toBe('#bend');
		expect(path!.textContent).toBe(`(12) ${BET}${ALEF}`);
		const bend = parsedPath('M 10 100 A 90 90 0 0 1 190 100');
		const drawn: string[] = [];
		drawSvgTextOnPath(
			new PdfVectorPage(400, 400),
			text!,
			1,
			new PdfFontSet([{ family: 'Test', data }]),
			undefined,
			(id) => (id === 'bend' ? bend : undefined),
			(run) => drawn.push(run.text),
		);
		expect(drawn.join('')).toBe(`(12) ${BET}${ALEF}`);
	});

	it('joins Arabic letters on a path, each in the form it takes in its word', async () => {
		const svg = await parse(
			`<text font-family="Test" direction="rtl"><textPath href="#bend" startOffset="50%">${BEH}${BEH}</textPath></text>`,
		);
		const fonts = new PdfFontSet([{ family: 'Test', data }]);
		await prepareSvgText(svg, fonts);
		const [text] = childElements(svg);
		const bend = parsedPath('M 10 100 A 90 90 0 0 1 190 100');
		const drawn: { text: string; glyphs: number[]; width: number }[] = [];
		drawSvgTextOnPath(
			new PdfVectorPage(400, 400),
			text!,
			1,
			fonts,
			undefined,
			(id) => (id === 'bend' ? bend : undefined),
			(run) =>
				drawn.push({
					text: run.text,
					glyphs: run.spacing.glyphs?.map(({ glyph }) => glyph) ?? [],
					width: run.width,
				}),
		);
		// From the left: the final beh (glyph 1, 0.6 em), then the initial one (glyph 2, 0.7 em), not
		// two isolated ones (glyph 3).
		expect(drawn.map(({ glyphs }) => glyphs)).toEqual([[1], [2]]);
		expect(drawn.map(({ text }) => text).join('')).toBe(`${BEH}${BEH}`);
		expect(drawn[1]!.width).toBeGreaterThan(drawn[0]!.width);
	});
});
