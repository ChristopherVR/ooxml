import { describe, expect, it } from 'vitest';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { placedLetters } from './pdf-svg-text-places';
import {
	childElements,
	convertSvgPage,
	drawSvgTextLayer,
	parseSvgMarkup,
	PdfFontSet,
	PdfVectorPage,
} from './index';

const draw = async (text: string, fonts?: PdfFontSet) => {
	const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 100">${text}</svg>`;
	const { page } = convertSvgPage((await parseSvgMarkup(svg))!, 400, 100, new Map(), fonts);
	return page!.content.match(/BT .*? ET/gu) ?? [];
};
/** Each shown text with the place it starts at, whether a matrix or a move put it there. */
const shown = async (text: string) =>
	(await draw(text)).flatMap((object) => {
		const [, x, y] = /-1 ([\d.-]+) ([\d.-]+) Tm/u.exec(object)!;
		let at = Number(x);
		return [...object.matchAll(/(?:([\d.-]+) 0 Td )?\(((?:\\.|[^\\)])*)\) Tj/gu)].map(
			([, step, letters]) => [letters, (at += Number(step ?? 0)), Number(y)],
		);
	});

describe('a text with a list of places', () => {
	it('puts every letter at its own place, in one piece of text', async () => {
		const text = '<text x="10 70 130 190" y="20" font-family="Arial" font-size="40">KC11</text>';
		expect(await draw(text)).toHaveLength(1);
		expect(await shown(text)).toEqual([
			['K', 10, 20],
			['C', 70, 20],
			['1', 130, 20],
			['1', 190, 20],
		]);
	});

	it('moves back for letters that overlap, and stays for those on one place', async () => {
		expect(
			await shown('<text x="50, 20 20" y="20" font-family="Arial" font-size="10">abc</text>'),
		).toEqual([
			['a', 50, 20],
			['b', 20, 20],
			['c', 20, 20],
		]);
	});

	it('lets no rounding add up over a long text', async () => {
		const places = Array.from({ length: 900 }, (_, index) => index / 3);
		const letters = await shown(
			`<text x="${places.join(' ')}" y="20" font-family="Arial" font-size="1">${'a'.repeat(900)}</text>`,
		);
		expect(
			Math.max(...letters.map(([, x], index) => Math.abs((x as number) - places[index]!))),
		).toBeLessThan(0.001);
	});

	it('gives each letter its height', async () => {
		expect(
			await shown('<text x="10 20 30" y="20 20 15" font-family="Arial" font-size="10">abc</text>'),
		).toEqual([
			['a', 10, 20],
			['b', 20, 20],
			['c', 30, 15],
		]);
	});

	it('writes letters without a place after the last one that has one', async () => {
		const letters = await shown(
			'<text x="10 50" y="20" font-family="Courier New" font-size="10">abcd</text>',
		);
		expect(letters).toEqual([
			['a', 10, 20],
			['b', 50, 20],
			['cd', 56, 20],
		]);
	});

	it('centres each letter on its place', async () => {
		expect(
			await shown(
				'<text x="10 50" y="20" text-anchor="middle" font-family="Courier New" font-size="10">ab</text>',
			),
		).toEqual([
			['a', 7, 20],
			['b', 47, 20],
		]);
	});

	it('takes a height that a span does not give from its text', async () => {
		expect(
			await shown(
				'<text y="20" font-family="Arial" font-size="10"><tspan x="10 50">ab</tspan></text>',
			),
		).toEqual([
			['a', 10, 20],
			['b', 50, 20],
		]);
	});

	it('leaves a text with one place as it was', async () => {
		expect(
			await draw('<text x="10" y="20" font-family="Arial" font-size="10">ab c</text>'),
		).toEqual(['BT /F0 10 Tf 1 0 0 -1 10 20 Tm 0 Tc 0 Tw (ab c) Tj ET']);
	});

	it('places the letters of an embedded font, and splits the text where the font changes', async () => {
		const fonts = () =>
			new PdfFontSet([
				{
					family: 'Test',
					data: syntheticTrueType([
						[0x61, 1],
						[0x62, 2],
					]),
				},
				{ family: 'Other', data: syntheticTrueType([[0x416, 1]]) },
			]);
		const text = (letters: string) =>
			`<text x="10 30 60" y="20" font-family="Test" font-size="10">${letters}</text>`;
		const [one, ...rest] = await draw(text('aba'), fonts());
		expect(rest).toEqual([]);
		expect(one).toMatch(
			/ 10 20 Tm 0 Tc <[\dA-F]{4}> Tj 20 0 Td <[\dA-F]{4}> Tj 30 0 Td <[\dA-F]{4}> Tj ET$/iu,
		);
		const split = await draw(text('a\u0416b'), fonts());
		expect(split.map((object) => /-1 ([\d.]+ [\d.]+) Tm/u.exec(object)![1])).toEqual([
			'10 20',
			'30 20',
			'60 20',
		]);
	});

	it('counts two entries for a letter of two code units', async () => {
		const svg = await parseSvgMarkup(
			'<svg xmlns="http://www.w3.org/2000/svg"><text x="10 30 30 60" y="20">a\u{1d400}a</text></svg>',
		);
		expect(placedLetters(childElements(svg!)[0]!, () => true)).toEqual([
			{ text: 'a\u{1d400}a', x: 10, y: 20, places: [0, 20, 50] },
		]);
	});

	it('spans the letters with one invisible text over a picture', async () => {
		const scale = async (places: string) => {
			const svg = await parseSvgMarkup(
				`<svg xmlns="http://www.w3.org/2000/svg"><text x="${places}" y="20" font-family="Courier New" font-size="20">abc</text></svg>`,
			);
			const page = new PdfVectorPage(400, 100);
			await drawSvgTextLayer(page, svg!, new PdfFontSet([]));
			const objects = page.content.match(/BT .*? ET/gu)!;
			expect(objects).toHaveLength(1);
			return Number(/ ([\d.]+) Tz/u.exec(objects[0]!)?.[1] ?? 100);
		};
		// Two steps of 24 before the last letter, where the letters themselves take two of 12.
		expect((await scale('10 34 58')) / (await scale('10'))).toBeGreaterThan(1.4);
	});
});
