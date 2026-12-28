import { afterEach, expect, it, vi } from 'vitest';
import { gsub, single } from '../../text/truetype/test-support/gsub-table';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import {
	childElements,
	drawSvgText,
	parseSvgMarkup,
	PdfFontSet,
	PdfVectorPage,
	prepareSvgText,
} from './index';

afterEach(() => {
	vi.restoreAllMocks();
});

/** A dash and an ideograph (glyph 1 and 2); in vertical text the dash is glyph 3. */
const vertical = (script: string) =>
	syntheticTrueType(
		[
			[0x30fc, 1],
			[0x65e5, 2],
		],
		1,
		0,
		[{ name: 'GSUB', bytes: [...gsub(script, [['vert', 1, single(1, 3)]])] }],
	);

/** The glyphs of each piece of text drawn. */
async function draw(body: string, data: Uint8Array): Promise<[string, number[]][]> {
	const shown: [string, number[]][] = [];
	vi.spyOn(PdfVectorPage.prototype, 'embeddedText').mockImplementation(
		(_font, _size, _x, _y, text, spacing) => {
			shown.push([text, spacing?.glyphs?.map(({ glyph }) => glyph) ?? []]);
		},
	);
	const svg = (await parseSvgMarkup(`<svg xmlns="http://www.w3.org/2000/svg">${body}</svg>`))!;
	const fonts = new PdfFontSet([{ family: 'Test', data }]);
	await prepareSvgText(svg, fonts);
	const page = new PdfVectorPage(100, 100);
	for (const text of childElements(svg)) drawSvgText(page, text, 1, fonts);
	return shown;
}

const text = (attributes: string) =>
	`<text font-size="10" font-family="Test" ${attributes}><tspan x="0" y="9"><tspan>\u30fc</tspan></tspan><tspan x="0" y="19"><tspan>\u65e5</tspan></tspan></text>`;

it.each(['hani', 'kana', 'hang', 'latn'])(
	'takes the forms a font has for vertical text, listed for %s only',
	async (script) => {
		const shown = await draw(text('data-pdf-vertical="true"'), vertical(script));
		expect(shown).toEqual([
			['\u30fc', [3]],
			['\u65e5', []],
		]);
	},
);

it('leaves other text, and fonts without such forms, as they are', async () => {
	const plain = [
		['\u30fc', []],
		['\u65e5', []],
	];
	expect(await draw(text(''), vertical('hani'))).toEqual(plain);
	const without = syntheticTrueType([
		[0x30fc, 1],
		[0x65e5, 2],
	]);
	expect(await draw(text('data-pdf-vertical="true"'), without)).toEqual(plain);
});
