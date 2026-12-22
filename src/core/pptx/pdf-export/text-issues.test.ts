import { readFile } from 'node:fs/promises';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { pdfTextWidth } from '../../pdf/write/pdf-fonts';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { PptxHandler } from '../index';
import type { PptxData } from '../core/types';
import { exportPptxPdf, type PptxPdfOptions } from './index';

async function render(
	name: string,
	options: PptxPdfOptions = {},
	prepare?: (data: PptxData) => void,
) {
	const source = await readFile(
		new URL(`./__fixtures__/text-issues/${name}.pptx`, import.meta.url),
	);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(source).buffer);
		prepare?.(data);
		const { bytes, report } = await exportPptxPdf(data, options);
		expect(report.omitted).toEqual([]);
		const pdf = await openPdf(bytes);
		expect(pdf.pageCount).toBe(1);
		return { page: await pdf.page(0), report };
	} finally {
		handler.dispose();
	}
}

function positions(actual: number[], expected: readonly number[], tolerance = 0.12) {
	expect(actual).toHaveLength(expected.length);
	expected.forEach((point, index) => {
		expect(Math.abs((actual[index] ?? NaN) - point)).toBeLessThan(tolerance);
	});
}

it('applies both signs of character spacing to selectable PDF text (#658)', async () => {
	const { page } = await render('character-spacing');
	const lines = page.spans.filter(({ text }) => text.startsWith('Spacing'));
	expect(lines.map(({ text }) => text)).toEqual([
		'Spacing 0 ABCDEFGHIJ',
		'Spacing +300 ABCDEFGHIJ',
		'Spacing -300 ABCDEFGHIJ',
	]);
	const spacing = [0, 3, -3];
	positions(
		lines.map(({ text, width }) => (width - pdfTextWidth(text, 'Helvetica') * 24) / text.length),
		spacing,
		0.05,
	);
});

it('inherits character spacing from the master title style (#693)', async () => {
	const { page } = await render('inherited-spacing');
	// Title from p:titleStyle spc -300, then run spc -300, no spc and a:lstStyle spc -300.
	// PowerPoint 16 draws the first, second and fourth at 190.2 pt and the third at 241.2 pt:
	// -3 pt after each of the 18 characters (the span width here keeps the last one).
	const widths = page.spans
		.filter(({ text }) => text === 'ABCDEFGHIJ spacing')
		.map(({ width }) => width);
	const plain = widths[2] ?? NaN;
	expect(plain).toBeCloseTo(241.2, 0);
	positions(widths, [plain - 54, plain - 54, plain, plain - 54], 0.1);
});

it('resolves the inherited spacing onto the runs the on-screen renderer reads (#693)', async () => {
	const source = await readFile(
		new URL('./__fixtures__/text-issues/inherited-spacing.pptx', import.meta.url),
	);
	const handler = new PptxHandler();
	try {
		const data = await handler.load(new Uint8Array(source).buffer);
		const spacing = (data.slides[0]?.elements ?? []).flatMap((element) =>
			'textSegments' in element && element.text === 'ABCDEFGHIJ spacing'
				? (element.textSegments ?? []).map(({ style }) => style?.characterSpacing)
				: [],
		);
		expect(spacing).toEqual([-300, -300, undefined, -300]);
	} finally {
		handler.dispose();
	}
});

it('uses the tracked run widths for wrapping (#658)', async () => {
	const { page } = await render('character-spacing', {}, (data) => {
		for (const element of data.slides[0]?.elements ?? []) {
			if (
				(element.type === 'text' || element.type === 'shape') &&
				element.text?.startsWith('Spacing')
			) {
				element.width = 400;
				element.textStyle = { ...element.textStyle, textWrap: 'square' };
			}
		}
	});
	expect(page.spans.map(({ text }) => text).slice(0, 4)).toEqual([
		'Spacing 0 ABCDEFGHIJ',
		'Spacing +300',
		'ABCDEFGHIJ',
		'Spacing -300 ABCDEFGHIJ',
	]);
});

it.each(['default-text-size', 'default-text-size-control'])(
	'uses 18pt and the PowerPoint baseline for %s (#667)',
	async (name) => {
		const { page } = await render(name);
		const span = page.spans.find(({ text }) => text === 'Text with no size anywhere');
		expect(span?.fontSize).toBeCloseTo(18, 2);
		expect(span?.y).toBeCloseTo(57.14, 1);
	},
);

it.each(['line-spacing-default-text-style', 'line-spacing-default-text-style-control'])(
	'uses the paragraph pitch with and without presentation defaults in %s (#668)',
	async (name) => {
		const { page } = await render(name);
		const left = page.spans.filter(({ x, y }) => x < 300 && y < 200);
		const right = page.spans.filter(({ x, y }) => x > 300 && y < 200);
		positions(
			left.map(({ y }) => y),
			[49.58, 66.38, 83.18],
		);
		positions(
			right.map(({ y }) => y),
			[53.66, 77.18, 100.7],
		);
	},
);

it('places hanging markers and text at their separate indents (#670)', async () => {
	const { page } = await render('paragraph-indent');
	positions(
		page.spans.filter(({ text }) => text === 'Para 1').map(({ x }) => x),
		[36, 243.05, 423.07, 630.1],
	);
	positions(
		page.spans
			.filter(({ text }) => text === '•' || text === '1.')
			.slice(0, 4)
			.map(({ x }) => x),
		[396.07, 396.07, 396.07, 603.1],
	);
});

it('applies point and percentage paragraph spacing only between paragraphs (#671)', async () => {
	const { page } = await render('paragraph-spacing');
	positions(
		page.spans.filter(({ text }) => /^Para [123]$/u.test(text)).map(({ y }) => y),
		[53.54, 75.14, 96.74, 53.54, 97.1, 140.81, 53.54, 97.1, 140.81, 53.54, 96.74, 139.97],
	);
});

const symbolFonts = [
	{ family: 'Wingdings 3', data: syntheticTrueType([[0xf075, 1]], 0) },
	{ family: 'Wingdings', data: syntheticTrueType([[0xf0d8, 2]], 0) },
];

it.each([
	['symbol-bullet', '\uf075', 'Wingdings 3'],
	['symbol-bullet-wingdings', '\uf0d8', 'Wingdings'],
	['symbol-bullet-control', '•', undefined],
] as const)('paints the native bullet glyph from %s (#674)', async (name, glyph, family) => {
	const { page, report } = await render(name, { fonts: symbolFonts });
	expect(report.embeddedFonts).toEqual(family ? [family] : []);
	positions(
		page.spans.filter(({ text }) => text === glyph).map(({ x }) => x),
		[36, 36],
	);
	positions(
		page.spans.filter(({ text }) => text === 'Line A' || text === 'Line B').map(({ x }) => x),
		[63, 63],
	);
});

it('uses the Unicode look-alike when the supplied native face lacks its glyph (#674)', async () => {
	const { page, report } = await render('symbol-bullet', {
		fonts: [
			{ family: 'Wingdings 3', data: syntheticTrueType([[0xf076, 1]], 0) },
			{ family: 'Symbol fallback', data: syntheticTrueType([[0x25b6, 2]]) },
		],
	});
	expect(report.embeddedFonts).toEqual(['Symbol fallback']);
	expect(page.spans.filter(({ text }) => text === '▶')).toHaveLength(2);
});

it('applies the capitalisation of the master title style', async () => {
	const { page } = await render('inherited-caps');
	const texts = page.spans.map(({ text }) => text);
	// PowerPoint 16: the title in capitals, the run with `cap="none"` as typed.
	expect(texts).toContain('TITLE IN MIXED CASE');
	expect(texts).toContain('BODY TEXT FROM THE LAYOUT LEVEL');
	expect(texts).toContain('Run with caps turned off');
	const title = page.spans.find(({ text }) => text === 'TITLE IN MIXED CASE')!;
	expect(Math.abs(title.width - pdfTextWidth(title.text, 'Helvetica') * 32)).toBeLessThan(0.5);
});

it('keeps the text of flipped shapes unmirrored, as PowerPoint does', async () => {
	const { page } = await render('flipped-text');
	const span = (text: string) => {
		const found = page.spans.find((candidate) => candidate.text === text);
		if (!found) throw new Error(`No span ${text}`);
		return found;
	};
	// PowerPoint 16: left edge of the first glyph, and a half turn after a vertical flip.
	const expected = [
		['Not flipped', 72.02, 0],
		['Flipped horizontally', 300.38, 0],
		['In a flipped group', 528.77, 0],
		['Flipped vertically', 661.54, Math.PI],
		['Flipped both ways', 204.77, Math.PI],
	] as const;
	for (const [text, x, angle] of expected) {
		expect(Math.abs(span(text).x - x)).toBeLessThan(0.5);
		expect(Math.abs(Math.abs(span(text).angle) - angle)).toBeLessThan(1e-6);
	}
	// Turned by 30 degrees clockwise and flipped: still read left to right along the turn.
	expect(span('Turned and flipped').angle).toBeCloseTo(-Math.PI / 6, 6);
});

it('draws no bullet on a paragraph without text, as PowerPoint does', async () => {
	const { page } = await render('empty-bullets');
	const bullets = page.spans.filter(({ text }) => text === '•');
	// PowerPoint 16: "First item", the paragraph holding a space, "Item after a space" and
	// "Last item"; the two empty paragraphs have none.
	expect(bullets).toHaveLength(4);
	const lines = (texts: string[]) =>
		page.spans.filter(({ text }) => texts.includes(text)).map(({ y }) => y);
	const withText = lines(['First item', 'Item after a space', 'Last item']);
	expect(withText.every((y) => bullets.some((bullet) => Math.abs(bullet.y - y) < 0.01))).toBe(true);
	expect(page.spans.filter(({ text }) => /^\d\.$/.test(text)).map(({ text }) => text)).toEqual([
		'1.',
		'2.',
		'3.',
	]);
});

it('grows a table row by one line for a font of its own, not for one that stands in', async () => {
	const below = async (fontFamily: string) => {
		const row = (text: string) => ({
			height: 40,
			cells: [{ text, style: { fontFamily, fontSize: 18 } }],
		});
		const table = {
			id: 'table',
			type: 'table',
			x: 0,
			y: 0,
			width: 80,
			height: 80,
			// "AB AB" is 69.6 px wide in the test font and the cell has room for 60.8 px.
			tableData: { columnWidths: [1], rows: [row('AB AB'), row('BA')] },
		};
		const { bytes } = await exportPptxPdf(
			{
				width: 960,
				height: 540,
				slides: [{ id: 's', rId: 'rId1', slideNumber: 1, elements: [table] }],
			} as unknown as PptxData,
			{
				fonts: [{ family: 'Body', data: syntheticTrueType() }],
				fontSubstitutions: { Missing: 'Body' },
			},
		);
		const pdf = await openPdf(bytes);
		const span = (await pdf.page(0)).spans.find(({ text }) => text === 'BA');
		if (!span) throw new Error('No second row');
		return span.y;
	};
	const [own, substitute] = [await below('Body'), await below('Missing')];
	expect(Math.abs(own - substitute)).toBeGreaterThan(15);
});
