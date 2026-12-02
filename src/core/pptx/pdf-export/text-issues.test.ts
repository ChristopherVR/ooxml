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
