import { expect, it } from 'vitest';

import { parseOmml } from '../../math/omml-dom';
import { openPdf } from '../../pdf';
import { staticPdfFonts } from '../../pdf/write';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import type { PptxData, TextSegment } from '../core/types';
import { pdfEquationPainter } from './equations';
import { exportPptxPdf, type PptxPdfOptions } from './index';

const MATH = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const run = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`;
const fraction = (top: string, bottom: string) =>
	`<m:f><m:num>${run(top)}</m:num><m:den>${run(bottom)}</m:den></m:f>`;
const equation = (markup: string) => parseOmml(`<m:oMath xmlns:m="${MATH}">${markup}</m:oMath>`);

const deck = (textSegments: TextSegment[]) =>
	({
		width: 720,
		height: 400,
		slides: [
			{
				id: 's',
				rId: 'r',
				slideNumber: 1,
				elements: [
					{
						type: 'text',
						id: 't',
						x: 20,
						y: 20,
						width: 680,
						height: 100,
						textStyle: { fontSize: 32, color: '#203864' },
						textSegments,
					},
				],
			},
		],
	}) as unknown as PptxData;

async function written(markup: string, options: PptxPdfOptions = {}) {
	const { bytes, report } = await exportPptxPdf(
		deck([
			{ text: 'Let ', style: { fontSize: 32 } },
			{ text: '[Equation]', style: { fontSize: 32 }, equationXml: equation(markup) as never },
		]),
		options,
	);
	const page = await (await openPdf(bytes)).page(0);
	return { report, page, text: page.spans.map((span) => span.text.trim()) };
}

it('draws an equation as text and lines instead of its stand-in', async () => {
	const { report, page, text } = await written(fraction('a+b', '2'));
	expect(text).toEqual(expect.arrayContaining(['Let', 'a', 'b', '2']));
	expect(text.join(' ')).not.toContain('[Equation]');
	expect(report.omitted).toEqual([]);
	expect(report.notes).toEqual([]);
	const at = (label: string) => page.spans.find((span) => span.text.trim() === label);
	// The numerator is above the denominator (`y` is measured from the top of the page).
	expect(at('a')!.y).toBeLessThan(at('2')!.y);
});

it('writes operators and Greek letters in the standard Symbol font', async () => {
	const painter = pdfEquationPainter(staticPdfFonts({}), () => {
		throw new Error('A character has no font.');
	});
	const drawing = painter(equation(run('α≠1')), 20, 1);
	// Adobe's Symbol encoding: alpha is 61, notequal is b9.
	expect(drawing?.svg).toContain('data-pdf-symbol="61"');
	expect(drawing?.svg).toContain('data-pdf-symbol="b9"');
	const { report } = await written(run('α≠1'));
	expect(report.substitutedFonts).toContain('Symbol');
	expect(report.notes).toEqual([]);
});

it('narrows an arrow to the room the equation gives it', () => {
	const drawing = pdfEquationPainter(staticPdfFonts({}), () => undefined)(
		equation(run('x→y')),
		20,
		1,
	);
	const [, scale] = /data-pdf-symbol="ae" data-pdf-symbol-scale="([\d.]+)"/u.exec(drawing!.svg)!;
	expect(Number(scale)).toBeGreaterThan(0.5);
	expect(Number(scale)).toBeLessThan(1);
});

it('keeps the stand-in text of an equation that no font can write, and says so', async () => {
	const { report, text } = await written(run('漢'));
	expect(text.join(' ')).toContain('[Equation]');
	expect(report.notes).toEqual([
		'An equation is written as text: no font has all of its characters.',
	]);
	expect(report.omitted).toEqual([]);
});

it('uses no font for PDF/A that is not in the file', () => {
	const fonts = staticPdfFonts({
		pdfA: true,
		fonts: [{ family: 'Synth', data: syntheticTrueType() }],
	});
	let refused = 0;
	const painter = pdfEquationPainter(fonts, () => refused++);
	expect(painter(equation(run('≠')), 20, 1)).toBeUndefined();
	expect(refused).toBe(1);
});

it('paints the highlight behind marked text', async () => {
	const { bytes } = await exportPptxPdf(
		deck([{ text: 'Marked', style: { fontSize: 32, highlightColor: '#FFFF00' } }]),
		{},
	);
	const page = await (await openPdf(bytes)).page(0);
	expect(page.spans.map(({ text }) => text)).toEqual(['Marked']);
	const plain = await exportPptxPdf(deck([{ text: 'Marked', style: { fontSize: 32 } }]));
	expect(bytes.length).toBeGreaterThan(plain.bytes.length);
});
