import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { parseSvgMarkup, PdfFontSet, PdfVectorPage } from '../../pdf/write';
import { syntheticTrueType } from '../../text/truetype/test-support/synthetic-truetype';
import { PresentationBuilder } from '../core/builders/sdk/PresentationBuilder';
import type { PptxElement, TextSegment, TextStyle } from '../core/types';
import { exportDeckSvg } from '../converter/deck-svg';
import { exportPptxPdf, preparePptxPdfOutline, writePptxPdfOutline } from './index';
import { withDirectedText } from './scene-text';

const [ALEF, BET] = ['\u05d0', '\u05d1'] as const;
/** Alef is 0.6 em wide, bet 0.7 em and a space 0.3 em; the Latin letters are in a standard font. */
const data = syntheticTrueType([
	[0x5d0, 1],
	[0x5d1, 2],
]);
const fonts = [{ family: 'Test', data }];

const box = (text: string, style: TextStyle = {}, extra: object = {}): PptxElement => {
	const textStyle = { fontSize: 20, fontFamily: 'Test', ...style };
	return {
		id: 'box',
		type: 'text',
		x: 100,
		y: 100,
		width: 300,
		height: 100,
		text,
		textStyle,
		textSegments: [{ text, style: textStyle }],
		...extra,
	} as PptxElement;
};

async function deck(elements: PptxElement[], notesSegments?: TextSegment[]) {
	const { data, createSlide } = await PresentationBuilder.create({ initialSlideCount: 0 });
	const slide = createSlide('Blank').build();
	slide.elements = elements;
	if (notesSegments) {
		slide.notesSegments = notesSegments;
		slide.notes = notesSegments.map(({ text }) => text).join('');
	}
	data.slides.push(slide);
	return data;
}

/** The spans of the first page in lines, each from left to right. */
async function linesOf(bytes: Uint8Array) {
	const { spans } = await (await openPdf(bytes)).page(0);
	const rows = new Map<number, typeof spans>();
	for (const span of spans)
		rows.set(Math.round(span.y), [...(rows.get(Math.round(span.y)) ?? []), span]);
	return [...rows.entries()]
		.sort(([a], [b]) => a - b)
		.map(([, row]) => row.sort((a, b) => a.x - b.x))
		.map((row) => ({ x: row[0]!.x, text: row.map(({ text }) => text).join('') }));
}

it('writes the text of a slide in the order it is shown', async () => {
	const { bytes, report } = await exportPptxPdf(await deck([box(`${ALEF}${BET} ab`)]), { fonts });
	expect((await linesOf(bytes)).map(({ text }) => text)).toEqual([`${BET}${ALEF} ab`]);
	expect(report.omitted).toEqual([]);
});

it('aligns a right-to-left paragraph as the slide does, and breaks it in reading order', async () => {
	const words = `${ALEF.repeat(10)} ${BET.repeat(10)} ab, ab`;
	const draw = async (style: TextStyle) =>
		linesOf((await exportPptxPdf(await deck([box(words, style)]), { fonts })).bytes);
	const right = await draw({ rtl: true, align: 'right' });
	expect(right.map(({ text }) => text.trim())).toEqual([
		`${BET.repeat(10)} ${ALEF.repeat(10)}`,
		'ab, ab',
	]);
	// The short line ends at the right side of its box.
	expect(right[1]!.x).toBeGreaterThan(200);
	const left = await draw({ rtl: true, align: 'left' });
	expect(left[1]!.x).toBeLessThan(90);
});

it('starts justified right-to-left lines at the right', async () => {
	const [line] = await linesOf(
		(await exportPptxPdf(await deck([box(ALEF, { rtl: true, align: 'justify' })]), { fonts }))
			.bytes,
	);
	expect(line!.x).toBeGreaterThan(250);
});

it('writes the number of a right-to-left paragraph before its point', async () => {
	const { svgs } = await exportDeckSvg(
		await deck([
			box(
				'',
				{ rtl: true, align: 'right' },
				{
					textSegments: [
						{
							text: '1. ',
							style: { fontSize: 20, fontFamily: 'Test' },
							bulletInfo: { autoNumType: 'arabicPeriod', paragraphIndex: 0 },
						},
						{ text: `${ALEF} a`, style: { fontSize: 20, fontFamily: 'Test' } },
					],
					paragraphIndents: [{ marginLeft: 30, indent: -30 }],
				},
			),
		]),
	);
	// The point follows the number, which in this direction is to the left of it.
	expect(svgs[0]).toMatch(/<text[^>]*direction="rtl"[^>]*><tspan[^>]*>1\.<\/tspan><\/text>/u);
});

it('leaves out text no font has and says so', async () => {
	const { report } = await exportPptxPdf(await deck([box(ALEF)]));
	expect(report.omitted).toEqual([
		{ kind: 'drawing', reason: 'text outside the WinAnsi character set', slides: [1] },
	]);
});

it('writes right-to-left notes from the right', async () => {
	const style = { fontFamily: 'Test', rtl: true };
	const data = await deck([], [{ text: `${ALEF}${BET} ab`, style }]);
	const { bytes } = await exportPptxPdf(data, { fonts, layout: 'notes' });
	const line = (await linesOf(bytes)).find(({ text }) => text.includes(ALEF))!;
	expect(line.text).toBe(`ab ${BET}${ALEF}`);
	expect(line.x).toBeGreaterThan(300);
});

it('writes a right-to-left outline from the right, once it is prepared', async () => {
	const slides = [{ index: 0, title: `${ALEF}${BET} ab`, body: [] }];
	await preparePptxPdfOutline(slides);
	const { bytes } = await writePptxPdfOutline({
		slides,
		fonts: new PdfFontSet(fonts.map((font) => ({ ...font, family: 'Calibri' }))),
		width: 600,
		height: 800,
		onMissingGlyphs: () => undefined,
	});
	const lines = await linesOf(bytes);
	expect(lines.map(({ text }) => text).join('')).toContain(`ab ${BET}${ALEF}`);
});

it('orders the text over a captured picture as it is drawn', async () => {
	const svg = await parseSvgMarkup('<svg xmlns="http://www.w3.org/2000/svg"/>');
	const scene = await withDirectedText({
		fonts: new PdfFontSet([]),
		items: [
			{ kind: 'svg', svg },
			{ kind: 'text', text: `${ALEF}${BET} ab` },
		],
	} as never);
	expect(scene.items[1]).toMatchObject({ text: `ab ${BET}${ALEF}` });
	expect(new PdfVectorPage(1, 1).content).toBe('');
});

it('tells the lines of the slide SVG what stands beside them', async () => {
	const words = `${ALEF.repeat(12)} ${BET.repeat(10)} aaaa, bbbbbbbbbbbbbbbbbbbbb`;
	const { svgs } = await exportDeckSvg(await deck([box(words, { rtl: true, align: 'right' })]));
	expect(svgs[0]).toContain('direction="rtl"');
	expect(svgs[0]).toMatch(/aaaa,\s*<\/tspan><tspan[^>]*>\u200e<\/tspan>/u);
});
