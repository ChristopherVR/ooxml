import { expect, it } from 'vitest';
import { openPdf } from '../../pdf';
import { descendantElements, parseSvgMarkup } from '../../pdf/write';
import type { PptxData, PptxSlide, PptxTableCell, TextPptxElement } from '../core/types';
import { exportPptxPdf } from '../pdf-export';
import { exportDeckSvg } from './deck-svg';
import { SvgExporter } from './SvgExporter';

const word = 'ABCDEFGHIJKLMNO';
const lines = ['ABCD', 'EFGHI', 'JKLM', 'NO'];
const style = {
	fontFamily: 'Arial',
	fontSize: 16,
	bodyInsetLeft: 0,
	bodyInsetRight: 0,
	bodyInsetTop: 0,
	bodyInsetBottom: 0,
};
const box: TextPptxElement = {
	type: 'text',
	id: 'box',
	x: 40,
	y: (20 * 4) / 3,
	width: 50,
	height: 160,
	text: word,
	textStyle: { ...style, textWrap: 'square' },
};

function slide(...elements: PptxSlide['elements']): PptxSlide {
	return { id: 's', rId: 'rId1', slideNumber: 1, elements };
}

async function textLines(svg: string) {
	const root = await parseSvgMarkup(svg);
	if (!root) throw new Error('Expected a slide SVG');
	return descendantElements(root).filter((node) => node.localName === 'text');
}

// PowerPoint 16.0 build 20625. The box and cell are each 37.5 pt wide, in 12 pt
// Arial. The two saved 15 pt rows become 57.6 pt and 15 pt when PowerPoint draws them.
it.each([false, true])(
	'reflows the first row and preserves the no-wrap box (merged: %s)',
	async (merged) => {
		const cellStyle = {
			fontFamily: 'Arial',
			fontSize: 12,
			marginTop: 0,
			marginBottom: 0,
			marginLeft: merged ? 5 : 0,
			marginRight: merged ? 5 : 0,
		};
		const header: PptxTableCell = {
			text: word,
			style: cellStyle,
			// The header's table style is bold. PowerPoint explicitly wrote b="0" on the run.
			textRuns: [{ text: word, fontSize: 12, fontFamily: 'Arial', bold: false }],
		};
		const next = { text: 'next', style: cellStyle };
		const free: TextPptxElement = {
			...box,
			id: 'free',
			x: 320,
			textStyle: { ...style, textWrap: 'none' },
		};
		const data: PptxData = {
			width: 960,
			height: 540,
			slides: [
				slide(box, free, {
					type: 'table',
					id: 'table',
					x: 40,
					y: (185 * 4) / 3,
					width: merged ? 60 : 50,
					height: 40,
					tableData: {
						firstRowHeader: true,
						tableStyleId: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}',
						columnWidths: merged ? [0.5, 0.5] : [1],
						rows: [header, next].map((cell) => ({
							height: 20,
							cells: merged
								? [
										{ ...cell, gridSpan: 2 },
										{ text: '', hMerge: true },
									]
								: [cell],
						})),
					},
				}),
			],
		};
		const expected = [...lines, word, ...lines, 'next'];
		const { svgs } = await exportDeckSvg(data);
		const texts = await textLines(svgs[0]!);
		expect(texts.map((node) => node.textContent)).toEqual(expected);
		expect(texts.at(-1)?.parentElement?.getAttribute('transform')).toBe('translate(0 76.8)');
		const { bytes } = await exportPptxPdf(data);
		const { spans } = await (await openPdf(bytes)).page(0);
		expect(spans.map((span) => span.text)).toEqual(expected);
		expect(spans.every((span) => span.fontSize === 12)).toBe(true);
		for (let i = 0; i < lines.length; i++) {
			expect(spans[i + 5]!.width).toBeCloseTo(spans[i]!.width, 2);
			expect(spans[i + 5]!.y).toBeCloseTo(196.7 + 14.4 * i, 1);
		}
		expect(spans.at(-1)!.y).toBeCloseTo(254.3, 1);
	},
);

it('follows authored segment sizes and ignores stale runs when a cell was edited', async () => {
	const table = slide({
		type: 'table',
		id: 'edited',
		x: 0,
		y: 0,
		width: 50,
		height: 100,
		tableData: {
			columnWidths: [1],
			rows: [
				{
					cells: [
						{
							text: 'ABCDEF',
							textSegments: [{ text: 'ABCDEF', style: { fontSize: 10 } }],
							textRuns: [{ text: 'ABCDEF', fontSize: 18 }],
							style: { marginLeft: 0, marginRight: 0 },
						},
					],
				},
				{
					cells: [
						{
							text: 'new',
							textRuns: [{ text: word, fontSize: 18 }],
							style: { fontSize: 9, marginLeft: 0, marginRight: 0 },
						},
					],
				},
			],
		},
	});
	const svg = SvgExporter.exportSlide(table, 960, 540, {
		physicalTextSize: true,
		measureText: (text, font) => text.length * font.size,
	});
	expect((await textLines(svg)).map((node) => node.textContent)).toEqual(['ABCDE', 'F', 'new']);
});

it('fits the scaled runs inside both insets, splitting only the oversized word', async () => {
	const sample: TextPptxElement = {
		...box,
		width: 32,
		text: 'a ABCDEF\nXYZ',
		textStyle: {
			...style,
			bodyInsetLeft: 4,
			bodyInsetRight: 4,
			autoFitMode: 'normal',
			autoFitFontScale: 0.5,
		},
		textSegments: [
			{ text: 'a AB', style: { ...style, bold: true } },
			{ text: 'CDEF\nXYZ', style },
		],
	};
	const svg = SvgExporter.exportSlide(slide(sample), 960, 540, {
		physicalTextSize: true,
		measureText: (text, font) => text.length * font.size,
	});
	const texts = await textLines(svg);
	expect(texts.map((node) => node.textContent)).toEqual(['a', 'ABC', 'DEF', 'XYZ']);
	const pieces = descendantElements(texts[1]!).filter((node) => node.localName === 'tspan');
	expect(pieces.map((node) => node.textContent)).toEqual(['AB', 'C']);
	expect(pieces[0]!.getAttribute('font-weight')).toBe('bold');
	expect(pieces[1]!.getAttribute('font-weight')).toBeNull();
});

it('wraps the direct SVG export even without physical text sizing', async () => {
	const svg = SvgExporter.exportSlide(slide({ ...box, width: 48 }), 960, 540, {
		measureText: (text) => text.length * 10,
	});
	const [text] = await textLines(svg);
	expect(
		descendantElements(text!)
			.filter((node) => node.localName === 'tspan')
			.map((node) => node.textContent),
	).toEqual(['ABCD', 'EFGH', 'IJKL', 'MNO']);
});
