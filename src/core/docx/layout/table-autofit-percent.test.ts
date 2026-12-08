import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { distributeColumns, type AutofitColumn } from './table-autofit-distribute';
import { layoutDocumentModel } from './layout';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';

// Widths measured on tables laid out by Word: an automatic-width table (`w:tblW w:type="auto"`)
// whose every cell has a percentage width (`w:tcW w:type="pct"`).
const px = (points: number) => (points * 4) / 3;
const column = (maxPoints: number, fraction: number): AutofitColumn => ({
	minPx: px(Math.min(maxPoints, 30)),
	maxPx: px(maxPoints),
	preferredFraction: fraction,
});
const total = (widths: number[]) => widths.reduce((sum, width) => sum + width, 0);

describe('automatic-width tables of percentage columns', () => {
	it('is as wide as the column that needs the most room for its share', () => {
		// 14.1 % and 85.9 %: the second column holds 305.3 pt, so the table is 355.4 pt wide.
		const widths = distributeColumns([column(37.5, 0.141), column(305.3, 0.859)], {
			availablePx: px(481.9),
		});
		expect(total(widths) / 20).toBeCloseTo(305.3 / 0.859, 0);
		expect(widths[0]! / total(widths)).toBeCloseTo(0.141, 2);
	});

	it('takes the first column when its share is the tighter one', () => {
		const widths = distributeColumns([column(37.5, 0.141), column(91.7, 0.859)], {
			availablePx: px(481.9),
		});
		expect(total(widths) / 20).toBeCloseTo(37.5 / 0.141, 0);
	});

	it('grows shares that add up to less than the whole in proportion', () => {
		// 20 % and 30 %: Word makes the table 291 pt wide and splits it 40 / 60.
		const widths = distributeColumns([column(32.7, 0.2), column(87.3, 0.3)], {
			availablePx: px(481.9),
		});
		expect(total(widths) / 20).toBeCloseTo(87.3 / 0.3, 0);
		expect(widths[0]! / total(widths)).toBeCloseTo(0.4, 2);
	});

	it('stops at the text column, keeping the shares', () => {
		const widths = distributeColumns([column(36.2, 0.141), column(450, 0.859)], {
			availablePx: px(481.9),
		});
		expect(total(widths) / 20).toBeCloseTo(481.9, 0);
		expect(widths[0]! / total(widths)).toBeCloseTo(0.141, 2);
	});

	it('uses the room given for percentage tables when there is one', () => {
		const widths = distributeColumns([column(36.2, 0.141), column(450, 0.859)], {
			availablePx: px(459),
			percentRoomPx: px(464.4),
		});
		expect(total(widths) / 20).toBeCloseTo(464.4, 0);
	});

	it('gives the rest of a full-width table to a column that only merged cells cover', () => {
		// A 100 % table whose second grid column has no cell of its own: Word does not shrink the
		// table to the other columns and centre it, the empty column takes what they leave.
		const empty: AutofitColumn = { minPx: 0, maxPx: 0 };
		const widths = distributeColumns([column(400, 0.6), empty, column(40, 0.1), column(60, 0.15)], {
			availablePx: px(523.4),
			targetPx: px(523.4),
		});
		expect(total(widths) / 20).toBeCloseTo(523.4, 0);
		expect(widths[1]! / 20).toBeCloseTo(523.4 * 0.15, 0);
	});

	it('leaves tables with an automatic column to the existing rules', () => {
		const automatic: AutofitColumn = { minPx: px(20), maxPx: px(40) };
		const widths = distributeColumns([column(37.5, 0.5), automatic], {
			availablePx: px(481.9),
			percentRoomPx: px(481.9),
		});
		expect(total(widths) / 20).toBeLessThan(200);
	});
});

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const monospace: TextMeasurer = {
	widthOf: (text, font) => [...text].length * font.sizePx * 0.6,
	lineHeightOf: (font) => font.sizePx * 1.15,
};
const cell = (fiftieths: number, text: string, span = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="${fiftieths}" w:type="pct"/>${span}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

it('lays out a table of percentage cells at its content width instead of its minimum', async () => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>` +
			'<w:tblGrid><w:gridCol w:w="1310"/><w:gridCol w:w="7978"/></w:tblGrid>' +
			`<w:tr>${cell(705, 'Code')}${cell(4295, 'Title of the entry')}</w:tr>` +
			`<w:tr>${cell(5000, 'A merged row with a heading across both columns', '<w:gridSpan w:val="2"/>')}</w:tr>` +
			`<w:tr>${cell(705, 'A001')}${cell(4295, 'Description of the first entry')}</w:tr>` +
			'</w:tbl><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1134" w:bottom="1440" w:left="1134"/></w:sectPr></w:body></w:document>',
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const box = layoutDocumentModel(model, monospace).pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;
	const [first, second] = box.rows[2]!.geometry!;
	// Every line of the table fits on one line: no row is taller than the first.
	expect(new Set(box.rows.map((row) => Math.round(row.heightPx))).size).toBe(1);
	expect(first!.widthPx / (first!.widthPx + second!.widthPx)).toBeCloseTo(0.141, 2);
});

it.each([
	[3000, 1000, 750, 0.6, 0.2, 0.2],
	[3000, 750, 750, 0.6, 0.15, 0.25],
	[3000, 1000, 1250, 0.6, 0.2, 0.2],
	[1000, 1000, 1000, 0.2, 0.2, 0.6],
])(
	'keeps a spanning cell of %i/%i/%i fiftieths at its own share (Word 16)',
	async (firstShare, middleShare, lastShare, expectedFirst, expectedMiddle, expectedLast) => {
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblPr><w:tblW w:w="4850" w:type="pct"/><w:jc w:val="center"/></w:tblPr>` +
				'<w:tblGrid><w:gridCol w:w="4200"/><w:gridCol w:w="740"/><w:gridCol w:w="1000"/><w:gridCol w:w="1260"/></w:tblGrid>' +
				`<w:tr>${cell(firstShare, 'ONE')}${cell(middleShare, 'TWO', '<w:gridSpan w:val="2"/>')}${cell(lastShare, 'THR')}</w:tr>` +
				`<w:tr>${cell(5000, 'ALL', '<w:gridSpan w:val="4"/>')}</w:tr>` +
				'</w:tbl><w:p/><w:sectPr><w:pgSz w:w="10080" w:h="12960"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr></w:body></w:document>',
		);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const table = layoutDocumentModel(model, monospace).pages[0]!.columns[0]!.blocks.find(
			(block): block is LayoutTableBox => block.kind === 'table',
		)!;
		const [first, middle, last] = table.rows[0]!.geometry!;
		const width = first!.widthPx + middle!.widthPx + last!.widthPx;
		expect(first!.widthPx / width).toBeCloseTo(expectedFirst, 3);
		expect(middle!.widthPx / width).toBeCloseTo(expectedMiddle, 3);
		expect(last!.widthPx / width).toBeCloseTo(expectedLast, 3);
	},
);
