// @vitest-environment node
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { openPdf } from '../../pdf/index';
import { loadDocx } from '../index';
import { exportDocxPdf } from '../pdf-export/index';
import { layoutDocumentModel } from './layout';
import { createFakeMeasurer } from './measure';
import { printBlockPages } from './print-block-pages';
import type { LayoutParagraphBox, LayoutTableBox } from './result';

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (width: number, content: string, properties = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;
const table = (widths: number[], rows: string) =>
	`<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((sum, width) => sum + width, 0)}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${widths
		.map((width) => `<w:gridCol w:w="${width}"/>`)
		.join('')}</w:tblGrid>${rows}</w:tbl>`;
const row = (height: number, cells: string) =>
	`<w:tr><w:trPr><w:trHeight w:val="${height}" w:hRule="exact"/></w:trPr>${cells}</w:tr>`;

/** A cell holding lines of text and then a table whose first cell has turned text. */
async function nested(direction: string, linesBefore = 0) {
	const zip = new JSZip();
	const inner = table(
		[600, 3000],
		row(
			1500,
			cell(600, paragraph('Up') + paragraph('Two'), `<w:textDirection w:val="${direction}"/>`) +
				cell(3000, paragraph('Beside')),
		),
	);
	const before = Array.from({ length: linesBefore }, (_, index) => paragraph(`L${index}`)).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${table(
			[5000],
			`<w:tr>${cell(5000, before + inner + paragraph('After'))}</w:tr>`,
		)}<w:sectPr><w:pgSz w:w="12240" w:h="6000"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/></w:sectPr></w:body></w:document>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}
const outerCells = (box: LayoutTableBox | LayoutParagraphBox | undefined) =>
	box?.kind === 'table' ? box.rows.flatMap((item) => item.cells.flat()) : [];
const textOf = (boxes: readonly LayoutParagraphBox[]) =>
	boxes.map((box) =>
		box.lines.flatMap((line) => line.fragments.map((fragment) => fragment.text)).join(''),
	);

it.each([
	['btLr', 270],
	['tbRl', 90],
] as const)('turns %s text of a cell in a nested table', async (direction, degrees) => {
	const layout = layoutDocumentModel(await nested(direction), createFakeMeasurer());
	const boxes = outerCells(layout.pages[0]?.columns[0]?.blocks[0]);
	const turned = boxes.filter((box) => box.turnedText);
	expect(turned).toHaveLength(1);
	const text = turned[0]!.turnedText!;
	expect(text.rotation).toMatchObject({ degrees, cellHeightPx: 100, lengthPx: 100 });
	expect(textOf(text.boxes)).toEqual(['Up', 'Two']);
	// The box stands for the whole cell, and its neighbour keeps its place beside it.
	expect(turned[0]).toMatchObject({ heightPx: 100, widthPx: 40, nested: true });
	expect(textOf(boxes.filter((box) => !box.turnedText))).toEqual(['Beside', 'After']);
});

it('moves a turned cell whole to the next page and places it once', async () => {
	const layout = layoutDocumentModel(await nested('btLr', 14), createFakeMeasurer());
	const placed = layout.pages.flatMap((page, index) =>
		outerCells(page.columns[0]?.blocks[0])
			.filter((box) => box.turnedText)
			.map((box) => ({ page: index, texts: textOf(box.turnedText!.boxes) })),
	);
	expect(placed).toEqual([{ page: 1, texts: ['Up', 'Two'] }]);
	// Both of the cell's paragraphs are found on that page.
	const pageOf = printBlockPages(layout);
	const ids = layout.pages.flatMap((page) =>
		outerCells(page.columns[0]?.blocks[0]).flatMap((box) =>
			(box.turnedText?.boxes ?? []).map((item) => item.blockId),
		),
	);
	expect(ids.map((id) => pageOf(id))).toEqual([1, 1]);
});

it('breaks a page between the rows a turned cell is merged over', async () => {
	const zip = new JSZip();
	const rows = Array.from({ length: 6 }, (_, index) =>
		row(
			1500,
			cell(
				600,
				index ? '<w:p/>' : paragraph('Up'),
				`<w:vMerge${index ? '' : ' w:val="restart"'}/>${index ? '' : '<w:textDirection w:val="btLr"/>'}`,
			) + cell(3000, paragraph(`R${index}`)),
		),
	).join('');
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${table(
			[5000],
			`<w:tr>${cell(5000, table([600, 3000], rows) + paragraph('After'))}</w:tr>`,
		)}<w:sectPr><w:pgSz w:w="12240" w:h="6000"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/></w:sectPr></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const pages = layoutDocumentModel(model, createFakeMeasurer()).pages.map((page) => {
		const block = page.columns[0]?.blocks[0];
		const boxes = outerCells(block);
		const frame = block?.kind === 'table' ? block.rows[0]!.cellTables?.[0]?.[0] : undefined;
		const turned = boxes.filter((box) => box.turnedText);
		// The text keeps to the part of its cell on this page.
		for (const box of turned)
			expect(box.turnedText!.rotation.cellHeightPx).toBeCloseTo(frame!.heightPx);
		return {
			rows: textOf(boxes.filter((box) => !box.turnedText)).filter(Boolean),
			turned: turned.flatMap((box) => textOf(box.turnedText!.boxes)),
			frameRows: frame?.rows.length ?? 0,
		};
	});
	// No row is drawn twice.
	expect(pages).toEqual([
		{ rows: ['R0', 'R1', 'R2'], turned: ['Up'], frameRows: 3 },
		{ rows: ['R3', 'R4', 'R5'], turned: [], frameRows: 3 },
		{ rows: ['After'], turned: [], frameRows: 0 },
	]);
});

it('draws the turned text of a nested table in the PDF', async () => {
	const { bytes } = await exportDocxPdf(await nested('btLr'));
	const page = await (await openPdf(bytes)).page(0);
	const angle = (text: string) => page.spans.find((span) => span.text === text)?.angle;
	expect(angle('Up')).toBeCloseTo(Math.PI / 2);
	expect(angle('Two')).toBeCloseTo(Math.PI / 2);
	expect(angle('Beside')).toBeCloseTo(0);
});
