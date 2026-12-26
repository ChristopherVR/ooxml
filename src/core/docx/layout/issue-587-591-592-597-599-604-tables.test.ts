import { describe, expect, it } from 'vitest';
import {
	eighthPoints,
	parseTableStyleCatalog,
	resolveCellVisuals,
	signedTwips,
	twips,
	type DocumentModel,
	type Table,
} from '../index';
import { adaptDocumentModel, createFakeMeasurer, layoutRow } from './index';
import { resolveTableAutofit } from './table-autofit';
import type { LayoutTable } from './input';

const measurer = createFakeMeasurer();

function minimalModel(
	blocks: DocumentModel['blocks'],
	extra: Partial<DocumentModel> = {},
): DocumentModel {
	return {
		page: {
			width: 600,
			height: 800,
			marginTop: 72,
			marginRight: 72,
			marginBottom: 72,
			marginLeft: 72,
		},
		blocks,
		warnings: [],
		...extra,
	};
}

describe('table margins, auto-fit, noWrap, borders, banding, and cell spacing (#587, #591, #592, #597-#599, #604)', () => {
	it('#587: aligns left-aligned tables by the first cell margin in legacy documents', () => {
		const makeTable = (): Table => ({
			type: 'table',
			id: 't1',
			indentTwips: twips(720),
			cellMargins: { left: twips(0), right: twips(0) },
			rows: [
				[
					{
						margins: { left: twips(300) },
						paragraphs: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'A' }] }],
					},
				],
			],
		});
		const mode11 = adaptDocumentModel(minimalModel([makeTable()], { compatibilityMode: 11 }));
		const mode15 = adaptDocumentModel(minimalModel([makeTable()], { compatibilityMode: 15 }));
		const modeUnspecified = adaptDocumentModel(minimalModel([makeTable()]));
		const t11 = mode11.sections[0]!.blocks[0] as LayoutTable;
		const t15 = mode15.sections[0]!.blocks[0] as LayoutTable;
		const tUnspecified = modeUnspecified.sections[0]!.blocks[0] as LayoutTable;
		expect(t15.indentPx).toBeCloseTo(48, 4); // 720 twips = 48 px
		expect(t11.indentPx).toBeCloseTo(28, 4); // (720 - 300) twips = 28 px
		expect(tUnspecified.indentPx).toBeCloseTo(28, 4);
	});

	it('applies an inherited table indent and aligns the first cell text without a saved mode', () => {
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const catalog = (indent: string) =>
			parseTableStyleCatalog(`<w:styles xmlns:w="${ns}">
				<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:tblPr>${indent}<w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
				<w:style w:type="table" w:styleId="Grid"><w:basedOn w:val="TableNormal"/></w:style>
			</w:styles>`);
		const table: Table = {
			type: 'table',
			id: 't1',
			style: 'Grid',
			rows: [[{ paragraphs: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'A' }] }] }]],
		};
		const adapt = (tableStyles: ReturnType<typeof parseTableStyleCatalog>) =>
			adaptDocumentModel(minimalModel([table], { tableStyles })).sections[0]!
				.blocks[0] as LayoutTable;
		// Word 16, no compatibility mode: the cell text sits at the margin with or without a
		// `w:tblInd` anywhere, and an indent inherited from the style chain moves the table.
		for (const indent of ['', '<w:tblInd w:w="0" w:type="dxa"/>']) {
			const table = adapt(catalog(indent));
			expect(table.indentPx).toBeCloseTo(-7.2, 4); // the 108-twip left margin
			expect(table.alignFirstCellText).toBe(true);
		}
		expect(adapt(catalog('<w:tblInd w:w="720" w:type="dxa"/>')).indentPx).toBeCloseTo(40.8, 4);
	});

	it('aligns the first cell text of a legacy table that no table style applies to', () => {
		// Word 16, mode 14, a styles part without table styles: the text starts at the margin, less
		// half of the left border, whether the cell margins are the table's own or the 10-twip default.
		const adapt = (own: Partial<Table>, model: Partial<DocumentModel> = {}) =>
			adaptDocumentModel({
				...minimalModel(
					[
						{
							type: 'table',
							id: 't1',
							rows: [[{ paragraphs: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'A' }] }] }]],
							...own,
						},
					],
					{ tableStyles: { styles: {}, warnings: [] }, compatibilityMode: 14 },
				),
				...model,
			}).sections[0]!.blocks[0] as LayoutTable;
		expect(adapt({}).indentPx).toBeCloseTo(-10 / 15, 4);
		const cellMargins = { left: signedTwips(300) };
		expect(adapt({ cellMargins }).indentPx).toBeCloseTo(-20, 4);
		const left = { style: 'single', sizeEighthPoints: eighthPoints(48), color: '#FF0000' } as const;
		expect(adapt({ cellMargins, borders: { left } }).indentPx).toBeCloseTo(-24, 4);
		expect(
			adapt({ cellMargins, borders: { left }, indentTwips: signedTwips(0) }).indentPx,
		).toBeCloseTo(-20, 4);
		expect(adapt({ cellMargins }, { compatibilityMode: 15 }).indentPx ?? 0).toBe(0);
	});

	it('gives a centred and a right-aligned legacy table the room of the left cell margin', () => {
		// Word 16, mode 14, a table style and auto cells: both outgrow the text column by both outer
		// cell margins, and the right-aligned one ends its text at the column's edge.
		const adapt = (alignment: 'center' | 'right' | 'left') =>
			adaptDocumentModel(
				minimalModel(
					[
						{
							type: 'table',
							id: 't1',
							style: 'Grid',
							layout: 'autofit',
							alignment,
							rows: [[{ paragraphs: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'A' }] }] }]],
						},
					],
					{
						compatibilityMode: 14,
						tableStyles: parseTableStyleCatalog(
							`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="table" w:styleId="Grid"/></w:styles>`,
						),
					},
				),
			).sections[0]!.blocks[0] as LayoutTable;
		expect(adapt('center').autofit?.leftMarginRoom).toBe(true);
		expect(adapt('right').autofit?.leftMarginRoom).toBe(true);
		expect(adapt('right').alignLastCellText).toBe(true);
		expect(adapt('center').alignLastCellText).toBeUndefined();
		expect(adapt('left').autofit?.leftMarginRoom).toBeUndefined();
		expect(adapt('right').autofit?.legacyMargins).toBe(true);
	});

	it('#592: honors w:noWrap in AutoFit cells without a fixed preferred width', () => {
		const makeTable = (noWrap: boolean, widthTwips?: ReturnType<typeof twips>): Table => ({
			type: 'table',
			id: 't1',
			layout: 'autofit',
			widthTwips: twips(1200),
			rows: [
				[
					{
						noWrap,
						...(widthTwips ? { widthTwips } : {}),
						paragraphs: [{ type: 'paragraph', id: 'p1', runs: [{ text: '[LOREM IPSUM]' }] }],
					},
					{
						noWrap,
						...(widthTwips ? { widthTwips } : {}),
						paragraphs: [{ type: 'paragraph', id: 'p2', runs: [{ text: '[LOREM IPSUM]' }] }],
					},
				],
			],
		});
		const autoNoWrap = resolveTableAutofit(
			adaptDocumentModel(minimalModel([makeTable(true)])).sections[0]!.blocks[0] as LayoutTable,
			400,
			measurer,
		);
		const autoWrap = resolveTableAutofit(
			adaptDocumentModel(minimalModel([makeTable(false)])).sections[0]!.blocks[0] as LayoutTable,
			400,
			measurer,
		);
		const fixedNoWrap = resolveTableAutofit(
			adaptDocumentModel(minimalModel([makeTable(true, twips(600))])).sections[0]!
				.blocks[0] as LayoutTable,
			400,
			measurer,
		);
		const fixedWrap = resolveTableAutofit(
			adaptDocumentModel(minimalModel([makeTable(false, twips(600))])).sections[0]!
				.blocks[0] as LayoutTable,
			400,
			measurer,
		);
		expect(autoNoWrap.widthPx!).toBeGreaterThan(autoWrap.widthPx!);
		// Both fixed cells may wrap after LOREM, which already exceeds their preferred width.
		expect(fixedNoWrap.widthPx).toBe(fixedWrap.widthPx);
	});

	it('#597: resolves conflicting shared cell borders by keeping the stronger border', () => {
		const table: Table = {
			type: 'table',
			id: 't1',
			borders: {
				top: { style: 'single', sizeEighthPoints: eighthPoints(4), color: '000000' },
				bottom: { style: 'single', sizeEighthPoints: eighthPoints(4), color: '000000' },
				left: { style: 'single', sizeEighthPoints: eighthPoints(4), color: '000000' },
				right: { style: 'single', sizeEighthPoints: eighthPoints(4), color: '000000' },
				insideH: { style: 'single', sizeEighthPoints: eighthPoints(4), color: '000000' },
				insideV: { style: 'single', sizeEighthPoints: eighthPoints(4), color: '000000' },
			},
			rows: [
				[
					{
						borders: {
							bottom: { style: 'single', sizeEighthPoints: eighthPoints(12), color: '000000' },
						},
						paragraphs: [{ type: 'paragraph', id: 'h1', runs: [{ text: 'H1' }] }],
					},
				],
				[
					{
						borders: { top: { style: 'nil' } },
						paragraphs: [{ type: 'paragraph', id: 'b1', runs: [{ text: 'B1' }] }],
					},
				],
			],
		};
		const adapted = adaptDocumentModel(minimalModel([table])).sections[0]!.blocks[0] as LayoutTable;
		// Header's 12/8 pt bottom border wins over lower cell's nil top border.
		expect(adapted.rows[1]!.cells[0]!.borders?.top?.widthPx).toBeCloseTo(2, 3);
	});

	it('#598 & #599: applies band1Horz tcBorders and starts row banding after firstRow header', () => {
		const tableStyles = parseTableStyleCatalog(
			`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
				<w:style w:type="table" w:styleId="BandedList">
					<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblBorders>
						<w:top w:val="single" w:sz="4" w:color="000000"/>
						<w:bottom w:val="single" w:sz="4" w:color="000000"/>
					</w:tblBorders></w:tblPr>
					<w:tblStylePr w:type="firstRow">
						<w:tcPr><w:shd w:val="clear" w:fill="5D394B"/></w:tcPr>
					</w:tblStylePr>
					<w:tblStylePr w:type="band1Horz">
						<w:tcPr>
							<w:shd w:val="clear" w:fill="EDEDED"/>
							<w:tcBorders>
								<w:top w:val="single" w:sz="4" w:color="000000"/>
								<w:bottom w:val="single" w:sz="4" w:color="000000"/>
							</w:tcBorders>
						</w:tcPr>
					</w:tblStylePr>
				</w:style>
			</w:styles>`,
		);
		const table: Table = {
			type: 'table',
			id: 't1',
			style: 'BandedList',
			look: { firstRow: true, noHBand: false, noVBand: true },
			rows: Array.from({ length: 4 }, (_, i) => [
				{ paragraphs: [{ type: 'paragraph', id: `r${i}`, runs: [{ text: `R${i}` }] }] },
			]),
		};
		const visuals = table.rows.map((row, r) =>
			resolveCellVisuals(
				table,
				row[0]!,
				{ row: r, lastRow: r, column: 0, lastColumn: 0, rowCount: 4, columnCount: 1 },
				tableStyles,
			),
		);
		// Row 0 is header (5D394B), row 1 is first body row -> band1Horz (EDEDED + top/bottom borders),
		// row 2 is band2Horz (unshaded), row 3 is band1Horz (EDEDED + top/bottom borders).
		expect(visuals[0]!.shadingFill).toBe('#5D394B');
		expect(visuals[1]!.shadingFill).toBe('#EDEDED');
		expect(visuals[1]!.borders?.top.style).toBe('single');
		expect(visuals[1]!.borders?.bottom.style).toBe('single');
		expect(visuals[2]!.shadingFill).toBeUndefined();
		expect(visuals[3]!.shadingFill).toBe('#EDEDED');
	});

	it('#604: collapses spacingAfter and next spacingBefore inside table cells unless doNotUseHtmlParagraphAutoSpacing', () => {
		const makeCellTable = (): Table => ({
			type: 'table',
			id: 't1',
			rows: [
				[
					{
						paragraphs: [
							{
								type: 'paragraph',
								id: 'p1',
								spacingAfterTwips: twips(210),
								runs: [{ text: 'First' }],
							},
							{
								type: 'paragraph',
								id: 'p2',
								spacingBeforeTwips: twips(120),
								runs: [{ text: 'Second' }],
							},
						],
					},
				],
			],
		});
		const collapsedTable = adaptDocumentModel(
			minimalModel([makeCellTable()], { compatibilityMode: 15 }),
		).sections[0]!.blocks[0] as LayoutTable;
		const addedTable = adaptDocumentModel(
			minimalModel([makeCellTable()], {
				compatibilityMode: 15,
				doNotUseHtmlParagraphAutoSpacing: true,
			}),
		).sections[0]!.blocks[0] as LayoutTable;
		const collapsedRow = layoutRow(collapsedTable.rows[0]!, 300, measurer, () => {});
		const addedRow = layoutRow(addedTable.rows[0]!, 300, measurer, () => {});
		// Collapsed drops the smaller 120 twips (8 px) before spacing; added keeps both.
		expect(addedRow.heightPx - collapsedRow.heightPx).toBeCloseTo(8, 3);
	});
});
