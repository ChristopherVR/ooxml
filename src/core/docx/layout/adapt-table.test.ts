import { eighthPoints, signedTwips, twips } from '../index';
import { describe, expect, it } from 'vitest';
import { createDocument, type DocumentModel, type Table } from '../index';
import { adaptDocumentModel } from './adapter';
import { layoutDocument } from './layout';
import type { LayoutTable } from './input';
import type { LayoutTableBox } from './result';
import type { TextMeasurer } from './measure';
import { at } from './test-helpers';
import {
	parseParagraphStyleCatalog,
	parseTableStyleCatalog,
	resolveTableStyleFormatting,
} from '../index';

const measurer: TextMeasurer = { widthOf: (text) => text.length * 10, lineHeightOf: () => 20 };
const cell = (text: string, extra: Partial<Table['rows'][number][number]> = {}) => ({
	paragraphs: [{ type: 'paragraph' as const, id: `c-${text}`, runs: [{ text }] }],
	...extra,
});

function model(table: Table): DocumentModel {
	return { ...createDocument(), blocks: [table] };
}

// Parsed documents store colors with their `#`.
const single = { style: 'single', sizeEighthPoints: eighthPoints(8), color: '#FF0000' } as const;
const table: Table = {
	type: 'table',
	id: 't',
	grid: [twips(1500), twips(1500), twips(3000)],
	alignment: 'center',
	borders: {
		top: single,
		bottom: single,
		left: single,
		right: single,
		insideH: single,
		insideV: single,
	},
	rows: [
		[cell('a', { gridSpan: 2, verticalMerge: 'restart' }), cell('b', { shadingFill: '#FFFF00' })],
		[
			cell('', { gridSpan: 2, verticalMerge: 'continue' }),
			cell('c', { verticalAlign: 'bottom', margins: { left: twips(300) } }),
		],
	],
};

describe('tables in Print Layout', () => {
	it.each([0, 3, 30, 108])(
		'aligns legacy bordered cell text with the indent at %i twips of padding',
		(padding) => {
			const table: Table = {
				type: 'table',
				id: 'bordered',
				grid: [twips(2400)],
				indentTwips: twips(60),
				cellMargins: { left: twips(padding) },
				borders: { top: single, bottom: single, left: single, right: single },
				rows: [[cell('Alpha')]],
			};
			const { pages } = layoutDocument(adaptDocumentModel(model(table)), measurer);
			const box = at(at(at(pages, 0).columns, 0).blocks, 0) as LayoutTableBox;
			const geometry = at(at(box.rows, 0).geometry ?? [], 0);
			expect((box.xPx ?? 0) + geometry.xPx + geometry.paddingLeftPx).toBeCloseTo(4, 5);
		},
	);

	it('drops contextual spacing at a cell end with the default paragraph style', () => {
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const styles = `<w:styles xmlns:w="${ns}">
			<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:pPr><w:spacing w:after="360"/></w:pPr></w:style>
			<w:style w:type="paragraph" w:styleId="Other"><w:basedOn w:val="Normal"/></w:style>
			<w:style w:type="table" w:styleId="Contextual"><w:pPr><w:contextualSpacing/></w:pPr></w:style>
		</w:styles>`;
		const next: Table = {
			type: 'table',
			id: 'contextual',
			style: 'Contextual',
			rows: [
				[cell('A1', { paragraphs: [cell('A1').paragraphs[0]!, cell('a1').paragraphs[0]!] })],
				[cell('A2', { paragraphs: [{ ...cell('A2').paragraphs[0]!, style: 'Other' }] })],
				[cell('A3', { paragraphs: [{ ...cell('A3').paragraphs[0]!, contextualSpacing: false }] })],
				[cell('A4')],
			],
		};
		const adapted = adaptDocumentModel({
			...model(next),
			paragraphStyles: parseParagraphStyleCatalog(styles),
			tableStyles: parseTableStyleCatalog(styles),
		});
		const frame = at(at(layoutDocument(adapted, measurer).pages, 0).columns, 0).blocks[0];
		expect(frame?.kind).toBe('table');
		if (frame?.kind !== 'table') throw new Error('Expected a table');
		expect(frame.rows.map((row) => row.heightPx)).toEqual([40, 44, 44, 20]);
	});

	it('drops contextual spacing before a nested table that starts with the same style', () => {
		// Word 16: a paragraph's space after goes before a nested table whose first cell starts with a
		// paragraph of another style, and is dropped before one of the same style, as in the body.
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const styles = `<w:styles xmlns:w="${ns}">
			<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:pPr><w:spacing w:after="360"/></w:pPr></w:style>
			<w:style w:type="paragraph" w:styleId="Other"><w:basedOn w:val="Normal"/></w:style>
		</w:styles>`;
		const spaceAfter = (nestedStyle?: string) => {
			const lead = { ...cell('Lead').paragraphs[0]!, contextualSpacing: true };
			const inner = cell('Inner').paragraphs[0]!;
			const nested: Table = {
				type: 'table',
				id: 'nested',
				rows: [[{ paragraphs: [nestedStyle ? { ...inner, style: nestedStyle } : inner] }]],
			};
			const end = cell('End').paragraphs[0]!;
			const outer: Table = {
				type: 'table',
				id: 'outer',
				rows: [[{ paragraphs: [lead, end], sourceBlocks: [lead, nested, end] }]],
			};
			const adapted = adaptDocumentModel({
				...model(outer),
				paragraphStyles: parseParagraphStyleCatalog(styles),
			});
			const blocks = (at(at(adapted.sections, 0).blocks, 0) as LayoutTable).rows[0]!.cells[0]!
				.blocks;
			const first = blocks?.[0];
			return first?.kind === 'paragraph' ? first.spacingAfterTwips : undefined;
		};
		expect(spaceAfter()).toBe(0);
		expect(spaceAfter('Other')).toBe(360);
	});

	it('inherits paragraph properties and overlays the applicable conditional region', () => {
		const catalog =
			parseTableStyleCatalog(`<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
			<w:style w:type="table" w:styleId="Base"><w:pPr><w:spacing w:after="0" w:line="240"/></w:pPr></w:style>
			<w:style w:type="table" w:styleId="Grid"><w:basedOn w:val="Base"/>
				<w:tblStylePr w:type="firstRow"><w:pPr><w:spacing w:before="60" w:line="300"/></w:pPr></w:tblStylePr>
			</w:style></w:styles>`);
		const lookup = (row: number) =>
			resolveTableStyleFormatting('Grid', catalog, { firstRow: true }, row, 2, 0, 1);
		expect(lookup(0)).toMatchObject({
			paragraph: { spacingBeforeTwips: 60, spacingAfterTwips: 0, lineSpacingTwips: 300 },
		});
		expect(lookup(1)).toMatchObject({ paragraph: { spacingAfterTwips: 0, lineSpacingTwips: 240 } });
	});
	it('repeats the rows of a style region that sets w:tblHeader when the table looks at it', () => {
		// Word 16: the first row of a table repeats on each page when its style's firstRow region
		// has `w:trPr/w:tblHeader` and `w:tblLook` turns firstRow on; with firstRow off it does not.
		const styles = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
			<w:style w:type="table" w:styleId="HeadRepeat">
				<w:tblStylePr w:type="firstRow"><w:trPr><w:tblHeader/></w:trPr></w:tblStylePr>
			</w:style>
			<w:style w:type="table" w:styleId="Inherit"><w:basedOn w:val="HeadRepeat"/></w:style>
			<w:style w:type="table" w:styleId="NoHead"><w:basedOn w:val="HeadRepeat"/>
				<w:tblStylePr w:type="firstRow"><w:trPr><w:tblHeader w:val="0"/></w:trPr></w:tblStylePr>
			</w:style></w:styles>`;
		const headers = (firstRow: boolean, style = 'HeadRepeat', direct?: boolean) => {
			const next: Table = {
				type: 'table',
				id: 'head',
				style,
				look: { firstRow },
				...(direct !== undefined ? { rowProperties: [{ header: direct }] } : {}),
				rows: [[cell('head')], [cell('row 1')], [cell('row 2')]],
			};
			const adapted = adaptDocumentModel({
				...model(next),
				tableStyles: parseTableStyleCatalog(styles),
			});
			const laid = at(at(adapted.sections, 0).blocks, 0) as LayoutTable;
			return laid.rows.map((row) => Boolean(row.isHeader));
		};
		expect(headers(true)).toEqual([true, false, false]);
		expect(headers(false)).toEqual([false, false, false]);
		expect(headers(true, 'Inherit')).toEqual([true, false, false]);
		expect(headers(true, 'NoHead')).toEqual([false, false, false]);
		expect(headers(true, 'HeadRepeat', false)).toEqual([false, false, false]);
		expect(headers(true, 'NoHead', true)).toEqual([true, false, false]);
	});

	it('applies the cell margins of a conditional table style region under the table margins', () => {
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const styles = `<w:styles xmlns:w="${ns}">
			<w:style w:type="table" w:styleId="Header"><w:tblPr><w:tblCellMar><w:top w:w="30" w:type="dxa"/><w:bottom w:w="30" w:type="dxa"/></w:tblCellMar></w:tblPr>
				<w:tblStylePr w:type="firstRow"><w:tblPr><w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="150" w:type="dxa"/></w:tblCellMar></w:tblPr></w:tblStylePr>
			</w:style>
		</w:styles>`;
		const next: Table = {
			type: 'table',
			id: 'header',
			style: 'Header',
			look: { firstRow: true },
			rows: [[cell('Head')], [cell('Body')]],
		};
		const padding = (source: Table, row: number) =>
			(
				at(
					at(
						adaptDocumentModel({ ...model(source), tableStyles: parseTableStyleCatalog(styles) })
							.sections,
						0,
					).blocks,
					0,
				) as LayoutTable
			).rows[row]!.cells[0]!.padding;
		expect(padding(next, 0)).toMatchObject({ top: 4, bottom: 10 });
		expect(padding(next, 1)).toMatchObject({ top: 2, bottom: 2 });
		// The table's own margins win over the region's.
		const own = { ...next, cellMargins: { top: twips(0) } };
		expect(padding(own, 0)).toMatchObject({ top: 0, bottom: 10 });
	});
	it("puts a region's tcMar above the table margins and its tblCellMar below them", () => {
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const styles = `<w:styles xmlns:w="${ns}">
			<w:style w:type="table" w:styleId="Header">
				<w:tblStylePr w:type="firstRow"><w:tblPr><w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="150" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tcPr><w:tcMar><w:bottom w:w="90" w:type="dxa"/></w:tcMar></w:tcPr></w:tblStylePr>
			</w:style>
		</w:styles>`;
		const source = (cellMargins?: Table['cellMargins']): Table => ({
			type: 'table',
			id: 'header',
			style: 'Header',
			look: { firstRow: true },
			...(cellMargins ? { cellMargins } : {}),
			rows: [[cell('Head')], [cell('Body')]],
		});
		const padding = (table: Table) =>
			(
				at(
					at(
						adaptDocumentModel({ ...model(table), tableStyles: parseTableStyleCatalog(styles) })
							.sections,
						0,
					).blocks,
					0,
				) as LayoutTable
			).rows[0]!.cells[0]!.padding;
		// tableMargins, region tblCellMar, the table's tblCellMar, row, region tcMar, cell.
		expect(padding(source())).toMatchObject({ top: 4, bottom: 6 });
		expect(padding(source({ top: twips(0), bottom: twips(0) }))).toMatchObject({
			top: 0,
			bottom: 6,
		});
	});
	it.each([
		[
			'tblCellMar',
			'<w:tblPr><w:tblCellMar><w:left w:w="600" w:type="dxa"/></w:tblCellMar></w:tblPr>',
		],
		['tcMar', '<w:tcPr><w:tcMar><w:left w:w="600" w:type="dxa"/></w:tcMar></w:tcPr>'],
	])('places a legacy table by the first cell padding a region %s gives it', (_, region) => {
		const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
		const styles = `<w:styles xmlns:w="${ns}">
				<w:style w:type="table" w:styleId="Grid"><w:tblPr><w:tblCellMar><w:left w:w="200" w:type="dxa"/></w:tblCellMar></w:tblPr>
					<w:tblStylePr w:type="firstRow">${region}</w:tblStylePr>
				</w:style>
			</w:styles>`;
		const source: Table = {
			type: 'table',
			id: 'region-left',
			style: 'Grid',
			indentTwips: signedTwips(0),
			look: { firstRow: true },
			grid: [twips(4000), twips(4000)],
			rows: [
				[cell('HeadA'), cell('HeadB')],
				[cell('BodyA'), cell('BodyB')],
			],
		};
		const { pages } = layoutDocument(
			adaptDocumentModel({ ...model(source), tableStyles: parseTableStyleCatalog(styles) }),
			measurer,
		);
		const box = at(at(at(pages, 0).columns, 0).blocks, 0) as LayoutTableBox;
		const textX = (row: number) => {
			const geometry = at(at(box.rows, row).geometry ?? [], 0);
			return (box.xPx ?? 0) + geometry.xPx + geometry.paddingLeftPx;
		};
		// Word 16, mode 14: the header text stays on the margin, the body text moves out by 20 pt.
		expect(textX(0)).toBeCloseTo(0, 5);
		expect(textX(1)).toBeCloseTo(-400 / 15, 5);
	});
	it('inherits each margin side and honors zero until the cell override is cleared', () => {
		const next = structuredClone(table);
		next.cellMargins = { top: twips(60), left: twips(150), right: twips(300) };
		const selected = next.rows[0]![0]!;
		selected.margins = { left: twips(0) };
		const padding = () =>
			(at(at(adaptDocumentModel(model(next)).sections, 0).blocks, 0) as LayoutTable).rows[0]!
				.cells[0]!.padding;
		expect(padding()).toEqual({ top: 4, left: 0, right: 20, bottom: 0 });
		delete selected.margins;
		expect(padding()).toEqual({ top: 4, left: 10, right: 20, bottom: 0 });
		selected.margins = { left: signedTwips(-8800) };
		expect(padding()?.left).toBe(0);
		delete selected.margins;
		next.cellMargins.left = signedTwips(-6160);
		expect(padding()?.left).toBe(0);
	});
	it('adapts grid positions, spans, margins, borders, shading and vertical merges', () => {
		const adapted = at(at(adaptDocumentModel(model(table)).sections, 0).blocks, 0) as LayoutTable;
		expect(adapted).toMatchObject({ widthPx: 400, alignment: 'center' });
		const first = at(adapted.rows, 0);
		const second = at(adapted.rows, 1);
		expect(at(first.cells, 0)).toMatchObject({
			xPx: 0,
			widthPx: 200,
			padding: { left: 7.2, right: 7.2 },
		});
		expect(at(first.cells, 1)).toMatchObject({ xPx: 200, widthPx: 200, shading: '#FFFF00' });
		expect(at(first.cells, 0).borders?.top).toEqual({
			widthPx: 4 / 3,
			style: 'solid',
			color: '#FF0000',
		});
		// The merged cells hide the border between them.
		expect(at(first.cells, 0).borders?.bottom).toBeUndefined();
		expect(at(second.cells, 0).borders?.top).toBeUndefined();
		expect(at(second.cells, 1)).toMatchObject({ verticalAlign: 'bottom', padding: { left: 20 } });
	});

	it('rotates the text of btLr and tbRl cells in a floating table', () => {
		const floating: Table = {
			type: 'table',
			id: 'f',
			grid: [twips(600), twips(3000)],
			floating: { horizontalAnchor: 'margin', verticalAnchor: 'margin' },
			rows: [
				[cell('Up', { textDirection: 'btLr' }), cell('Text')],
				[cell('Down', { textDirection: 'tbRl' }), cell('More')],
			],
		};
		const adapted = at(
			at(adaptDocumentModel(model(floating)).sections, 0).blocks,
			0,
		) as LayoutTable;
		expect(adapted.rows.map((row) => at(row.cells, 0).textRotation)).toEqual([270, 90]);
		const { pages } = layoutDocument(adaptDocumentModel(model(floating)), measurer);
		const box = at(at(pages, 0).columns, 0).blocks[0] as LayoutTableBox;
		expect(box.rows.map((row) => at(row.geometry ?? [], 0).textRotation?.degrees)).toEqual([
			270, 90,
		]);
	});

	it('centers the table in its column and positions cells on the grid', () => {
		const result = layoutDocument(adaptDocumentModel(model(table)), measurer);
		const box = at(at(at(result.pages, 0).columns, 0).blocks, 0) as LayoutTableBox;
		// The 624px content column (816 − 2 × 96) centers the 400px table, widened by half of its
		// left and right borders (4/3 px each) the way every fully bordered table is.
		expect(box.xPx).toBeCloseTo(112 - 2 / 3, 6);
		expect(at(box.rows, 0).geometry?.map((g) => [g.xPx, g.widthPx])).toEqual([
			[0, 200],
			// The last cell also takes the right border that the table now reserves.
			[200, 200 + 4 / 3],
		]);
		const text = at(at(at(box.rows, 1).cells, 1), 0);
		expect(at(at(text.lines, 0).fragments, 0).xPx).toBe(0);
		expect(at(box.rows, 1).geometry?.[1]).toMatchObject({
			// 20 px margin plus half of the 4/3 px left border, which the reserved layout insets.
			paddingLeftPx: 20 + 2 / 3,
			verticalAlign: 'bottom',
		});
	});
});

describe('table rows in Print Layout', () => {
	it('reserves the largest top and bottom cell margins around the minimum row height', () => {
		const table: Table = {
			type: 'table',
			id: 'minimum-height',
			grid: [twips(2400), twips(2400)],
			rowProperties: [{ heightTwips: twips(800) }],
			rows: [
				[
					cell('Alpha', { margins: { top: twips(60) }, verticalAlign: 'center' }),
					cell('Beta', { margins: { bottom: twips(80) }, verticalAlign: 'center' }),
				],
			],
		};
		const { pages } = layoutDocument(adaptDocumentModel(model(table)), measurer);
		const box = at(at(at(pages, 0).columns, 0).blocks, 0) as LayoutTableBox;
		const row = at(box.rows, 0);
		// Word uses 47 pt when the largest margins are 3 pt and 4 pt around the 40 pt minimum.
		expect(row.heightPx * 0.75).toBeCloseTo(47, 5);
		expect(row.cells.map((paragraphs) => at(paragraphs, 0).yPx)).toEqual([4, 4]);
	});

	it('applies row heights, table cell margins and repeats header rows on the next page', () => {
		const rows = Array.from({ length: 40 }, (_, index) => [cell(`r${index}`)]);
		const tall: Table = {
			type: 'table',
			id: 'tall',
			grid: [twips(3000)],
			cellMargins: { left: twips(0), right: twips(0) },
			rowProperties: [
				{ header: true, heightTwips: twips(600), heightRule: 'exact' },
				{ heightTwips: twips(900) },
			],
			rows,
		};
		const result = layoutDocument(adaptDocumentModel(model(tall)), measurer);
		const first = at(at(at(result.pages, 0).columns, 0).blocks, 0) as LayoutTableBox;
		// Exact 600 twips = 40px; at-least 900 twips = 60px (more than one 20px line).
		expect(first.rows.slice(0, 2).map((row) => row.heightPx)).toEqual([40, 60]);
		expect(at(first.rows, 0).geometry?.[0]?.paddingLeftPx).toBe(0);
		const next = at(at(at(result.pages, 1).columns, 0).blocks, 0) as LayoutTableBox;
		expect(next.rows[0]).toMatchObject({ repeated: true, heightPx: 40 });
	});

	it.each([
		[15, 1],
		[14, 0],
		[12, 0],
		[undefined, 0],
	])(
		'in compatibility mode %s starts a long all-header table on page %i',
		(compatibilityMode, page) => {
			// Word 16 moves a table whose rows are all header rows to the next page in mode 15 only;
			// before it, the table starts where it stands and splits like any other table.
			const allHeader: Table = {
				type: 'table',
				id: 'all-header',
				grid: [twips(3000)],
				rowProperties: Array.from({ length: 80 }, () => ({ header: true })),
				rows: Array.from({ length: 80 }, (_, index) => [cell(`r${index}`)]),
			};
			const document = {
				...createDocument(),
				...(compatibilityMode ? { compatibilityMode } : {}),
				blocks: [
					{ type: 'paragraph' as const, id: 'before', runs: [{ text: 'Before' }] },
					allHeader,
				],
			};
			const { pages } = layoutDocument(adaptDocumentModel(document), measurer);
			const first = pages.findIndex((entry) =>
				entry.columns[0]?.blocks.some((block) => block.kind === 'table'),
			);
			expect(first).toBe(page);
		},
	);
});
