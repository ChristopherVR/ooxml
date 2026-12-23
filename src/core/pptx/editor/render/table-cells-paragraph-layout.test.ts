/**
 * Spacing and indents of table cells: the model, the markup it is kept in step with, and what a
 * save writes and a load reads back.
 */
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';

import { PresentationBuilder } from '../../core/builders/sdk/PresentationBuilder';
import { PptxHandler } from '../../core/PptxHandler';
import type { PptxElement, TablePptxElement, XmlObject } from '../../core/types';
import {
	writeCellParagraphLayout,
	withParagraphLayoutXml,
} from '../../core/core/runtime/table-cell-paragraph-xml';
import { setTableElementCellSegments, tableCellSegments } from './table-cell-rich-text';
import { tableCellSourceXml } from './table-cell-source';
import { applyTableCellsParagraphLayout } from './table-cells-text-style';

const box = { x: 0, y: 0, width: 300, height: 100 };
type Edit = (table: TablePptxElement) => TablePptxElement;

const edited = (elements: PptxElement[], edit: Edit): PptxElement[] =>
	elements.map((element) => (element.type === 'table' ? edit(element) : element));

/** A deck with a 2 x 2 table made in code (it has no markup yet), changed by `edit`. */
async function newDeck(edit: Edit): Promise<Uint8Array> {
	const { handler, createSlide } = await PresentationBuilder.create();
	const slide = createSlide('Blank');
	slide.addTable(
		{
			rows: [
				{ cells: [{ text: 'a\nb' }, { text: 'c' }] },
				{ cells: [{ text: 'd' }, { text: '' }] },
			],
		},
		box,
	);
	const built = slide.build();
	return handler.save([{ ...built, elements: edited(built.elements, edit) }]);
}

/** Loads `bytes`, changes the table and saves; with the markup and the paragraphs read back. */
async function saved(bytes: Uint8Array, edit: Edit) {
	const handler = new PptxHandler();
	const { slides } = await handler.load(bytes);
	const next = await handler.save(
		slides.map((slide) => ({ ...slide, elements: edited(slide.elements, edit) })),
	);
	const raw = await (await JSZip.loadAsync(next)).file('ppt/slides/slide1.xml')!.async('string');
	const table = (await new PptxHandler().load(next)).slides[0]!.elements.find(
		(element): element is TablePptxElement => element.type === 'table',
	)!;
	return {
		bytes: next,
		xml: raw.replace(/<([\w:]+)([^<>]*)><\/\1>/gu, '<$1$2/>'),
		cells: table.tableData!.rows.flatMap((row) => row.cells.map((cell) => cell.paragraphs)),
	};
}

const FIRST = [{ row: 0, col: 0 }];
const same: Edit = (table) => table;

describe('spacing and indents of table cells', () => {
	it('saves those of a table that has no markup yet, on every paragraph of the cell', async () => {
		const bytes = await newDeck((table) =>
			applyTableCellsParagraphLayout(table, FIRST, {
				paragraphMarginLeft: 24,
				paragraphIndent: -24,
				paragraphSpacingBefore: 8,
				lineSpacing: 1.5,
			}),
		);
		const { xml, cells } = await saved(bytes, same);
		expect(
			xml.split(
				'<a:pPr marL="228600" indent="-228600"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc>' +
					'<a:spcBef><a:spcPts val="600"/></a:spcBef></a:pPr>',
			),
		).toHaveLength(3);
		const layout = {
			paragraphMarginLeft: 24,
			paragraphIndent: -24,
			paragraphSpacingBefore: 8,
			lineSpacing: 1.5,
		};
		expect(cells.slice(0, 3)).toEqual([[layout, layout], undefined, undefined]);
	});

	it('changes every cell of a loaded table without a selection, and takes values off', async () => {
		const start = await newDeck((table) =>
			applyTableCellsParagraphLayout(table, FIRST, { paragraphMarginLeft: 24, lineSpacing: 2 }),
		);
		const exact = await saved(start, (table) =>
			applyTableCellsParagraphLayout(table, undefined, {
				lineSpacingExactPt: 20,
				lineSpacing: undefined,
			}),
		);
		expect(exact.xml.match(/<a:lnSpc><a:spcPts val="2000"\/><\/a:lnSpc>/gu)).toHaveLength(5);
		expect(exact.xml).not.toContain('a:spcPct');
		expect(exact.cells[0]![1]).toEqual({ paragraphMarginLeft: 24, lineSpacingExactPt: 20 });
		const cleared = await saved(exact.bytes, (table) =>
			applyTableCellsParagraphLayout(table, FIRST, {
				paragraphMarginLeft: undefined,
				lineSpacingExactPt: undefined,
			}),
		);
		expect(cleared.xml).not.toContain('marL="228600"');
		expect(cleared.cells.slice(0, 2)).toEqual([undefined, [{ lineSpacingExactPt: 20 }]]);
	});

	it('saves the direction of the cells, also of an empty one, and takes it off', async () => {
		const start = await newDeck((table) =>
			applyTableCellsParagraphLayout(table, [...FIRST, { row: 1, col: 1 }], { rtl: true }),
		);
		const loaded = await saved(start, same);
		expect(loaded.xml.match(/<a:pPr rtl="1"\/>/gu)).toHaveLength(3);
		// The model of an empty cell holds no paragraph when it is read; its markup does.
		expect(loaded.cells[0]).toEqual([{ rtl: true }, { rtl: true }]);
		const typed = await saved(start, (table) =>
			setTableElementCellSegments(
				table,
				1,
				1,
				tableCellSegments(table.tableData!.rows[1]!.cells[1]!, tableCellSourceXml(table, 1, 1)).map(
					(segment) => ({ ...segment, text: 'typed' }),
				),
			),
		);
		expect(typed.cells[3]).toEqual([{ rtl: true }]);
		const left = await saved(start, (table) =>
			applyTableCellsParagraphLayout(table, FIRST, { rtl: false }),
		);
		expect(left.cells[0]).toEqual([{ rtl: false }, { rtl: false }]);
		const cleared = await saved(start, (table) =>
			applyTableCellsParagraphLayout(table, undefined, { rtl: undefined }),
		);
		expect(cleared.xml).not.toContain('rtl=');
	});

	it('keeps them on a cell whose text was edited in place', async () => {
		const { cells, xml } = await saved(await newDeck(same), (table) => {
			const segments = tableCellSegments(
				table.tableData!.rows[0]!.cells[1]!,
				tableCellSourceXml(table, 0, 1),
			);
			segments.push({ text: ' more', style: { bold: true } });
			return applyTableCellsParagraphLayout(
				setTableElementCellSegments(table, 0, 1, segments),
				[{ row: 0, col: 1 }],
				{ paragraphMarginLeft: 10 },
			);
		});
		expect(xml).toContain('<a:pPr marL="95250"/>');
		expect(xml).toContain('<a:t> more</a:t>');
		expect(cells[1]).toEqual([{ paragraphMarginLeft: 10 }]);
	});

	it('leaves the given table as it was', () => {
		const rawXml = {
			'a:graphic': {
				'a:graphicData': { 'a:tbl': { 'a:tr': { 'a:tc': { 'a:txBody': { 'a:p': '' } } } } },
			},
		} as XmlObject;
		const before = structuredClone(rawXml);
		const table = {
			...box,
			id: 't',
			type: 'table',
			rawXml,
			tableData: { columnWidths: [1], rows: [{ cells: [{ text: '' }] }] },
		} as unknown as TablePptxElement;
		const next = applyTableCellsParagraphLayout(table, undefined, { paragraphSpacingAfter: 4 });
		expect(rawXml).toEqual(before);
		expect(JSON.stringify(next.rawXml)).toContain('"a:spcAft":{"a:spcPts":{"@_val":"300"}}');
		expect(next.tableData!.rows[0]!.cells[0]!.paragraphs).toEqual([{ paragraphSpacingAfter: 4 }]);
	});
});

describe('the paragraph properties of a cell', () => {
	it('keeps what it does not change, in the order of the schema', () => {
		const source = { '@_algn': 'ctr', 'a:buNone': '', 'a:extLst': { 'a:ext': '' } } as XmlObject;
		const next = withParagraphLayoutXml(source, {
			paragraphSpacingAfter: 4,
			paragraphSpacingBefore: 8,
			lineSpacing: 1,
		});
		expect(next['@_algn']).toBe('ctr');
		expect(Object.keys(next).filter((key) => key.startsWith('a:'))).toEqual([
			'a:lnSpc',
			'a:spcBef',
			'a:spcAft',
			'a:buNone',
			'a:extLst',
		]);
	});

	it('stays within what the schema allows and ignores what is no number', () => {
		const next = withParagraphLayoutXml('', {
			paragraphMarginLeft: -5,
			paragraphIndent: -1e12,
			paragraphSpacingBefore: 1e9,
			paragraphSpacingAfter: Number.NaN,
			lineSpacingExactPt: '12' as unknown as number,
			rtl: 'yes' as unknown as boolean,
		});
		expect(next).toEqual({
			'@_marL': '0',
			'@_indent': '-51206400',
			'a:spcBef': { 'a:spcPts': { '@_val': '158400' } },
		});
	});

	it('takes off only the kind of line spacing it has', () => {
		const multiple = { 'a:lnSpc': { 'a:spcPct': { '@_val': '150000' } } } as XmlObject;
		expect(withParagraphLayoutXml(multiple, { lineSpacingExactPt: undefined })).toEqual(multiple);
		expect(withParagraphLayoutXml(multiple, { lineSpacing: undefined })).toEqual({});
	});

	it('adds what the markup lacks on save, and leaves spacing given as a share of the line', () => {
		const pPr = { '@_marL': '9525', 'a:spcBef': { 'a:spcPct': { '@_val': '20000' } } };
		const cell = { 'a:txBody': { 'a:p': { 'a:pPr': pPr } } } as XmlObject;
		writeCellParagraphLayout(cell, [{ paragraphMarginLeft: 1, paragraphSpacingBefore: 6 }]);
		expect((cell['a:txBody'] as XmlObject)['a:p']).toEqual({ 'a:pPr': pPr });
		writeCellParagraphLayout(cell, [{ paragraphMarginLeft: 2, paragraphSpacingAfter: 4 }]);
		expect((cell['a:txBody'] as XmlObject)['a:p']).toEqual({
			'a:pPr': { ...pPr, '@_marL': '19050', 'a:spcAft': { 'a:spcPts': { '@_val': '300' } } },
		});
	});
});
