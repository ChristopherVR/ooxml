/**
 * A table two people changed at once, one of them its merged cells, saves as a valid grid: every
 * row has a cell for each `a:gridCol`, and `gridSpan`/`rowSpan` cover exactly the cells marked
 * `hMerge`/`vMerge`.
 */
import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

import JSZip from 'jszip';
import { expect, it } from 'vitest';

import { REMOTE_EDIT_DROPPED } from '../../editor/render/collaboration-remote-values';
import { spansFit } from '../../editor/render/collaboration-table-spans';
import { rebaseSlides } from '../../editor/render/collaboration-rebase';
import { mergeCells } from '../../editor/render/table-merge';
import type { PptxSlide, PptxTableData } from '../../index';
import { PptxHandler } from '../../index';

const fixture = fileURLToPath(new URL('../fixtures/table-paragraph-layout.pptx', import.meta.url));
const NS =
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const cell = (text: string) =>
	`<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
const TABLE = `<a:tbl><a:tblPr/><a:tblGrid>${'<a:gridCol w="1524000"/>'.repeat(3)}</a:tblGrid>${[
	1, 2, 3,
]
	.map(
		(row) => `<a:tr h="370840">${['A', 'B', 'C'].map((name) => cell(row + name)).join('')}</a:tr>`,
	)
	.join('')}</a:tbl>`;
const SLIDE = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table 1"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="1112520"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${TABLE}</a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;

type Change = (table: PptxTableData) => PptxTableData;
const merge =
	(...cells: [number, number][]): Change =>
	(table) =>
		mergeCells(
			cells.map(([row, col]) => ({ row, col })),
			table,
		);
const addColumn =
	(at: number): Change =>
	(table) => ({
		...table,
		columnWidths: Array.from({ length: 4 }, () => 0.25),
		rows: table.rows.map((row) => ({
			...row,
			cells: [...row.cells.slice(0, at), { text: 'N' }, ...row.cells.slice(at)],
		})),
	});
const addRow =
	(at: number): Change =>
	(table) => ({
		...table,
		rows: [
			...table.rows.slice(0, at),
			{ ...table.rows[0]!, cells: ['n', 'n', 'n'].map((text) => ({ text })) },
			...table.rows.slice(at),
		],
	});
const removeRow =
	(at: number): Change =>
	(table) => ({ ...table, rows: table.rows.filter((_, index) => index !== at) });

const across = merge([1, 0], [1, 1]);
const down = merge([1, 0], [2, 0]);
const block = merge([1, 0], [1, 1], [2, 0], [2, 1]);

it.each<[string, Change, Change]>([
	['two cells across, a column between them', across, addColumn(1)],
	['two cells across, a column beside them', across, addColumn(2)],
	['two cells down, a row between them', down, addRow(2)],
	['two cells down, a row above them', down, addRow(1)],
	['two cells down, their first row gone', down, removeRow(1)],
	['a block, a column in it', block, addColumn(1)],
	['a block, a row in it', block, addRow(2)],
	['a block, a row above it', block, addRow(1)],
])('saves valid spans: %s', async (name, one, other) => {
	const zip = await JSZip.loadAsync(readFileSync(fixture));
	zip.file('ppt/slides/slide1.xml', SLIDE);
	const bytes = await zip.generateAsync({ type: 'arraybuffer' });
	for (const [mine, theirs] of [
		[one, other],
		[other, one],
	] as const) {
		const handler = new PptxHandler();
		const { slides } = await handler.load(bytes);
		const change = (by: Change): PptxSlide[] =>
			structuredClone(slides).map((slide) => ({
				...slide,
				isDirty: true,
				elements: slide.elements.map((element) =>
					element.type === 'table' && element.tableData
						? { ...element, tableData: by(element.tableData) }
						: element,
				),
			}));
		const merged = rebaseSlides(slides, change(mine), change(theirs));
		const saved = await handler.save(merged);
		const xml = await (await JSZip.loadAsync(saved)).file('ppt/slides/slide1.xml')!.async('string');
		const columns = [...xml.matchAll(/<a:gridCol\b/gu)].length;
		const rows = [...xml.matchAll(/<a:tr\b[^>]*>([\s\S]*?)<\/a:tr>/gu)].map(([, row]) => ({
			cells: [...row!.matchAll(/<a:tc\b([^>]*)>([\s\S]*?)<\/a:tc>/gu)].map(
				([, attributes, body]) => {
					const numberOf = (name: string): number =>
						Number(new RegExp(`\\b${name}="(\\d+)"`, 'u').exec(attributes!)?.[1] ?? 0);
					return {
						gridSpan: numberOf('gridSpan'),
						rowSpan: numberOf('rowSpan'),
						hMerge: numberOf('hMerge') === 1,
						vMerge: numberOf('vMerge') === 1,
						text: [...body!.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map(([, text]) => text).join(''),
					};
				},
			),
		}));
		expect(rows.length).toBeGreaterThan(1);
		expect(rows.every((row) => row.cells.length === columns)).toBeTruthy();
		expect(spansFit(rows)).toBeTruthy();
		const text = rows.flatMap((row) => row.cells.map((item) => item.text)).join(' ');
		const isMerged = xml.includes('Span=');
		if (name.includes('gone') && !isMerged) {
			// The shared table stays, without the row, and a notice says that the merge was left out.
			expect(text).not.toMatch(/2A/u);
			expect(merged[0]!.warnings).toMatchObject([{ code: REMOTE_EDIT_DROPPED }]);
		} else if (mine === one || isMerged) {
			// The cells one of them merged still say what they said.
			expect(text).toMatch(/2A/u);
		}
	}
});
