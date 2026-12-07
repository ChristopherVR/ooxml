import { describe, expect, it } from 'vitest';
import { createDocument, type Table } from '../index';
import { parseTable } from '../block-parser';
import { fixedTableGrid } from '../fixed-grid';
import { parseTableStyleCatalog } from '../index';
import { parseXml } from '../xml';
import { adaptDocumentModel } from './adapter';
import { layoutDocumentModel } from './layout';
import type { LayoutTable } from './input';
import type { TextMeasurer } from './measure';
import type { LayoutTableBox } from './result';
import { collectDocxWebfontRuns } from './webfont-runs';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer: TextMeasurer = {
	widthOf: (text, font) => text.length * font.sizePx * 0.6,
	lineHeightOf: (font) => font.sizePx * 1.2,
};

/** Two rows on a 1000/2000/1000 twip grid; the second leaves its first and last columns empty. */
function table(layout: 'fixed' | 'autofit'): Table {
	const cell = (text: string, width: number, span = 1) =>
		`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
	const xml = `<w:tbl xmlns:w="${ns}"><w:tblPr><w:tblW w:w="4000" w:type="dxa"/>${
		layout === 'fixed' ? '<w:tblLayout w:type="fixed"/>' : ''
	}</w:tblPr><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="2000"/><w:gridCol w:w="1000"/></w:tblGrid>
		<w:tr>${cell('A', 4000, 3)}</w:tr>
		<w:tr><w:trPr><w:gridBefore w:val="1"/><w:gridAfter w:val="1"/><w:wBefore w:w="1000" w:type="dxa"/><w:wAfter w:w="1000" w:type="dxa"/></w:trPr>${cell('B', 2000)}</w:tr>
	</w:tbl>`;
	return parseTable(parseXml(xml).documentElement, 't') as Table;
}

describe('rows with w:gridBefore', () => {
	it('starts the first cell after the columns the row leaves empty', () => {
		const adapted = adaptDocumentModel({ ...createDocument(), blocks: [table('fixed')] })
			.sections[0]!.blocks[0] as LayoutTable;
		expect(adapted.rows[1]!.cells[0]).toMatchObject({ xPx: 1000 / 15, widthPx: 2000 / 15 });
	});

	it('keeps a full-width heading in its cell when only the header omits the leading grid column', () => {
		const cell = (text: string, width: number, span = 1, merge = '') =>
			`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/><w:gridSpan w:val="${span}"/>${merge}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
		const header = (title: string, merge: string) =>
			`<w:tr><w:trPr><w:gridBefore w:val="1"/><w:wBefore w:w="15" w:type="dxa"/></w:trPr>${cell('', 2578, 1, merge)}${cell(title, 6032)}${cell('', 2661, 2, merge)}</w:tr>`;
		const source = parseTable(
			parseXml(`<w:tbl xmlns:w="${ns}"><w:tblPr><w:bidiVisual/><w:tblW w:w="11286" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
				<w:tblGrid>${[15, 2578, 6032, 2625, 36].map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>
				${header('A heading that needs the full central column', '<w:vMerge w:val="restart"/>')}
				${header('Year', '<w:vMerge/>')}
				<w:tr><w:trPr><w:gridAfter w:val="1"/><w:wAfter w:w="36" w:type="dxa"/></w:trPr>${cell('Body', 11250, 4)}</w:tr>
			</w:tbl>`).documentElement,
			't',
		) as Table;
		expect(fixedTableGrid(source)).toEqual([15, 2578, 6032, 2625, 36]);
		const adapted = adaptDocumentModel({ ...createDocument(), blocks: [source] }).sections[0]!
			.blocks[0] as LayoutTable;
		expect(adapted.rows[0]!.cells[1]!.widthPx).toBeCloseTo(6032 / 15);
		expect(adapted.rows[1]!.cells[1]!.widthPx).toBeCloseTo(6032 / 15);
		expect(adapted.rows[2]!.cells[0]!.widthPx).toBeCloseTo(11250 / 15);
	});

	it('keeps the empty columns in an AutoFit table', () => {
		const { pages } = layoutDocumentModel(
			{ ...createDocument(), blocks: [table('autofit')] },
			measurer,
		);
		const box = pages[0]!.columns[0]!.blocks.find(
			(block): block is LayoutTableBox => block.kind === 'table',
		)!;
		const cell = box.rows[1]!.geometry![0]!;
		expect(cell.xPx).toBeCloseTo(1000 / 15, 4);
		expect(cell.widthPx).toBeCloseTo(2000 / 15, 4);
	});

	it('gives the web font scan the columns layout finds, gridAfter and the declared grid included', () => {
		const styles = parseTableStyleCatalog(`<w:styles xmlns:w="${ns}">
			<w:style w:type="table" w:styleId="Grid"><w:tblStylePr w:type="lastCol"><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/></w:rPr></w:tblStylePr></w:style>
		</w:styles>`);
		const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
		const source = parseTable(
			parseXml(`<w:tbl xmlns:w="${ns}"><w:tblPr><w:tblStyle w:val="Grid"/><w:tblLook w:lastColumn="1"/></w:tblPr>
				<w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>
				<w:tr><w:trPr><w:gridAfter w:val="2"/></w:trPr>${cell('First')}${cell('Second')}</w:tr>
				<w:tr><w:trPr><w:gridBefore w:val="2"/><w:gridAfter w:val="1"/></w:trPr>${cell('Third')}</w:tr>
			</w:tbl>`).documentElement,
			't',
		) as Table;
		const model = { ...createDocument(), blocks: [source], tableStyles: styles };
		const adapted = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutTable;
		const drawn = adapted.rows[1]!.cells[0]!.paragraphs[0]!.runs[0]!.fontFamily ?? 'Calibri';
		const scanned = collectDocxWebfontRuns(model).find((run) => run.text === 'Third')?.family;
		// The third grid column is not the last one, in either path.
		expect(drawn).not.toBe('Arial');
		expect(scanned).toBe(drawn);
	});
});
