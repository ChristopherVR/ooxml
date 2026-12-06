import { describe, expect, it } from 'vitest';
import { createDocument, type DocumentModel, type Table } from './index';
import { adaptDocumentModel } from './layout/adapter';
import type { LayoutTable } from './layout/input';
import { parseTableStyleCatalog } from './table-styles';
import { bandingTableLook, resolveTableStyleFormatting } from './resolve-table';
import { twips } from './index';

const ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const shd = (fill: string) => `<w:tcPr><w:shd w:val="clear" w:fill="${fill}"/></w:tcPr>`;
/** Word bands only with a band size in the style chain, as its built-in styles all give. */
const BANDS =
	'<w:tblPr><w:tblStyleRowBandSize w:val="1"/><w:tblStyleColBandSize w:val="1"/></w:tblPr>';
/** Word's own PDFs of these tables are the reference: see `bandingTableLook`. */
const catalog = (extra: string, bands = 'Vert') =>
	parseTableStyleCatalog(
		`<w:styles xmlns:w="${ns}">
		<w:style w:type="table" w:styleId="Base"><w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>
		<w:style w:type="table" w:styleId="Grid">${extra}${BANDS}
			<w:tblStylePr w:type="band1${bands}">${shd('D9F2D0')}</w:tblStylePr>
		</w:style></w:styles>`,
	);
const columnLook = { firstColumn: true, noHBand: true } as const;
const rowLook = { firstRow: true, noVBand: true } as const;
const fills = (styles: ReturnType<typeof catalog>, look: object, rows = false) =>
	[0, 1, 2, 3].map(
		(index) =>
			resolveTableStyleFormatting(
				'Grid',
				styles,
				look,
				rows ? index : 0,
				rows ? 4 : 1,
				rows ? 0 : index,
				rows ? 1 : 4,
			).shadingFill ?? '',
	);

describe('banding around a first row or column the style does not format', () => {
	it('bands from column 1 when the style has no first-column formatting', () => {
		expect(fills(catalog(''), columnLook)).toEqual(['#D9F2D0', '', '#D9F2D0', '']);
	});

	it('leaves the first column out of the bands when the style formats it', () => {
		const own = catalog(`<w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr>`);
		expect(fills(own, columnLook)).toEqual(['', '#D9F2D0', '', '#D9F2D0']);
		const inherited = catalog('<w:basedOn w:val="Base"/>');
		expect(fills(inherited, columnLook)).toEqual(['', '#D9F2D0', '', '#D9F2D0']);
	});

	it('treats an empty first-column region as no formatting', () => {
		const empty = catalog('<w:tblStylePr w:type="firstCol"><w:tblPr/><w:tcPr/></w:tblStylePr>');
		expect(fills(empty, columnLook)).toEqual(['#D9F2D0', '', '#D9F2D0', '']);
	});

	it('applies the same rule to a first row', () => {
		expect(fills(catalog('', 'Horz'), rowLook, true)).toEqual(['#D9F2D0', '', '#D9F2D0', '']);
		const own = catalog(
			`<w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr>`,
			'Horz',
		);
		expect(fills(own, rowLook, true)).toEqual(['', '#D9F2D0', '', '#D9F2D0']);
	});

	it('returns the same look when nothing changes', () => {
		const look = { firstColumn: true };
		const own = catalog(`<w:tblStylePr w:type="firstCol"><w:rPr><w:b/></w:rPr></w:tblStylePr>`);
		expect(bandingTableLook(look, 'Grid', own)).toBe(look);
		expect(bandingTableLook(look, 'Missing', own)).toBe(look);
	});

	it('shades the laid-out cells the same way', () => {
		const cell = (text: string) => ({
			paragraphs: [{ type: 'paragraph' as const, id: `c-${text}`, runs: [{ text }] }],
		});
		const table: Table = {
			type: 'table',
			id: 't',
			style: 'Grid',
			look: { firstColumn: true, noHBand: true, noVBand: false },
			grid: [twips(1500), twips(1500), twips(1500), twips(1500)],
			rows: [[cell('a'), cell('b'), cell('c'), cell('d')]],
		};
		const model: DocumentModel = {
			...createDocument(),
			blocks: [table],
			tableStyles: catalog(''),
		};
		const laid = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutTable;
		expect(laid.rows[0]!.cells.map((cell) => cell.shading ?? '')).toEqual([
			'#D9F2D0',
			'',
			'#D9F2D0',
			'',
		]);
	});
});
