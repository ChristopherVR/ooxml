// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Which tables the structure editors may restructure without losing XML they cannot rebuild.
import { flatCells, flatRows } from './parse-content-control';
import { children, first, getW, isElement, named, type XmlElement } from './xml';

const only = (parent: XmlElement, allowed: string[]): boolean =>
	Array.from(parent.childNodes)
		.filter(isElement)
		.every((node) => allowed.some((name) => named(node, name)));

/** Paragraph content the editors can move, copy or drop whole: plain runs with no hidden inline XML. */
export function plainParagraphs(cell: XmlElement): boolean {
	for (const paragraph of children(cell, 'p')) {
		if (!only(paragraph, ['pPr', 'r'])) return false;
		for (const run of children(paragraph, 'r'))
			if (!only(run, ['rPr', 't', 'tab', 'br', 'cr', 'noBreakHyphen'])) return false;
	}
	return true;
}

/** Structural edits on rectangular tables: no merges, nested tables or row offsets. */
export function canEditTableStructure(table: XmlElement): boolean {
	if (!only(table, ['tblPr', 'tblGrid', 'tr'])) return false;
	const grid = first(table, 'tblGrid');
	if (grid && !only(grid, ['gridCol'])) return false;
	const rows = children(table, 'tr');
	const [firstRow] = rows;
	if (!firstRow) return false;
	const width = children(firstRow, 'tc').length;
	if (!width) return false;
	if (grid && children(grid, 'gridCol').length !== width) return false;
	for (const row of rows) {
		// Row-level table property exceptions (w:tblPrEx, which Word writes) stay on their row.
		if (!only(row, ['tblPrEx', 'trPr', 'tc']) || children(row, 'tc').length !== width) return false;
		const rowProps = first(row, 'trPr');
		if (rowProps && ['gridBefore', 'gridAfter', 'trPrChange'].some((key) => first(rowProps, key)))
			return false;
		for (const cell of children(row, 'tc')) {
			if (!only(cell, ['tcPr', 'p']) || !children(cell, 'p').length) return false;
			const props = first(cell, 'tcPr');
			if (props && ['gridSpan', 'vMerge', 'hMerge', 'tcPrChange'].some((key) => first(props, key)))
				return false;
			if (!plainParagraphs(cell)) return false;
		}
	}
	return true;
}

/**
 * Range markers Word writes between rows, between cells and between a cell's paragraphs
 * (EG_RangeMarkupElements and proofing marks). They mark positions, so a structure edit keeps them
 * where they are and moves the bookmark ends of a deleted row or cell to its neighbour.
 */
const RANGE_MARKERS = [
	'bookmarkStart',
	'bookmarkEnd',
	'commentRangeStart',
	'commentRangeEnd',
	'permStart',
	'permEnd',
	'proofErr',
];

/** `w:sdt` children of a row-, cell- or block-level control, with `held` as what its content may hold. */
function controlHolds(sdt: XmlElement, held: string[]): boolean {
	if (!only(sdt, ['sdtPr', 'sdtEndPr', 'sdtContent', ...RANGE_MARKERS])) return false;
	const content = first(sdt, 'sdtContent');
	if (!content || !only(content, [...held, 'sdt', ...RANGE_MARKERS])) return false;
	return children(content, 'sdt').every((inner) => controlHolds(inner, held));
}

/** Grid offsets the merge-aware editors cannot lay out yet: a row that starts or ends short. */
function rowOffset(props: XmlElement | undefined): boolean {
	return ['gridBefore', 'gridAfter'].some((key) => {
		const value = first(props, key);
		return value !== undefined && (getW(value, 'val') ?? '0') !== '0';
	});
}

function cellAccepted(cell: XmlElement): boolean {
	if (!only(cell, ['tcPr', 'p', 'tbl', 'sdt', ...RANGE_MARKERS])) return false;
	const props = first(cell, 'tcPr');
	// A legacy horizontal merge and a tracked change of a vertical merge are not modelled.
	if (props && ['hMerge', 'cellMerge'].some((key) => first(props, key))) return false;
	const controls = children(cell, 'sdt');
	// A cell holding a table keeps its blocks in order only when no control wraps any of them.
	if (controls.length && children(cell, 'tbl').length) return false;
	if (!controls.every((sdt) => controlHolds(sdt, ['p']))) return false;
	return children(cell, 'p').length > 0 || controls.length > 0;
}

/**
 * Tables the merge-aware structure editors accept: any mix of `gridSpan`, `vMerge`, nested tables,
 * any paragraph content (fields, hyperlinks, bookmarks, equations, pictures, tracked text),
 * content controls around rows, cells and a cell's paragraphs, row exceptions (`w:tblPrEx`) and
 * tracked row and cell changes. Not yet: rows with `gridBefore` or `gridAfter`, legacy `hMerge`,
 * tracked merges (`cellMerge`) and `w:customXml` around rows or cells. The caller still checks that
 * the cells tile the grid (`tableGrid`).
 */
export function canRestructureTable(table: XmlElement): boolean {
	if (!only(table, ['tblPr', 'tblGrid', 'tr', 'sdt', ...RANGE_MARKERS])) return false;
	const grid = first(table, 'tblGrid');
	if (!grid || !only(grid, ['gridCol'])) return false;
	if (!children(table, 'sdt').every((sdt) => controlHolds(sdt, ['tr']))) return false;
	const rows = flatRows(table).map((entry) => entry.element);
	if (!rows.length) return false;
	for (const row of rows) {
		if (!only(row, ['tblPrEx', 'trPr', 'tc', 'sdt', ...RANGE_MARKERS])) return false;
		if (!children(row, 'sdt').every((sdt) => controlHolds(sdt, ['tc']))) return false;
		if (rowOffset(first(row, 'trPr'))) return false;
		const cells = flatCells(row).map((entry) => entry.element);
		if (!cells.length || !cells.every(cellAccepted)) return false;
	}
	return true;
}
