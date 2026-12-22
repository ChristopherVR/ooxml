// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Which tables the structure editors may restructure without losing XML they cannot rebuild.
import { flatCells, flatRows } from './parse-content-control';
import { children, first, isElement, named, type XmlElement } from './xml';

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

/**
 * A `w:sdt` or `w:customXml` around rows, cells or a cell's paragraphs, with `held` as what it
 * may hold (through more such wrappers).
 */
function wrapperHolds(wrapper: XmlElement, held: string[]): boolean {
	const inner = [...held, 'sdt', 'customXml', ...RANGE_MARKERS];
	let content: XmlElement | undefined = wrapper;
	if (named(wrapper, 'sdt')) {
		if (!only(wrapper, ['sdtPr', 'sdtEndPr', 'sdtContent', ...RANGE_MARKERS])) return false;
		content = first(wrapper, 'sdtContent');
		if (!content || !only(content, inner)) return false;
	} else if (!only(wrapper, ['customXmlPr', ...inner])) return false;
	return [...children(content, 'sdt'), ...children(content, 'customXml')].every((child) =>
		wrapperHolds(child, held),
	);
}

const wrappersHold = (parent: XmlElement, held: string[]): boolean =>
	[...children(parent, 'sdt'), ...children(parent, 'customXml')].every((wrapper) =>
		wrapperHolds(wrapper, held),
	);

function cellAccepted(cell: XmlElement): boolean {
	if (!only(cell, ['tcPr', 'p', 'tbl', 'sdt', ...RANGE_MARKERS])) return false;
	const props = first(cell, 'tcPr');
	// A tracked change of a vertical merge is not modelled (a legacy hMerge is read as gridSpan).
	if (props && first(props, 'cellMerge')) return false;
	const controls = children(cell, 'sdt');
	// A cell holding a table keeps its blocks in order only when no control wraps any of them.
	if (controls.length && children(cell, 'tbl').length) return false;
	if (!controls.every((sdt) => wrapperHolds(sdt, ['p']))) return false;
	return children(cell, 'p').length > 0 || controls.length > 0;
}

/**
 * Tables the merge-aware structure editors accept: any mix of `gridSpan`, `vMerge`, legacy
 * `hMerge` (read and written as `gridSpan`), nested tables, rows short of the grid (`gridBefore`,
 * `gridAfter`), any paragraph content (fields, hyperlinks, bookmarks, equations, pictures, tracked
 * text), content controls and custom XML around rows, cells and a cell's paragraphs, row
 * exceptions (`w:tblPrEx`) and tracked grid, row and cell changes. Not yet: tracked merges
 * (`cellMerge`). The caller still checks that the cells fit the grid (`tableGrid`).
 */
export function canRestructureTable(table: XmlElement): boolean {
	if (!only(table, ['tblPr', 'tblGrid', 'tr', 'sdt', 'customXml', ...RANGE_MARKERS])) return false;
	const grid = first(table, 'tblGrid');
	if (!grid || !only(grid, ['gridCol', 'tblGridChange'])) return false;
	if (!wrappersHold(table, ['tr'])) return false;
	const rows = flatRows(table).map((entry) => entry.element);
	if (!rows.length) return false;
	for (const row of rows) {
		if (!only(row, ['tblPrEx', 'trPr', 'tc', 'sdt', 'customXml', ...RANGE_MARKERS])) return false;
		if (!wrappersHold(row, ['tc'])) return false;
		const cells = flatCells(row).map((entry) => entry.element);
		if (!cells.length || !cells.every(cellAccepted)) return false;
	}
	return true;
}
