// Saves resolved cell insertions, deletions and merges (`w:cellIns`, `w:cellDel`, `w:cellMerge`):
// the table is written in its loaded shape, then the resolved cells are removed or unmarked.
import type { Table, TableCell } from './model';
import { flatCells, flatRows } from './parse-content-control';
import { CELL_MARK_NAMES } from './table-cell-revisions';
import { children, first, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

const keyOf = (cell: TableCell) => cell.paragraphs[0]?.id ?? '';

interface Resolved {
	row: number;
	column: number;
	/** The cell now, or undefined once it was removed. */
	cell: TableCell | undefined;
	before: TableCell;
}

/**
 * `base` without the rows that `table` lacks whole, as resolving a tracked row leaves them out: the
 * table writer takes those out. Cells without a revision of their own tell them from a row whose
 * cells went one by one.
 */
function withoutLostRows(table: Table, base: Table): Table {
	const now = new Set(table.rows.flat().map(keyOf));
	const lost = (row: TableCell[], index: number) =>
		Boolean(base.rowProperties?.[index]?.revision) &&
		row.every((cell) => !now.has(keyOf(cell))) &&
		row.some((cell) => !cell.cellRevision);
	const kept = base.rows.flatMap((row, index) => (lost(row, index) ? [] : [index]));
	if (kept.length === base.rows.length) return base;
	return {
		...base,
		rows: kept.map((index) => base.rows[index]!),
		rowProperties: kept.map((index) => base.rowProperties?.[index] ?? {}),
	};
}

/**
 * The cells of `base` with a cell revision that `table` resolved, or undefined when there are
 * none or `table` also changed its rows or cells in another way.
 */
function resolvedCells(table: Table, base: Table): Resolved[] | undefined {
	const now = new Map<string, TableCell>();
	for (const row of table.rows) for (const cell of row) now.set(keyOf(cell), cell);
	const resolved: Resolved[] = [];
	let kept = 0;
	base.rows.forEach((row, rowIndex) =>
		row.forEach((before, column) => {
			const cell = now.get(keyOf(before));
			if (cell) kept++;
			if (before.cellRevision && !cell?.cellRevision)
				resolved.push({ row: rowIndex, column, cell, before });
		}),
	);
	// Every cell of `table` is one of `base`'s, and only cells with a revision went.
	if (!resolved.length || kept !== now.size) return undefined;
	const removed = new Set(resolved.filter((item) => !item.cell).map((item) => item.before));
	const same = base.rows.every((row) =>
		row.every((cell) => removed.has(cell) || now.has(keyOf(cell))),
	);
	return same ? resolved : undefined;
}

/** `table` in `base`'s shape: removed cells put back, merges as loaded. */
function loadedShape(table: Table, base: Table): Table {
	const now = new Map<string, TableCell>();
	for (const row of table.rows) for (const cell of row) now.set(keyOf(cell), cell);
	const rowProperties = base.rows.map((row, index) => {
		const current = table.rows.findIndex((cells) =>
			cells.some((cell) => row.some((b) => keyOf(b) === keyOf(cell))),
		);
		return current >= 0 ? table.rowProperties?.[current] : base.rowProperties?.[index];
	});
	return {
		...table,
		rows: base.rows.map((row) =>
			row.map((before) => {
				const cell = now.get(keyOf(before));
				if (!cell) return before;
				const shaped: TableCell = { ...cell, cellRevision: before.cellRevision! };
				if (before.verticalMerge) shaped.verticalMerge = before.verticalMerge;
				else delete shaped.verticalMerge;
				return shaped;
			}),
		),
		...(table.rowProperties || base.rowProperties
			? { rowProperties: rowProperties.map((properties) => properties ?? {}) }
			: {}),
	};
}

/** Removes the cell marks of resolved cells and the cells resolved away from `node`. */
function patchResolvedCells(doc: XmlDocument, node: XmlElement, resolved: readonly Resolved[]) {
	const rows = flatRows(node).map((entry) => entry.element);
	const targets = resolved.map((item) => {
		const row = rows[item.row];
		return { ...item, tc: row && flatCells(row)[item.column]?.element };
	});
	for (const { tc, cell, before } of targets) {
		if (!tc) continue;
		if (!cell) {
			const row = tc.parentNode as XmlElement;
			row.removeChild(tc);
			continue;
		}
		const props = first(tc, 'tcPr');
		if (!props) continue;
		for (const name of CELL_MARK_NAMES)
			for (const mark of children(props, name)) props.removeChild(mark);
		if (cell.verticalMerge === before.verticalMerge) continue;
		for (const old of children(props, 'vMerge')) props.removeChild(old);
		if (!cell.verticalMerge) continue;
		const merge = makeW(doc, 'vMerge');
		if (cell.verticalMerge === 'restart') merge.setAttributeNS(WORD_NS, 'w:val', 'restart');
		const after = [
			'tcBorders',
			'shd',
			'noWrap',
			'tcMar',
			'textDirection',
			'tcFitText',
			'vAlign',
			'hideMark',
		]
			.map((name) => first(props, name))
			.find(Boolean);
		props.insertBefore(merge, after ?? null);
	}
	// A row whose every cell went goes too.
	for (const row of rows)
		if (row.parentNode && !flatCells(row).length) row.parentNode.removeChild(row);
}

/**
 * Writes `table` through `write` in the shape it was loaded with when it only resolved cell
 * revisions (and tracked rows), then removes or unmarks the resolved cells; otherwise writes it as it is.
 */
export function writeResolvedCells(
	doc: XmlDocument,
	table: Table,
	base: Table | undefined,
	write: (table: Table) => XmlElement,
): XmlElement {
	const shape = base && withoutLostRows(table, base);
	const resolved = shape && resolvedCells(table, shape);
	if (!resolved || !shape) return write(table);
	const written = write(loadedShape(table, shape));
	patchResolvedCells(doc, written, resolved);
	return written;
}
