// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Saves a restructured merged or nested table (rows or columns added or removed, cells merged or
// split) by patching the source `w:tbl`: a row or cell that survives keeps its element, so every
// property the model does not hold (unknown `tblPr`, `trPr` and `tcPr` children, extension
// attributes) stays; only the grid, spans, widths, merges and the cells the edit created change.
import {
	patchCellFlags,
	patchTableFloating,
	patchTableWritten,
} from './write-table-extra-properties';
import { flatCellParagraphs, flatCells, flatRows } from './parse-content-control';
import type { Paragraph, Table, TableCell } from './model';
import { buildCellProperties } from './table-cell-write';
import {
	CELL_ORDER,
	patchCellBorders,
	patchCellMargins,
	patchCellShading,
	patchCellTextDirection,
	patchCellVerticalAlignment,
	patchRowProperties,
	patchTableMargins,
} from './write-table-properties';
import { patchTableGrid, patchTableProperties } from './write-table-level-properties';
import { orderChildren } from './element-order';
import { placeNestedRowControls } from './write-table-rows';
import { placeTableControl, unwrapDroppedControls } from './write-table-controls';
import { placeCellParagraphs } from './write-block-placement';
import {
	copiedShape,
	dropEmptyControls,
	moveBookmarkEdges,
	moveCommentEdges,
	newRowFrom,
	placeInOrder,
	releaseControlIds,
	rowSources,
} from './write-table-structure-parts';
import { children, first, makeW, WORD_NS, type XmlDocument, type XmlElement } from './xml';

export type ParagraphWriter = (
	doc: XmlDocument,
	paragraph: Paragraph,
	node: XmlElement,
	base?: Paragraph,
) => XmlElement;
/** Writes the tables nested in a surviving cell back into that cell's source XML. */
export type NestedWriter = (
	doc: XmlDocument,
	tc: XmlElement,
	cell: TableCell,
	base: TableCell | undefined,
) => void;

const set = (element: XmlElement, name: string, value: string): void =>
	element.setAttributeNS(WORD_NS, `w:${name}`, value);

/** True when `next` lays the table out differently from `base`: another grid, span or merge. */
/**
 * Whether an edit moved paragraphs from one row to another (Delete Cells and Insert Cells shift
 * cells up and down), which only the merge-aware writer can place.
 */
export function movesBetweenRows(next: Table, base: Table): boolean {
	const rowOf = new Map<string, number>();
	base.rows.forEach((row, r) => {
		for (const cell of row) for (const paragraph of cell.paragraphs) rowOf.set(paragraph.id, r);
	});
	const rows = next.rows.map((row) => {
		const sources = new Set<number>();
		for (const cell of row)
			for (const paragraph of cell.paragraphs) {
				const source = rowOf.get(paragraph.id);
				if (source !== undefined) sources.add(source);
			}
		return sources;
	});
	return rows.some((sources) => sources.size > 1);
}

export function restructured(next: Table, base: Table): boolean {
	const shape = (table: Table) =>
		JSON.stringify([
			table.grid,
			table.rows.map((_, r) => {
				const { contentControl: _control, ...rest } = table.rowProperties?.[r] ?? {};
				return rest;
			}),
			table.rows.map((row) =>
				row.map((cell) => [
					cell.paragraphs.map((p) => p.id),
					cell.gridSpan ?? 1,
					cell.verticalMerge ?? '',
					cell.widthTwips,
				]),
			),
		]);
	return shape(next) !== shape(base);
}

/** Sets or removes `tcW`, `gridSpan` and `vMerge` on a surviving cell, keeping every other child. */
function patchCellLayout(doc: XmlDocument, tc: XmlElement, cell: TableCell, base: TableCell): void {
	const span = cell.gridSpan ?? 1;
	const width = cell.widthTwips;
	if (
		span === (base.gridSpan ?? 1) &&
		width === base.widthTwips &&
		cell.verticalMerge === base.verticalMerge
	)
		return;
	let props = first(tc, 'tcPr');
	if (!props) {
		props = makeW(doc, 'tcPr');
		tc.insertBefore(props, tc.firstChild);
	}
	const replace = (name: string, next: XmlElement | undefined) => {
		for (const old of children(props, name)) props.removeChild(old);
		if (next) props.appendChild(next);
	};
	if (width !== base.widthTwips) {
		const old = first(props, 'tcW');
		if (width === undefined) replace('tcW', undefined);
		else {
			const element = old ?? makeW(doc, 'tcW');
			set(element, 'w', String(width));
			set(element, 'type', 'dxa');
			if (!old) props.appendChild(element);
		}
	}
	if (span !== (base.gridSpan ?? 1)) {
		const element = span > 1 ? makeW(doc, 'gridSpan') : undefined;
		if (element) set(element, 'val', String(span));
		replace('gridSpan', element);
	}
	if (cell.verticalMerge !== base.verticalMerge) {
		const element = cell.verticalMerge ? makeW(doc, 'vMerge') : undefined;
		if (element && cell.verticalMerge === 'restart') set(element, 'val', 'restart');
		replace('vMerge', element);
	}
	orderChildren(props, CELL_ORDER);
	if (!Array.from(props.childNodes).some((node) => node.nodeType === 1) && !props.attributes.length)
		tc.removeChild(props);
}

/**
 * Applies the restructured `table` to its source `node`. `base` is the table as it was loaded; the
 * caller has checked that the source can be restructured (`canRestructureTable`).
 */
export function writeRestructuredTable(
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base: Table,
	writeParagraph: ParagraphWriter,
	writeNested: NestedWriter,
): XmlElement {
	if (table.rows.some((row) => !row.length || row.some((cell) => !cell.paragraphs.length)))
		throw new Error('Every table row needs a cell and every cell a paragraph.');
	const sourceRowsFlat = flatRows(node);
	const oldRows = sourceRowsFlat.map((entry) => entry.element);
	const oldCells = oldRows.map((tr) => flatCells(tr).map((entry) => entry.element));
	const cellById = new Map<string, { tc: XmlElement; model: TableCell; row: number }>();
	const paragraphById = new Map<string, { element: XmlElement; model: Paragraph }>();
	base.rows.forEach((row, ri) =>
		row.forEach((cell, ci) => {
			const tc = oldCells[ri]?.[ci];
			if (!tc) return;
			for (const { id } of cell.paragraphs) cellById.set(id, { tc, model: cell, row: ri });
			const flat = flatCellParagraphs(tc);
			cell.paragraphs.forEach((model, pi) => {
				const entry = flat[pi];
				if (entry) paragraphById.set(model.id, { element: entry.element, model });
			});
		}),
	);
	// The cell a result cell comes from: that of its first paragraph the source has.
	const sourceOf = (cell: TableCell | undefined) =>
		cell?.paragraphs.map(({ id }) => cellById.get(id)).find(Boolean);
	const usedRows = new Set<number>();
	const sourceRows = table.rows.map((row) => {
		const sourceRow = row
			.map((cell) => sourceOf(cell)?.row)
			.find((index): index is number => index !== undefined && !usedRows.has(index));
		if (sourceRow !== undefined) usedRows.add(sourceRow);
		return sourceRow;
	});
	const copiedRows = rowSources(table, base, sourceRows);
	// Copied before the source rows take their own changes.
	const newRows = sourceRows.map((source, rowIndex) => {
		const copied = copiedRows[rowIndex];
		return source === undefined
			? newRowFrom(doc, copied === undefined ? undefined : oldRows[copied])
			: undefined;
	});
	// The source cell each result cell keeps, worked out first: the controls around the paragraphs
	// of a cell the edit drops (a merge) stop holding their ids, so the paragraphs that move out of
	// it keep their control's id in the cell they join.
	const usedCells = new Set<XmlElement>();
	const reused = table.rows.map((row, rowIndex) =>
		row.map((cell) => {
			const source = sourceOf(cell);
			if (!source || source.row !== sourceRows[rowIndex] || usedCells.has(source.tc)) return;
			usedCells.add(source.tc);
			return source;
		}),
	);
	for (const tc of oldCells.flat()) if (!usedCells.has(tc)) releaseControlIds(tc);
	const removedCells: { element: XmlElement; before?: XmlElement; after?: XmlElement }[] = [];
	const nextRows = table.rows.map((row, rowIndex) => {
		const sourceRow = sourceRows[rowIndex];
		const copied = copiedRows[rowIndex];
		const tr =
			newRows[rowIndex] ??
			(sourceRow === undefined ? undefined : oldRows[sourceRow]) ??
			makeW(doc, 'tr');
		patchRowProperties(
			doc,
			tr,
			table.rowProperties?.[rowIndex],
			sourceRow === undefined
				? copied === undefined
					? undefined
					: copiedShape(base.rowProperties?.[copied])
				: base.rowProperties?.[sourceRow],
		);
		const nextCells = row.map((cell, cellIndex) => {
			const reuse = reused[rowIndex]?.[cellIndex];
			const tc = reuse?.tc ?? makeW(doc, 'tc');
			if (reuse) {
				patchCellLayout(doc, tc, cell, reuse.model);
				patchCellBorders(doc, tc, cell.borders, reuse.model.borders);
				patchCellShading(doc, tc, cell, reuse.model);
				patchCellMargins(doc, tc, cell.margins, reuse.model.margins);
				patchCellVerticalAlignment(doc, tc, cell.verticalAlign, reuse.model.verticalAlign);
				patchCellTextDirection(doc, tc, cell.textDirection, reuse.model.textDirection);
				patchCellFlags(doc, tc, cell, reuse.model);
			} else {
				const props = buildCellProperties(doc, cell);
				if (props) tc.insertBefore(props, tc.firstChild);
			}
			const flat = reuse ? flatCellParagraphs(tc) : [];
			const owned = new Set(flat.map((entry) => entry.element));
			// A paragraph that changed cells (a merge) moves as a copy: its source cell is dropped or
			// emptied by the same edit.
			const nextParagraphs = cell.paragraphs.map((paragraph) => {
				const found = paragraphById.get(paragraph.id);
				const element = found
					? owned.has(found.element)
						? found.element
						: (found.element.cloneNode(true) as XmlElement)
					: makeW(doc, 'p');
				return writeParagraph(doc, paragraph, element, found?.model);
			});
			// A block control around a cell's paragraphs follows the model as in the body.
			placeCellParagraphs(doc, tc, flat, cell.paragraphs, nextParagraphs);
			writeNested(doc, tc, cell, reuse?.model);
			return tc;
		});
		const previous = sourceRow === undefined ? [] : (oldCells[sourceRow] ?? []);
		const kept = new Set(nextCells);
		previous.forEach((tc, index) => {
			if (kept.has(tc)) return;
			const before = previous
				.slice(0, index)
				.reverse()
				.find((cell) => kept.has(cell));
			const after = previous.slice(index + 1).find((cell) => kept.has(cell));
			removedCells.push({
				element: tc,
				...(before ? { before } : {}),
				...(after ? { after } : {}),
			});
		});
		placeInOrder(tr, previous, nextCells, 'tc');
		// A new cell goes outside the cell controls around its neighbours, as in Word.
		nextCells.forEach((tc, ci) => {
			const prior = sourceOf(row[ci]);
			placeTableControl(doc, tc, row[ci]?.contentControl, prior?.model.contentControl);
		});
		unwrapDroppedControls(
			nextCells,
			row.map((cell) => cell.contentControl),
		);
		dropEmptyControls(tr, 'tc');
		return tr;
	});
	const keptRows = new Set(nextRows);
	const removedRows = oldRows.flatMap((tr, index) => {
		if (keptRows.has(tr)) return [];
		const before = oldRows
			.slice(0, index)
			.reverse()
			.find((row) => keptRows.has(row));
		const after = oldRows.slice(index + 1).find((row) => keptRows.has(row));
		return [{ element: tr, ...(before ? { before } : {}), ...(after ? { after } : {}) }];
	});
	if (!placeNestedRowControls(doc, node, sourceRowsFlat, table, nextRows)) {
		placeInOrder(node, oldRows, nextRows, 'tr');
		nextRows.forEach((tr, ri) => {
			const sourceRow = sourceRows[ri];
			placeTableControl(
				doc,
				tr,
				table.rowProperties?.[ri]?.contentControl,
				sourceRow === undefined ? undefined : base.rowProperties?.[sourceRow]?.contentControl,
			);
		});
		unwrapDroppedControls(
			nextRows,
			nextRows.map((_, ri) => table.rowProperties?.[ri]?.contentControl),
		);
	}
	dropEmptyControls(node, 'tr');
	moveBookmarkEdges(doc, [...removedRows, ...removedCells]);
	moveCommentEdges(doc, [...removedRows, ...removedCells]);
	patchTableProperties(doc, table, node, base);
	patchTableFloating(doc, node, table.floating, base?.floating);
	patchTableWritten(doc, node, table, base);
	patchTableMargins(doc, table, node, base);
	patchTableGrid(doc, node, table, base);
	return node;
}
