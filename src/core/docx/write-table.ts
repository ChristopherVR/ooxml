import { flatCellParagraphs, flatCells, flatRows } from './parse-content-control';
import {
	patchCellFlags,
	patchTableFloating,
	patchTableWritten,
} from './write-table-extra-properties';
import { writeTablePropertyRevisions, writeTrackedTable } from './write-property-revisions';
import { expectDefined } from './expect-defined';
import type { Block, Paragraph, Table, TableCell } from './model';
import {
	patchCellBorders,
	patchCellShading,
	patchCellMargins,
	patchCellTextDirection,
	patchCellVerticalAlignment,
	patchRowProperties,
	patchTableMargins,
} from './write-table-properties';
import {
	patchCellWidth,
	patchTableGrid,
	patchTableProperties,
} from './write-table-level-properties';
import { placeTableControl, unwrapDroppedControls } from './write-table-controls';
import { placeCellParagraphs } from './write-block-placement';
import { replaceSlots } from './write-slots';
import { deepEqual } from './deep-equal';
import { children, first, makeW, type XmlDocument, type XmlElement } from './xml';

type ParagraphWriter = (
	doc: XmlDocument,
	paragraph: Paragraph,
	node: XmlElement,
	base?: Paragraph,
) => XmlElement;

import { canEditTableStructure, canRestructureTable } from './table-structure-check';
import { movesBetweenRows, restructured, writeRestructuredTable } from './write-table-structure';
import { tableGrid } from './table-grid';
import { normalizeHorizontalMerges } from './table-hmerge';
import { hasMergedRows, writeMergedRows, type RowCopies } from './write-table-rows';
import { copiedShape, newRowFrom, rowSources as rowSourcesOf } from './write-table-structure-parts';

export { canEditTableStructure };

const layout = (table: Table) =>
	table.rows.map((row) => row.map((cell) => cell.paragraphs.map((p) => p.id)));

/** Cell merge fields the plain rectangular writer does not serialize back to XML. */
const CELL_DESCRIPTOR_KEYS = ['gridSpan', 'verticalMerge'] as const;
function pick(source: object, keys: readonly string[]): Record<string, unknown> {
	const record = source as Record<string, unknown>;
	const result: Record<string, unknown> = {};
	for (const key of keys) if (record[key] !== undefined) result[key] = record[key];
	return result;
}
/**
 * Guards against unsupported merge edits on tables that are not routed through the merge-aware
 * restructurer. Table-level properties and cell width/borders/shading/margins/vAlign are patched.
 */
function assertNoDescriptorEdits(table: Table, base: Table | undefined, layoutEdits = false): void {
	if (!base || layoutEdits) return;
	const baseCellById = new Map<string, TableCell>();
	for (const row of base.rows)
		for (const cell of row) {
			const id = cell.paragraphs[0]?.id;
			if (id) baseCellById.set(id, cell);
		}
	for (const row of table.rows)
		for (const cell of row) {
			const id = cell.paragraphs[0]?.id;
			const source = id ? baseCellById.get(id) : undefined;
			if (!source) continue;
			if (
				JSON.stringify(pick(cell, CELL_DESCRIPTOR_KEYS)) !==
				JSON.stringify(pick(source, CELL_DESCRIPTOR_KEYS))
			)
				throw new Error(
					'Cannot edit table cell merge on an existing cell; cell text, width, borders, shading, margins and vertical alignment are supported. The original DOCX package remains unchanged.',
				);
		}
}

/** Patch edited paragraphs of tables nested in a cell back into their untouched source XML. */
function writeNestedTables(
	doc: XmlDocument,
	tc: XmlElement,
	cell: TableCell,
	base: TableCell | undefined,
	writeParagraph: ParagraphWriter,
): void {
	const tables = (blocks: Block[] | undefined) =>
		(blocks ?? []).filter((block): block is Table => block.type === 'table');
	const next = tables(cell.sourceBlocks);
	const before = tables(base?.sourceBlocks);
	const nodes = children(tc, 'tbl');
	if (!base && !nodes.length && next.length) {
		const written = children(tc, 'p');
		const paragraphs = new Map(
			cell.paragraphs.map((paragraph, index) => [paragraph.id, written[index]]),
		);
		let before: XmlElement | null = null;
		for (const block of [...cell.sourceBlocks!].reverse()) {
			if (block.type === 'paragraph') before = paragraphs.get(block.id) ?? before;
			else {
				const table = writeTable(doc, block, makeW(doc, 'tbl'), undefined, writeParagraph, true);
				writeTablePropertyRevisions(doc, block, table, undefined, undefined);
				tc.insertBefore(table, before);
				before = table;
			}
		}
		// Word requires a paragraph after a table that ends a cell.
		if (cell.sourceBlocks!.at(-1)?.type === 'table') tc.appendChild(makeW(doc, 'p'));
		return;
	}
	next.forEach((table, index) => {
		const node = nodes[index];
		const base = before[index];
		if (node && base)
			writeTrackedTable(doc, table, node, base, (resolved) =>
				writeTable(doc, resolved, node, base, writeParagraph, true),
			);
	});
}

export function writeTable(
	doc: XmlDocument,
	table: Table,
	node: XmlElement,
	base: Table | undefined,
	writeParagraph: ParagraphWriter,
	nested = false,
	rows?: RowCopies,
): XmlElement {
	if (base && deepEqual(table, base)) return node;
	// The model read legacy horizontal merges as gridSpan cells; an edited table is written so too.
	normalizeHorizontalMerges(node);
	if (base && hasMergedRows(table, rows))
		return writeMergedRows(doc, table, node, base, writeParagraph, rows);
	// Merged tables, tables nested in a cell, edits that merge or split cells and edits that leave
	// rows short of the grid restructure through the merge-aware writer; plain rectangular tables
	// keep the row and column writer below.
	const baseGrid = base && tableGrid(base);
	if (
		base &&
		baseGrid &&
		(nested ||
			!base.structureEditable ||
			table.structureEditable === false ||
			table.restructurable ||
			Boolean(table.rowProperties?.some((row) => row?.gridBefore || row?.gridAfter)) ||
			movesBetweenRows(table, base)) &&
		restructured(table, base) &&
		canRestructureTable(node)
	) {
		assertNoDescriptorEdits(table, base, true);
		return writeRestructuredTable(doc, table, node, base, writeParagraph, (d, tc, cell, before) =>
			writeNestedTables(d, tc, cell, before, writeParagraph),
		);
	}
	assertNoDescriptorEdits(table, base);
	patchTableProperties(doc, table, node, base);
	patchTableFloating(doc, node, table.floating, base?.floating);
	patchTableWritten(doc, node, table, base);
	patchTableMargins(doc, table, node, base);
	const structural = base && JSON.stringify(layout(table)) !== JSON.stringify(layout(base));
	if (structural && !canEditTableStructure(node))
		throw new Error(
			'Cannot change the structure of a merged, nested, or complex table. The original DOCX package remains unchanged.',
		);
	const width = table.rows[0]?.length ?? 0;
	// The rows of a merged table differ in physical cell count (a label beside a value spanning
	// three columns). A text edit leaves every cell where it is, so only a structural edit, which
	// canEditTableStructure limits to plain grids, needs rows of a single width.
	const reshaped = structural || !base;
	const gridWidth = (row: TableCell[]) => row.reduce((n, cell) => n + (cell.gridSpan ?? 1), 0);
	const newGridWidth = !base && table.rows[0] ? gridWidth(table.rows[0]) : 0;
	if (
		!width ||
		table.rows.some(
			(row) =>
				(reshaped && (base ? row.length !== width : gridWidth(row) !== newGridWidth)) ||
				row.some((cell) => !cell.paragraphs.length),
		)
	)
		throw new Error('Tables must contain rectangular rows and at least one paragraph per cell.');
	const oldRows = flatRows(node).map((entry) => entry.element);
	type Source = {
		row: number;
		col: number;
		cell: XmlElement;
		paragraphs: Paragraph[];
		model: TableCell;
	};
	const sourceById = new Map<string, Source>();
	base?.rows.forEach((row, ri) => {
		const rowCells = flatCells(expectDefined(oldRows[ri], `table row ${ri}`));
		row.forEach((cell, ci) => {
			const oldCell = rowCells[ci]?.element;
			if (oldCell)
				for (const paragraph of cell.paragraphs)
					sourceById.set(paragraph.id, {
						row: ri,
						col: ci,
						cell: oldCell,
						paragraphs: cell.paragraphs,
						model: cell,
					});
		});
	});
	const usedCells = new Set<XmlElement>();
	const usedRows = new Set<number>();
	const columns = new Map<number, number>();
	const rowSources: (number | undefined)[] = [];
	// A new row copies the row it was inserted from (its row exceptions and row properties), as in Word.
	const firstSourceRow = (row: TableCell[]): number | undefined => {
		for (const cell of row)
			for (const paragraph of cell.paragraphs) {
				const source = sourceById.get(paragraph.id);
				if (source) return source.row;
			}
		return undefined;
	};
	const copiedRows = base && rowSourcesOf(table, base, table.rows.map(firstSourceRow));
	const nextRows = table.rows.map((row, rowIndex) => {
		const sources = row.map((cell) =>
			cell.paragraphs.map((p) => sourceById.get(p.id)).find(Boolean),
		);
		const sourceRow = sources.find(Boolean)?.row;
		if (sources.some((source) => source && source.row !== sourceRow))
			throw new Error('Moving paragraphs between table rows is not supported.');
		if (sourceRow !== undefined && usedRows.has(sourceRow))
			throw new Error('Splitting an existing table row is not supported.');
		if (sourceRow !== undefined) usedRows.add(sourceRow);
		rowSources.push(sourceRow);
		const copied = sourceRow === undefined ? copiedRows?.[rowIndex] : undefined;
		const tr =
			sourceRow === undefined
				? newRowFrom(doc, copied === undefined ? undefined : oldRows[copied])
				: expectDefined(oldRows[sourceRow], `table row ${sourceRow}`);
		const oldCells = flatCells(tr).map((entry) => entry.element);
		patchRowProperties(
			doc,
			tr,
			table.rowProperties?.[rowIndex],
			sourceRow === undefined
				? copied === undefined
					? undefined
					: copiedShape(base?.rowProperties?.[copied])
				: base?.rowProperties?.[sourceRow],
		);
		const nextCells = row.map((cell, ci) => {
			const source = sources[ci];
			if (source && usedCells.has(source.cell))
				throw new Error('Splitting an existing table cell is not supported.');
			if (source) {
				usedCells.add(source.cell);
				if (columns.has(ci) && columns.get(ci) !== source.col)
					throw new Error('Inconsistent table column edits are not supported.');
				columns.set(ci, source.col);
			}
			if (
				cell.paragraphs.some(
					(p) => sourceById.has(p.id) && sourceById.get(p.id)?.cell !== source?.cell,
				)
			)
				throw new Error('Moving paragraphs between table cells is not supported.');
			const tc = source?.cell ?? makeW(doc, 'tc');
			if (source) patchCellWidth(doc, tc, cell, source.model);
			patchCellBorders(doc, tc, cell.borders, source?.model.borders);
			patchCellShading(doc, tc, cell, source?.model);
			patchCellMargins(doc, tc, cell.margins, source?.model.margins);
			patchCellVerticalAlignment(doc, tc, cell.verticalAlign, source?.model.verticalAlign);
			patchCellTextDirection(doc, tc, cell.textDirection, source?.model.textDirection);
			patchCellFlags(doc, tc, cell, source?.model);
			const flatParagraphs = flatCellParagraphs(tc);
			const oldParagraphs = flatParagraphs.map((entry) => entry.element);
			const sourceIndexById =
				source && source.paragraphs.length > 4
					? new Map(source.paragraphs.map((p, idx) => [p.id, idx]))
					: undefined;
			const nextParagraphs = cell.paragraphs.map((paragraph) => {
				const index = sourceIndexById
					? (sourceIndexById.get(paragraph.id) ?? -1)
					: (source?.paragraphs.findIndex((p) => p.id === paragraph.id) ?? -1);
				return writeParagraph(
					doc,
					paragraph,
					oldParagraphs[index] ?? makeW(doc, 'p'),
					source?.paragraphs[index],
				);
			});
			// A block control around a cell's paragraphs follows the model as in the body.
			placeCellParagraphs(doc, tc, flatParagraphs, cell.paragraphs, nextParagraphs);
			writeNestedTables(doc, tc, cell, source?.model, writeParagraph);
			return tc;
		});
		replaceSlots(tr, oldCells, nextCells);
		nextCells.forEach((tc, ci) =>
			placeTableControl(doc, tc, row[ci]?.contentControl, sources[ci]?.model.contentControl),
		);
		unwrapDroppedControls(
			nextCells,
			row.map((cell) => cell.contentControl),
		);
		return tr;
	});
	replaceSlots(node, oldRows, nextRows);
	nextRows.forEach((tr, ri) => {
		const sourceRow = rowSources[ri];
		placeTableControl(
			doc,
			tr,
			table.rowProperties?.[ri]?.contentControl,
			sourceRow === undefined ? undefined : base?.rowProperties?.[sourceRow]?.contentControl,
		);
	});
	unwrapDroppedControls(
		nextRows,
		nextRows.map((_, ri) => table.rowProperties?.[ri]?.contentControl),
	);
	const gridEdited =
		Boolean(table.grid?.length) && JSON.stringify(table.grid) !== JSON.stringify(base?.grid);
	const grid = first(node, 'tblGrid');
	if (gridEdited) patchTableGrid(doc, node, table, base);
	else if (
		structural &&
		grid &&
		(width !== base.rows[0]?.length || [...columns].some(([next, old]) => next !== old))
	) {
		const oldColumns = children(grid, 'gridCol');
		const nextColumns = Array.from({ length: width }, (_, index) => {
			const old = oldColumns[columns.get(index) ?? -1];
			return (
				old ??
				(oldColumns[Math.min(index, oldColumns.length - 1)]?.cloneNode(true) as
					| XmlElement
					| undefined) ??
				makeW(doc, 'gridCol')
			);
		});
		replaceSlots(grid, oldColumns, nextColumns);
	}
	return node;
}
