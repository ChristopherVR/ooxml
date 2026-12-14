import type { Revision, Table, TableCell } from '../model';
import {
	CELL_PROPERTY_KEYS,
	ROW_PROPERTY_KEYS,
	TABLE_PROPERTY_KEYS,
	priorCellProperties,
	priorRowProperties,
	priorTableProperties,
} from '../property-revisions';
import type { TableRowProperties } from '../table-model';
import {
	priorCellSnapshot,
	priorRowSnapshot,
	priorTableSnapshot,
} from '../write-table-change-snapshots';
import { buildXml, parseXml, WORD_NS, type XmlDocument, type XmlElement } from '../xml';
import type { CompareContext } from './context';

type Kind = 'tableChange' | 'rowChange' | 'cellChange';

const same = (a: unknown, b: unknown) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

function compareProperties<T extends object>(
	before: T,
	after: T,
	keys: readonly (keyof T)[],
	kind: Kind,
	local: string,
	write: (doc: XmlDocument, revision: Revision) => XmlElement | undefined,
	read: (revision: Revision) => Partial<T> | undefined,
	context: CompareContext,
	force = false,
): Revision | undefined {
	if (!context.compareFormatting || (!force && keys.every((key) => same(before[key], after[key]))))
		return undefined;
	const doc = parseXml('<w:' + local + ' xmlns:w="' + WORD_NS + '"/>');
	const candidate: Revision = {
		kind,
		id: '',
		author: '',
		previousProperties: Object.fromEntries(keys.map((key) => [key, before[key] ?? null])),
	};
	const previousPropertiesXml = buildXml(write(doc, candidate) ?? doc.documentElement);
	const parsed = read({ kind, id: '', author: '', previousPropertiesXml });
	if (!parsed || !keys.every((key) => same(before[key], parsed[key]))) {
		context.omitted.add('tableFormatting');
		context.warn('Some prior table, row or cell properties cannot be restored safely.');
		return undefined;
	}
	return { ...context.revision(kind), previousPropertiesXml };
}

export function compareTableFormat(before: Table, after: Table, context: CompareContext) {
	// The prior style joins the result's styles when only the original defines it; a style neither
	// document defines is restored as the same unresolved reference.
	if (context.compareFormatting && before.style !== after.style) context.tableStyle(before.style);
	return compareProperties(
		before,
		after,
		TABLE_PROPERTY_KEYS,
		'tableChange',
		'tblPr',
		(doc, revision) => priorTableSnapshot(doc, undefined, undefined, revision),
		priorTableProperties,
		context,
	);
}

export function compareRowFormat(
	before: TableRowProperties | undefined,
	after: TableRowProperties | undefined,
	context: CompareContext,
) {
	return compareProperties(
		before ?? {},
		after ?? {},
		ROW_PROPERTY_KEYS,
		'rowChange',
		'trPr',
		(doc, revision) => priorRowSnapshot(doc, undefined, undefined, revision),
		priorRowProperties,
		context,
	);
}

export function compareCellFormat(
	before: TableCell,
	after: TableCell,
	context: CompareContext,
	force = false,
) {
	return compareProperties(
		before,
		after,
		CELL_PROPERTY_KEYS,
		'cellChange',
		'tcPr',
		(doc, revision) => priorCellSnapshot(doc, undefined, undefined, revision),
		priorCellProperties,
		context,
		force,
	);
}

/**
 * Word 16 recognises a table's property change (`w:tblPrChange`, `w:tblGridChange`,
 * `w:trPrChange`) only when its cells have a `w:tcPrChange` too, as its own Compare writes on
 * every cell: each kept cell without one gets one recording its unchanged properties (counted once, as
 * the table's one revision).
 */
export function markTableCells(table: Table, context: CompareContext): void {
	const changed =
		table.formatRevision ||
		table.gridRevision ||
		table.rowProperties?.some((row) => row.formatRevision);
	if (!changed) return;
	const counted = context.summary.formatChanges;
	table.rows = table.rows.map((row) =>
		row.map((cell) => {
			if (cell.formatRevision || cell.cellRevision) return cell;
			const formatRevision = compareCellFormat(cell, cell, context, true);
			return formatRevision ? { ...cell, formatRevision } : cell;
		}),
	);
	context.summary.formatChanges = counted;
}

/** `w:tblGridChange` with the original column widths when the grid changed. */
export function compareGrid(before: Table, after: Table, context: CompareContext) {
	if (!context.compareFormatting || same(before.grid, after.grid)) return undefined;
	if (!before.grid) {
		context.omitted.add('tableFormatting');
		context.warn('A table grid added to a table that had none cannot be restored.');
		return undefined;
	}
	return { ...context.revision('tableChange'), previousProperties: { grid: before.grid } };
}
