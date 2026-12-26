// Table Options' "Allow spacing between cells": the gap a table shows, and the edit that sets or
// clears it (see cell-spacing.ts for the rules).
import {
	effectiveCellSpacing,
	MAX_SPACING_TWIPS,
	readCellSpacing,
	styleCellSpacing,
	tableCellSpacing,
	withCellSpacing,
} from './cell-spacing';
import type { Table } from './model';
import type { TableStyleCatalog } from './table-model';
import { twips } from './units';

/** The gap between a table's cells in twips, as Table Options shows it: the first row's that has any. */
export function tableCellGap(
	table: Pick<Table, 'rows' | 'style' | 'rowProperties' | 'writtenProperties'>,
	catalog?: TableStyleCatalog,
): number | undefined {
	const spacing = tableCellSpacing(table, catalog)?.find((row) => row !== undefined);
	return spacing === undefined ? undefined : 2 * spacing;
}

/**
 * Sets the gap between a table's cells, as Word's Table Options does: on the table and on every row,
 * so that no older row setting stays. `undefined` takes the spacing away again; where the table's
 * style or a row exception (`w:tblPrEx`) gives one, `nil` says that there is none.
 */
export function setTableCellSpacing(
	table: Table,
	gapTwips: number | undefined,
	catalog?: TableStyleCatalog,
): Table {
	if (gapTwips !== undefined && !(Number.isFinite(gapTwips) && gapTwips >= 0))
		throw new RangeError('Cell spacing in twips must be a non-negative finite number.');
	const value =
		gapTwips === undefined
			? undefined
			: twips(Math.min(MAX_SPACING_TWIPS, Math.round(gapTwips / 2)));
	const styled = styleCellSpacing(table.style, catalog);
	const styleGives = effectiveCellSpacing(undefined, undefined, styled) !== undefined;
	const next = withCellSpacing(table, value ?? (styleGives ? 'none' : undefined));
	const properties = table.rows.map((_, index) => {
		const row = table.rowProperties?.[index] ?? {};
		const exception = readCellSpacing(row.tableOverrides?.cellSpacing);
		return withCellSpacing(
			row,
			value ?? (exception !== undefined && exception !== 'none' ? 'none' : undefined),
		);
	});
	if (properties.some((row) => Object.keys(row).length)) next.rowProperties = properties;
	else delete next.rowProperties;
	return next;
}
