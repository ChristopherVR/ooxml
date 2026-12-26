// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Cell spacing (`w:tblCellSpacing`, ECMA-376 17.4.43-17.4.45): what applies to each row and what it
// adds to the grid (cell-spacing-edit.ts sets and clears it). The rules were measured in Word 16
// (__fixtures__/table-cell-spacing): the value is half the gap between two cells (the object
// model's `Table.Spacing` is the whole gap), and a width that is not in twips is no spacing.
import type { Table } from './model';
import type { TableRowProperties, TableStyleCatalog, TableStyleDefinition } from './table-model';
import { parseTwips } from './simple-types';
import { cachedResolver, chainResolver, defaultStyleId, mergeDefined } from './style-inheritance';
import type { WrittenProperties } from './table-written-properties';
import { twips, type Twips } from './units';

const ELEMENT = 'tblCellSpacing';
/** Word takes no measurement of a table past 22 inches. */
export const MAX_SPACING_TWIPS = 31680;

/** One `w:tblCellSpacing`: twips (0 still keeps every cell's borders apart), or `none` for a type that turns it off. */
export type CellSpacing = Twips | 'none';

/** What a table style gives its tables: `w:tblPr` and `w:trPr` of the style. */
export interface StyleCellSpacing {
	table?: CellSpacing;
	row?: CellSpacing;
}

/** Reads the attributes of a `w:tblCellSpacing`; undefined when there is no such element. */
export function readCellSpacing(
	attributes: Record<string, string> | undefined,
): CellSpacing | undefined {
	if (!attributes) return undefined;
	const value = (attributes.type ?? 'dxa') === 'dxa' ? parseTwips(attributes.w) : undefined;
	return value === undefined ? 'none' : twips(Math.min(MAX_SPACING_TWIPS, Math.max(0, value)));
}

/** A table's own `w:tblPr/w:tblCellSpacing`. */
export const ownCellSpacing = (table: Pick<Table, 'writtenProperties'>): CellSpacing | undefined =>
	readCellSpacing(table.writtenProperties?.[ELEMENT]);

/** The spacing (twips) of one row: `w:trPr`, `w:tblPrEx`, `w:tblPr`, then the style. */
export function effectiveCellSpacing(
	row: Pick<TableRowProperties, 'writtenProperties' | 'tableOverrides'> | null | undefined,
	table: CellSpacing | undefined,
	style?: StyleCellSpacing,
): Twips | undefined {
	const spacing =
		readCellSpacing(row?.writtenProperties?.[ELEMENT]) ??
		readCellSpacing(row?.tableOverrides?.cellSpacing) ??
		table ??
		style?.row ??
		style?.table;
	return spacing === 'none' ? undefined : spacing;
}

const styleResolvers = new WeakMap<
	object,
	(id: string | undefined) => StyleCellSpacing | undefined
>();

/** The cell spacing a table's style chain gives (the default table style when it names none). */
export function styleCellSpacing(
	style: string | undefined,
	catalog: TableStyleCatalog | undefined,
): StyleCellSpacing | undefined {
	if (!catalog) return undefined;
	const resolve = cachedResolver(styleResolvers, catalog.styles, () =>
		chainResolver<TableStyleDefinition, StyleCellSpacing>(
			catalog.styles,
			(definition) => definition.cellSpacing,
			mergeDefined,
			{},
		),
	);
	return resolve(style || defaultStyleId(catalog.styles));
}

/** Each row's cell spacing in twips; undefined when no row of the table has any. */
export function tableCellSpacing(
	table: Pick<Table, 'rows' | 'style' | 'rowProperties' | 'writtenProperties'>,
	catalog?: TableStyleCatalog,
): (Twips | undefined)[] | undefined {
	const own = ownCellSpacing(table);
	const style = styleCellSpacing(table.style, catalog);
	let found = false;
	const rows = table.rows.map((_, index) => {
		const spacing = effectiveCellSpacing(table.rowProperties?.[index], own, style);
		found ||= spacing !== undefined;
		return spacing;
	});
	return found ? rows : undefined;
}

/**
 * What the first row's spacing adds to each grid column: Word's columns hold a cell's box and the
 * space around it, twice the value at the table's edges and once at each side of an inner edge.
 */
export const spacingAdditions = (columns: number, spacing: number): number[] =>
	Array.from(
		{ length: columns },
		(_, index) => spacing * (2 + Number(index === 0) + Number(index === columns - 1)),
	);

const withSpacing = (
	written: WrittenProperties | undefined,
	spacing: CellSpacing | undefined,
): WrittenProperties | undefined => {
	const { [ELEMENT]: _old, ...kept } = written ?? {};
	if (spacing !== undefined)
		kept[ELEMENT] =
			spacing === 'none' ? { w: '0', type: 'nil' } : { w: String(spacing), type: 'dxa' };
	return Object.keys(kept).length ? kept : undefined;
};

/** `owner` with its own `w:tblCellSpacing` set, or without one. */
export function withCellSpacing<T extends { writtenProperties?: WrittenProperties }>(
	owner: T,
	spacing: CellSpacing | undefined,
): T {
	const { writtenProperties, ...rest } = owner;
	const next = withSpacing(writtenProperties, spacing);
	return { ...rest, ...(next ? { writtenProperties: next } : {}) } as T;
}
