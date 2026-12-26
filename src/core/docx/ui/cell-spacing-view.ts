// Cell spacing (`w:tblCellSpacing`) in the editing view. A CSS table has one gap for all its rows
// (`border-spacing`), so the view shows that of the first row that has any; Print Layout, printing
// and the PDF export give every row its own.
import {
	ownCellSpacing,
	spacingAdditions,
	withCellSpacing,
	type CellSpacing,
} from '../cell-spacing';
import type { Table } from '../model';
import type { TableBorders, TableStyleCatalog } from '../table-model';
import { resolveTableStyleFormattingCached, tableLookForRow } from '../resolve-table';
import { tableShadingFill } from '../table-shading';
import type { ThemeCatalog } from '../theme-model';
import type { WrittenProperties } from '../table-written-properties';
import { twips } from '../units';

/** What `tableStyle` draws around and between cells that are apart, as JSON in an attribute. */
export interface CellSpacingView {
	/** `w:tblCellSpacing` in twips: half the gap. */
	twips: number;
	/** The table's outer borders (its style's, then its own). */
	borders?: Pick<TableBorders, 'top' | 'right' | 'bottom' | 'left'>;
	/** The table's own shading, which fills the gaps. */
	fill?: string;
}

/** What the editing view shows of a table's cell spacing; undefined when it has none. */
export function cellSpacingView(
	table: Table,
	spacing: readonly (number | undefined)[] | undefined,
	styles?: TableStyleCatalog,
	theme?: ThemeCatalog,
): CellSpacingView | undefined {
	const value = spacing?.find((row) => row !== undefined);
	if (value === undefined) return undefined;
	const styled = table.style
		? resolveTableStyleFormattingCached(
				table.style,
				styles,
				tableLookForRow(table, 0),
				0,
				table.rows.length,
				0,
				table.grid?.length ?? 1,
			).borders
		: undefined;
	const { top, right, bottom, left } = { ...styled, ...table.borders };
	const fill = tableShadingFill(table, theme);
	return {
		twips: value,
		borders: {
			...(top ? { top } : {}),
			...(right ? { right } : {}),
			...(bottom ? { bottom } : {}),
			...(left ? { left } : {}),
		},
		...(fill ? { fill } : {}),
	};
}

export function readCellSpacingView(value: unknown): CellSpacingView | undefined {
	if (typeof value !== 'string' || !value) return undefined;
	try {
		const view = JSON.parse(value) as CellSpacingView | null;
		return Number.isFinite(view?.twips) && view!.twips >= 0 ? view! : undefined;
	} catch {
		return undefined;
	}
}

/** The boxes of the cells in columns of `grid` twips, which also hold the space around them. */
export function cellBoxWidths(grid: readonly number[], view: CellSpacingView | undefined) {
	if (!view?.twips) return grid;
	const added = spacingAdditions(grid.length, view.twips);
	return grid.map((width, index) => Math.max(1, width - added[index]!));
}

/**
 * A table's own `w:tblCellSpacing` as a node attribute: twips, `nil` for a type that turns it off,
 * `none` when the table has no such element. Null (a node of an older editor) says nothing.
 */
export function cellSpacingAttribute(
	table: Pick<Table, 'writtenProperties'>,
): number | 'nil' | 'none' {
	const own = ownCellSpacing(table);
	return own === undefined ? 'none' : own === 'none' ? 'nil' : own;
}

/** `written` with the cell spacing of a node attribute; the same object when it says the same. */
export function writtenCellSpacing(
	written: WrittenProperties | undefined,
	attribute: unknown,
): WrittenProperties | undefined {
	const prior = { ...(written ? { writtenProperties: written } : {}) };
	let spacing: CellSpacing | undefined;
	if (attribute === 'nil') spacing = 'none';
	else if (typeof attribute === 'number' && Number.isSafeInteger(attribute) && attribute >= 0)
		spacing = twips(attribute);
	else if (attribute !== 'none') return written;
	return cellSpacingAttribute(prior) === cellSpacingAttribute(withCellSpacing(prior, spacing))
		? written
		: withCellSpacing<typeof prior>(prior, spacing).writtenProperties;
}
