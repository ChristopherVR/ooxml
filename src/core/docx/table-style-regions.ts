import type {
	TableConditionalRegion,
	TableStyleDefinition,
	TableLook,
	TableStyleCatalog,
} from './table-model';
import { cachedResolver, chainResolver, mergeDefined } from './style-inheritance';
import { DEFAULT_TABLE_LOOK } from './table-defaults';

/** How many rows and columns each band of a table style takes (`w:tblStyleRowBandSize`). */
export interface TableBandSizes {
	row: number;
	col: number;
}

const bandResolvers = new WeakMap<
	object,
	(id: string | undefined) => Partial<TableBandSizes> | undefined
>();

/**
 * The band sizes of `tableStyleId` through its chain, nearest definition first. Word bands only
 * when the style gives a size: without `w:tblStyleRowBandSize` no row is banded (measured,
 * `tables-layout` s14/s15), so an absent size is 0.
 */
export function tableStyleBands(
	tableStyleId: string | undefined,
	catalog: TableStyleCatalog | undefined,
): TableBandSizes {
	if (!tableStyleId || !catalog) return { row: 0, col: 0 };
	const resolve = cachedResolver(bandResolvers, catalog.styles, () =>
		chainResolver<TableStyleDefinition, Partial<TableBandSizes>>(
			catalog.styles,
			(style) => ({
				...(style.rowBandSize !== undefined ? { row: style.rowBandSize } : {}),
				...(style.colBandSize !== undefined ? { col: style.colBandSize } : {}),
			}),
			mergeDefined,
			{},
		),
	);
	const bands = resolve(tableStyleId);
	return { row: bands?.row ?? 0, col: bands?.col ?? 0 };
}

/** Bitmask encoding which conditional regions apply to a cell. */
export function tableStyleRegionMask(
	look: TableLook | undefined,
	rowIndex: number,
	rowCount: number,
	colIndex: number,
	colCount: number,
	bands: TableBandSizes = { row: 1, col: 1 },
): number {
	const eff = look ?? DEFAULT_TABLE_LOOK;
	let mask = 0;
	if (!eff.noVBand && bands.col > 0 && !(eff.firstColumn && colIndex === 0)) {
		const bandColumn = eff.firstColumn ? colIndex - 1 : colIndex;
		mask |= Math.floor(bandColumn / bands.col) % 2 === 0 ? 1 : 2;
	}
	// With firstRow enabled, row banding starts on the first row after the header (#599).
	if (!eff.noHBand && bands.row > 0 && !(eff.firstRow && rowIndex === 0)) {
		const bandRow = eff.firstRow ? rowIndex - 1 : rowIndex;
		mask |= Math.floor(bandRow / bands.row) % 2 === 0 ? 4 : 8;
	}
	const firstRow = Boolean(eff.firstRow && rowIndex === 0);
	const lastRow = Boolean(eff.lastRow && rowIndex === rowCount - 1);
	const firstCol = Boolean(eff.firstColumn && colIndex === 0);
	const lastCol = Boolean(eff.lastColumn && colIndex === colCount - 1);
	if (lastCol) mask |= 16;
	if (firstCol) mask |= 32;
	if (lastRow) mask |= 64;
	if (firstRow) mask |= 128;
	// A corner cell takes its region only when both of its edges are on (measured, s02/s24).
	if (firstRow && firstCol) mask |= 256;
	if (firstRow && lastCol) mask |= 512;
	if (lastRow && firstCol) mask |= 1024;
	if (lastRow && lastCol) mask |= 2048;
	return mask;
}

/**
 * Which conditional regions apply to a cell, in increasing precedence (last wins). Word's own PDFs
 * put vertical bands over horizontal ones, rows over columns and the corners over both; it never
 * applies a `wholeTable` block (the style's own properties are the whole table).
 */
export function regionsFromMask(mask: number): TableConditionalRegion[] {
	const regions: TableConditionalRegion[] = [];
	if (mask & 4) regions.push('band1Horz');
	else if (mask & 8) regions.push('band2Horz');
	if (mask & 1) regions.push('band1Vert');
	else if (mask & 2) regions.push('band2Vert');
	if (mask & 16) regions.push('lastCol');
	if (mask & 32) regions.push('firstCol');
	if (mask & 64) regions.push('lastRow');
	if (mask & 128) regions.push('firstRow');
	if (mask & 256) regions.push('nwCell');
	if (mask & 512) regions.push('neCell');
	if (mask & 1024) regions.push('swCell');
	if (mask & 2048) regions.push('seCell');
	return regions;
}
