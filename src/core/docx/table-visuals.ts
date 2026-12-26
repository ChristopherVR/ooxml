// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Display borders and shading for table cells, shared by the editor and Print Layout.
import { percentageShadingColor } from './percentage-shading';
import type { Table } from './model';
import { resolveTableStyleFormattingCached, tableLookForRow } from './resolve-table';
import type {
	TableBorderSide,
	TableBorders,
	TableStyleCatalog,
	TableStyleConditionalFormatting,
} from './table-model';
import { resolveThemeColorReference } from './theme-color';
import { themedBorderSide } from './border-theme';
import type { ThemeCatalog } from './theme-model';

type Side = 'top' | 'bottom' | 'left' | 'right';
const NONE: TableBorderSide = { style: 'none' };

/** The table-level border a cell edge shows: the outer edge on the boundary, inside lines otherwise. */
function edgeFrom(borders: TableBorders | undefined, side: Side, onBoundary: boolean) {
	if (!borders) return undefined;
	if (onBoundary) return borders[side];
	return side === 'top' || side === 'bottom' ? borders.insideH : borders.insideV;
}

export interface CellPlacement {
	row: number;
	lastRow: number;
	column: number;
	lastColumn: number;
	rowCount: number;
	columnCount: number;
	/**
	 * The cell is the first or last of its row: it has the table's outer border on that side, also
	 * beside columns the row leaves out (measured, Word 16.0.20625). By column when not given.
	 */
	first?: boolean;
	last?: boolean;
	/** The row has cell spacing: the table's outer borders are not the cell's, on any side. */
	separate?: true;
}

/**
 * Display-only borders and shading for one cell, layered like Word: the style's table borders,
 * the table's direct borders, the style's region cell borders, then the cell's own `tcPr`. Returns
 * undefined borders when the table carries no border information at all, so gridlines show.
 */
export function resolveCellVisuals(
	table: Table,
	cell: Table['rows'][number][number],
	placement: CellPlacement,
	styles: TableStyleCatalog | undefined,
	theme?: ThemeCatalog,
	preResolvedStyle?: TableStyleConditionalFormatting,
): {
	borders?: Record<Side, TableBorderSide>;
	shadingFill?: string;
	/** The table style's `w:vAlign` and `w:tcMar` for the cell (its own `tcPr` wins over them). */
	styleVerticalAlign?: NonNullable<TableStyleConditionalFormatting['verticalAlign']>;
	styleMargins?: NonNullable<TableStyleConditionalFormatting['margins']>;
} {
	const styled =
		preResolvedStyle ??
		(table.style
			? resolveTableStyleFormattingCached(
					table.style,
					styles,
					tableLookForRow(table, placement.row),
					placement.row,
					placement.rowCount,
					placement.column,
					placement.columnCount,
				)
			: {});
	const hasBorderInfo = Boolean(
		styled.borders || styled.cellBorders || table.borders || cell.borders,
	);
	const fill = cell.shadingFill || cell.shadingThemeFill || cell.percentageShading ? cell : styled;
	const themedFill =
		theme && fill.shadingThemeFill && resolveThemeColorReference(fill.shadingThemeFill, theme);
	const shadingFill = percentageShadingColor(
		themedFill ?? fill.shadingFill,
		fill.percentageShading,
	);
	const styleCell = {
		...(styled.verticalAlign ? { styleVerticalAlign: styled.verticalAlign } : {}),
		...(styled.margins ? { styleMargins: styled.margins } : {}),
	};
	if (!hasBorderInfo) return { ...styleCell, ...(shadingFill ? { shadingFill } : {}) };
	const outer = !placement.separate;
	const boundary: Record<Side, boolean> = {
		top: outer && placement.row === 0,
		bottom: outer && placement.lastRow === placement.rowCount - 1,
		left: outer && (placement.first ?? placement.column === 0),
		right: outer && (placement.last ?? placement.lastColumn === placement.columnCount - 1),
	};
	const borders = {} as Record<Side, TableBorderSide>;
	for (const side of ['top', 'bottom', 'left', 'right'] as const) {
		// A region's cell border is a cell property: it wins over the table's own borders
		// (measured, `tables-layout` s06/s18), which win over the style's table borders.
		const border =
			cell.borders?.[side] ??
			styled.cellBorders?.[side] ??
			edgeFrom(table.borders, side, boundary[side]) ??
			edgeFrom(styled.borders, side, boundary[side]) ??
			NONE;
		borders[side] = themedBorderSide(border, theme);
	}
	return { borders, ...styleCell, ...(shadingFill ? { shadingFill } : {}) };
}
