// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Display borders and shading for table cells, shared by the editor and Print Layout.
import { percentageShadingColor } from './percentage-shading';
import type { Table } from './model';
import { resolveTableStyleFormattingCached } from './resolve-table';
import type {
	TableBorderSide,
	TableBorders,
	TableStyleCatalog,
	TableStyleConditionalFormatting,
} from './table-model';
import { resolveThemeColorReference } from './theme-color';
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
	lastCellInRow?: boolean;
}

/**
 * Display-only borders and shading for one cell, layered like Word: table style (with its
 * conditional regions), then the table's direct borders, then the cell's own `tcPr`. Returns
 * undefined borders when the table carries no border information at all, so gridlines show.
 */
export function resolveCellVisuals(
	table: Table,
	cell: Table['rows'][number][number],
	placement: CellPlacement,
	styles: TableStyleCatalog | undefined,
	theme?: ThemeCatalog,
	preResolvedStyle?: TableStyleConditionalFormatting,
): { borders?: Record<Side, TableBorderSide>; shadingFill?: string } {
	const styled =
		preResolvedStyle ??
		(table.style
			? resolveTableStyleFormattingCached(
					table.style,
					styles,
					table.look,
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
	if (!hasBorderInfo) return shadingFill ? { shadingFill } : {};
	const boundary: Record<Side, boolean> = {
		top: placement.row === 0,
		bottom: placement.lastRow === placement.rowCount - 1,
		left: placement.column === 0,
		right: placement.lastCellInRow ?? placement.lastColumn === placement.columnCount - 1,
	};
	const borders = {} as Record<Side, TableBorderSide>;
	for (const side of ['top', 'bottom', 'left', 'right'] as const) {
		const border =
			cell.borders?.[side] ??
			edgeFrom(table.borders, side, boundary[side]) ??
			styled.cellBorders?.[side] ??
			edgeFrom(styled.borders, side, boundary[side]) ??
			NONE;
		const color =
			theme &&
			border.themeColor &&
			resolveThemeColorReference(
				{
					token: border.themeColor,
					...(border.themeTint !== undefined ? { tint: border.themeTint } : {}),
					...(border.themeShade !== undefined ? { shade: border.themeShade } : {}),
				},
				theme,
			);
		borders[side] = color ? { ...border, color } : border;
	}
	return { borders, ...(shadingFill ? { shadingFill } : {}) };
}
