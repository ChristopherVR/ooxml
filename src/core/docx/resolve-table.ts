// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type {
	TableStyleDefinition,
	TableLook,
	TableStyleCatalog,
	TableStyleConditionalFormatting,
} from './table-model';
import { chainResolver, mergeDefined } from './style-inheritance';
import { DEFAULT_TABLE_LOOK } from './table-defaults';
import type { Table } from './model';

/** Explicit `tblLook` settings win over edge membership supplied by the rows and cells. */
export function tableLookForRow(table: Table, rowIndex: number): TableLook {
	const look = table.look;
	if (!look) return DEFAULT_TABLE_LOOK;
	const row = table.rows[rowIndex];
	return {
		...look,
		firstRow: look.firstRow ?? Boolean(table.rowProperties?.[0]?.conditionalEdges?.firstRow),
		lastRow: look.lastRow ?? Boolean(table.rowProperties?.at(-1)?.conditionalEdges?.lastRow),
		firstColumn: look.firstColumn ?? Boolean(row?.[0]?.conditionalEdges?.firstColumn),
		lastColumn: look.lastColumn ?? Boolean(row?.at(-1)?.conditionalEdges?.lastColumn),
	};
}

type HeaderEdges = { firstRow: boolean; firstCol: boolean };
/** Per catalog `styles` record: which header edges each style's chain gives formatting. */
const headerEdgeResolvers = new WeakMap<
	object,
	(id: string | undefined) => HeaderEdges | undefined
>();

const hasFormatting = (formatting: TableStyleConditionalFormatting | undefined): boolean =>
	formatting !== undefined &&
	Object.values(formatting).some(
		(value) => value !== undefined && (typeof value !== 'object' || Object.keys(value).length > 0),
	);

/**
 * `look` as banding sees it for a table of style `tableStyleId`. Word leaves the first row or
 * column out of the bands only when the style (or one it is based on) formats that edge: with
 * `tblLook` naming a first column the style never formats, column 1 is still the first band
 * (checked against Word's own PDFs, rows and columns alike). The edge itself has nothing to add,
 * so turning its flag off changes only where the bands start.
 */
export function bandingTableLook(
	look: TableLook,
	tableStyleId: string | undefined,
	catalog: TableStyleCatalog | undefined,
): TableLook {
	if (!look.firstRow && !look.firstColumn) return look;
	if (!tableStyleId || !catalog) return look;
	let resolve = headerEdgeResolvers.get(catalog.styles);
	if (!resolve) {
		resolve = chainResolver<TableStyleDefinition, HeaderEdges>(
			catalog.styles,
			(style) => ({
				firstRow: hasFormatting(style.conditional.firstRow),
				firstCol: hasFormatting(style.conditional.firstCol),
			}),
			(base, own) => ({
				firstRow: base.firstRow || own.firstRow,
				firstCol: base.firstCol || own.firstCol,
			}),
			{ firstRow: false, firstCol: false },
		);
		headerEdgeResolvers.set(catalog.styles, resolve);
	}
	const edges = resolve(tableStyleId);
	if (!edges) return look;
	const firstRow = Boolean(look.firstRow && edges.firstRow);
	const firstColumn = Boolean(look.firstColumn && edges.firstCol);
	return firstRow === Boolean(look.firstRow) && firstColumn === Boolean(look.firstColumn)
		? look
		: { ...look, firstRow, firstColumn };
}

/** Bitmask encoding which conditional regions apply to a cell (at most 36 reachable states). */
export function tableStyleRegionMask(
	look: TableLook | undefined,
	rowIndex: number,
	rowCount: number,
	colIndex: number,
	colCount: number,
): number {
	const eff = look ?? DEFAULT_TABLE_LOOK;
	let mask = 0;
	if (!eff.noVBand && !(eff.firstColumn && colIndex === 0)) {
		const bandColumn = eff.firstColumn ? colIndex - 1 : colIndex;
		mask |= bandColumn % 2 === 0 ? 1 : 2;
	}
	// With firstRow enabled, row banding starts on the first row after the header (#599).
	if (!eff.noHBand && !(eff.firstRow && rowIndex === 0)) {
		const bandRow = eff.firstRow ? rowIndex - 1 : rowIndex;
		mask |= bandRow % 2 === 0 ? 4 : 8;
	}
	if (eff.lastColumn && colIndex === colCount - 1) mask |= 16;
	if (eff.firstColumn && colIndex === 0) mask |= 32;
	if (eff.lastRow && rowIndex === rowCount - 1) mask |= 64;
	if (eff.firstRow && rowIndex === 0) mask |= 128;
	return mask;
}

/** Which conditional regions apply to a cell, in increasing precedence (last wins), per `tblLook`. */
function regionsFromMask(mask: number): string[] {
	const regions: string[] = ['wholeTable'];
	if (mask & 1) regions.push('band1Vert');
	else if (mask & 2) regions.push('band2Vert');
	if (mask & 4) regions.push('band1Horz');
	else if (mask & 8) regions.push('band2Horz');
	if (mask & 16) regions.push('lastCol');
	if (mask & 32) regions.push('firstCol');
	if (mask & 64) regions.push('lastRow');
	if (mask & 128) regions.push('firstRow');
	return regions;
}

const EMPTY_FORMATTING: Readonly<TableStyleConditionalFormatting> = {};

/**
 * Resolves the table style's conditional formatting for one cell, returning the cached read-only
 * object directly (callers must not mutate the returned object).
 */
export function resolveTableStyleFormattingCached(
	tableStyleId: string | undefined,
	catalog: TableStyleCatalog | undefined,
	look: TableLook | undefined,
	rowIndex: number,
	rowCount: number,
	colIndex: number,
	colCount: number,
	precomputedMask?: number,
): TableStyleConditionalFormatting {
	if (!tableStyleId || !catalog) return EMPTY_FORMATTING;
	const mask =
		precomputedMask ??
		tableStyleRegionMask(
			bandingTableLook(look ?? DEFAULT_TABLE_LOOK, tableStyleId, catalog),
			rowIndex,
			rowCount,
			colIndex,
			colCount,
		);
	let byRegions = resolvers.get(catalog.styles);
	if (!byRegions) {
		byRegions = new Map();
		resolvers.set(catalog.styles, byRegions);
	}
	let resolve = byRegions.get(mask);
	if (!resolve) {
		const regions = regionsFromMask(mask);
		resolve = chainResolver(
			catalog.styles,
			(style) => ownFormatting(style, regions),
			mergeFormatting,
			{},
		);
		byRegions.set(mask, resolve);
	}
	return resolve(tableStyleId) ?? EMPTY_FORMATTING;
}

/**
 * Resolves the table style's conditional formatting (banding, first/last row/col) for one cell.
 * Direct `tcPr` values on the cell itself always take precedence over this result; callers merge
 * it in as a fallback layer without ever writing it back into the model.
 */
export function resolveTableStyleFormatting(
	tableStyleId: string | undefined,
	catalog: TableStyleCatalog | undefined,
	look: TableLook | undefined,
	rowIndex: number,
	rowCount: number,
	colIndex: number,
	colCount: number,
): TableStyleConditionalFormatting {
	const resolved = resolveTableStyleFormattingCached(
		tableStyleId,
		catalog,
		look,
		rowIndex,
		rowCount,
		colIndex,
		colCount,
	);
	if (resolved === EMPTY_FORMATTING) return {};
	return {
		...resolved,
		...(resolved.borders ? { borders: { ...resolved.borders } } : {}),
		...(resolved.cellBorders ? { cellBorders: { ...resolved.cellBorders } } : {}),
		...(resolved.run ? { run: { ...resolved.run } } : {}),
		...(resolved.paragraph ? { paragraph: { ...resolved.paragraph } } : {}),
	};
}

type Resolver = (id: string | undefined) => TableStyleConditionalFormatting | undefined;
/** Resolvers per catalog `styles` record, then per region bitmask. */
const resolvers = new WeakMap<object, Map<number, Resolver>>();

/** Adds one level's formatting over `result`: borders and text properties merge, fills replace. */
function mergeFormatting(
	result: TableStyleConditionalFormatting,
	level: TableStyleConditionalFormatting,
): TableStyleConditionalFormatting {
	const next = { ...result };
	if (level.borders) next.borders = { ...result.borders, ...level.borders };
	if (level.cellBorders) next.cellBorders = { ...result.cellBorders, ...level.cellBorders };
	if (level.shadingFill) next.shadingFill = level.shadingFill;
	if (level.percentageShading) next.percentageShading = level.percentageShading;
	else if (level.shadingFill) delete next.percentageShading;
	if (level.shadingThemeFill) next.shadingThemeFill = level.shadingThemeFill;
	else if (level.shadingFill) delete next.shadingThemeFill;
	if (level.run) next.run = { ...result.run, ...level.run };
	if (level.paragraph) next.paragraph = mergeDefined(result.paragraph ?? {}, level.paragraph);
	return next;
}

/** One style's own formatting for a cell: its whole-table values, then each region in order. */
function ownFormatting(
	style: TableStyleDefinition,
	regions: readonly string[],
): TableStyleConditionalFormatting {
	let result: TableStyleConditionalFormatting = {};
	if (style.runFormatting) result.run = { ...style.runFormatting };
	if (style.paragraphFormatting) result.paragraph = { ...style.paragraphFormatting };
	if (style.borders) result.borders = { ...style.borders };
	if (style.shadingFill) result.shadingFill = style.shadingFill;
	if (style.shadingThemeFill) result.shadingThemeFill = style.shadingThemeFill;
	if (style.percentageShading) result.percentageShading = style.percentageShading;
	else if (style.shadingFill) delete result.percentageShading;
	for (const region of regions) {
		const formatting = style.conditional[region as keyof typeof style.conditional];
		if (formatting) result = mergeFormatting(result, formatting);
	}
	return result;
}
