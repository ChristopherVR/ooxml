import { rowSpanOf, tableGrid } from '../table-grid';
import {
	resolveCellVisuals,
	resolveThemeColorReference,
	twipsToPixels,
	type DocumentModel,
	type Paragraph,
	type Table,
	type TableBorderSide,
} from '../index';
import { resolveTableStyleFormattingCached, tableStyleRegionMask } from '../resolve-table';
import { expectDefined } from '../expect-defined';
import {
	addsParagraphSpacing,
	autofitOverhangsCellMargins,
	compatibilityProfile,
} from '../compatibility';
import { compoundBorder } from './adapt-paragraph-box';
import { floatingFrame } from './adapt-table-floating';
import { withAutoTextColor } from './auto-text-color';
import { resolveTableCellMargins } from '../table-margins';
import { cellSourceBlocks } from '../cell-blocks';
import type { TableStyleConditionalFormatting } from '../table-model';
import type {
	LayoutBorder,
	LayoutCellBorders,
	LayoutCellPadding,
	LayoutParagraph,
	LayoutTable,
	LayoutTableCell,
	LayoutTableRow,
} from './input';

const twipsToPx = twipsToPixels;

function cellPaddingPx(margins: ReturnType<typeof resolveTableCellMargins>): LayoutCellPadding {
	// Word treats negative cell margins as zero, including margins inherited from a table.
	return {
		top: Math.max(0, twipsToPx(margins.top)),
		right: Math.max(0, twipsToPx(margins.right)),
		bottom: Math.max(0, twipsToPx(margins.bottom)),
		left: Math.max(0, twipsToPx(margins.left)),
	};
}

/** `#rrggbb` from a model color, which the parser stores with or without its `#`. */
export function cssHex(value: string | undefined): string | undefined {
	const hex = value?.replace(/^#/, '');
	return hex && /^[0-9a-f]{6}$/i.test(hex) ? `#${hex}` : undefined;
}

const NO_THEME = {};
interface BorderCacheEntry {
	normal?: LayoutBorder | null;
	preserve?: LayoutBorder | null;
}
const borderCacheByTheme = new WeakMap<object, WeakMap<TableBorderSide, BorderCacheEntry>>();

export function border(
	side: TableBorderSide | undefined,
	theme: DocumentModel['theme'],
	preserveSingleWidth = false,
): LayoutBorder | undefined {
	if (!side?.style || side.style === 'none' || side.style === 'nil') return undefined;
	const themeKey = theme ?? NO_THEME;
	let bySide = borderCacheByTheme.get(themeKey);
	if (!bySide) {
		bySide = new WeakMap();
		borderCacheByTheme.set(themeKey, bySide);
	}
	let entry = bySide.get(side);
	const cached = preserveSingleWidth ? entry?.preserve : entry?.normal;
	if (cached !== undefined) return cached ?? undefined;

	const style: LayoutBorder['style'] = side.style.startsWith('double')
		? 'double'
		: /dot/i.test(side.style)
			? 'dotted'
			: /dash/i.test(side.style)
				? 'dashed'
				: 'solid';
	const themed =
		side.themeColor && theme
			? resolveThemeColorReference(
					{
						token: side.themeColor,
						...(side.themeTint !== undefined ? { tint: side.themeTint } : {}),
						...(side.themeShade !== undefined ? { shade: side.themeShade } : {}),
					},
					theme,
				)
			: undefined;
	const hex = cssHex(side.color);
	const compound = compoundBorder(side.style, side.sizeEighthPoints ?? 4);
	// `sz` is in eighths of a point; a compound border takes the sum of its bands and gaps.
	const widthPx = compound
		? compound.reduce((sum, width) => sum + width, 0)
		: Math.max(
				style === 'double' ? 3 : preserveSingleWidth && style === 'solid' ? 0 : 1,
				(((side.sizeEighthPoints ?? 4) / 8) * 96) / 72,
			);
	const result: LayoutBorder = {
		widthPx,
		style,
		color: themed ?? hex ?? '#000000',
		...(compound ? { compound } : {}),
	};
	if (!entry) {
		entry = {};
		bySide.set(side, entry);
	}
	if (preserveSingleWidth) entry.preserve = result;
	else entry.normal = result;
	return result;
}

/** Row height, keep-together and repeat-as-header flags for pagination. */
function rowLayout(
	props: NonNullable<Table['rowProperties']>[number] | undefined,
): Partial<LayoutTableRow> {
	if (!props) return {};
	return {
		...(props.heightTwips !== undefined ? { heightSpecified: true } : {}),
		...(props.heightTwips
			? { heightPx: twipsToPx(props.heightTwips), heightRule: props.heightRule ?? 'atLeast' }
			: {}),
		...(props.cantSplit ? { cantSplit: true } : {}),
		...(props.header ? { isHeader: true } : {}),
	};
}

/**
 * Converts a model table for pagination: grid positions and widths (merged cells span grid
 * columns), cell margins, resolved borders and shading (table style, table and cell layers), and
 * vertical merges drawn as one cell by hiding the borders between the merged cells.
 */
export function adaptTable(
	table: Table,
	model: DocumentModel,
	adaptParagraph: (
		paragraph: Paragraph,
		markLabel?: string,
		tableStyle?: TableStyleConditionalFormatting,
		suppressAutoBefore?: boolean,
	) => LayoutParagraph,
	_nested = false,
): LayoutTable {
	const grid = table.grid?.map(twipsToPx);
	const rowOverrides = table.rows.map((_, index) => table.rowProperties?.[index]?.tableOverrides);
	const layoutFor = (index: number) => rowOverrides[index]?.layout ?? table.layout;
	const autofit = table.rows.some((_, index) => layoutFor(index) === 'autofit');
	const indent = rowOverrides[0]?.indentTwips ?? table.indentTwips;
	const columnCount =
		grid?.length ??
		Math.max(
			1,
			...table.rows.map((row) => row.reduce((width, cell) => width + (cell.gridSpan ?? 1), 0)),
		);
	// Running sums of the grid, so a cell's offset and spanned width cost one lookup however many
	// grid columns the table has (a row's work follows its cells, not its grid).
	const gridSums = grid && gridPrefixSums(grid);
	const gridWidth = (start: number, span: number) =>
		grid && gridSums ? spanWidth(grid, gridSums, start, span) : undefined;
	// Grid column of each cell, so vertical merges line up across rows with different spans.
	const gridIndexes = table.rows.map((row) => {
		let index = 0;
		return row.map((cell) => {
			const start = index;
			index += cell.gridSpan ?? 1;
			return start;
		});
	});
	const merges = tableGrid(table);
	const hasVerticalMerge = table.rows.some((row) =>
		row.some((cell) => cell.verticalMerge === 'continue'),
	);
	const profile = compatibilityProfile(model);
	const addSpacing = addsParagraphSpacing(profile);
	// Default cell margins: the table's own, its style chain, then the default table style.
	const tableMargins = resolveTableCellMargins(table, model.tableStyles);
	const defaultPadding = cellPaddingPx(tableMargins);
	// With compatibilityMode 11-14, left-aligned tables hang left by the first cell's left margin (#587).
	const firstCellLeftMarginPx =
		profile.mode !== undefined &&
		profile.mode < 15 &&
		!table.floating &&
		(!table.alignment || table.alignment === 'left') &&
		table.rows[0]?.[0]
			? cellPaddingPx({
					...tableMargins,
					...rowOverrides[0]?.cellMargins,
					...table.rows[0][0].margins,
				}).left
			: 0;
	const effectiveIndentPx = (indent ? twipsToPx(indent) : 0) - firstCellLeftMarginPx;
	const styleByMask = new Map<number, TableStyleConditionalFormatting>();
	const tableStyleFor = (rowIndex: number, start: number): TableStyleConditionalFormatting => {
		if (!table.style || !model.tableStyles) return {};
		const mask = tableStyleRegionMask(table.look, rowIndex, table.rows.length, start, columnCount);
		let cached = styleByMask.get(mask);
		if (!cached) {
			cached = resolveTableStyleFormattingCached(
				table.style,
				model.tableStyles,
				table.look,
				rowIndex,
				table.rows.length,
				start,
				columnCount,
				mask,
			);
			styleByMask.set(mask, cached);
		}
		return cached;
	};
	const cellAt = (rowIndex: number, gridIndex: number) => {
		const starts = gridIndexes[rowIndex];
		if (!starts) return undefined;
		let low = 0;
		let high = starts.length - 1;
		while (low <= high) {
			const mid = (low + high) >> 1;
			const at = starts[mid]!;
			if (at === gridIndex) return table.rows[rowIndex]?.[mid];
			if (at < gridIndex) low = mid + 1;
			else high = mid - 1;
		}
		return undefined;
	};
	const rows: LayoutTableRow[] = table.rows.map((row, rowIndex) => {
		const overrides = rowOverrides[rowIndex];
		const layout = rowLayout(table.rowProperties?.[rowIndex]);
		const tableBorders = overrides?.borders
			? { ...table, borders: { ...table.borders, ...overrides.borders } }
			: table;
		return {
			...layout,
			...(autofit && layoutFor(rowIndex) === 'fixed' ? { fixedGrid: true as const } : {}),
			cells: row.map((cell, cellIndex): LayoutTableCell => {
				const start = expectDefined(gridIndexes[rowIndex]?.[cellIndex], 'table cell grid index');
				const span = cell.gridSpan ?? 1;
				const tableStyle = tableStyleFor(rowIndex, start);
				const visuals = resolveCellVisuals(
					tableBorders,
					cell,
					{
						row: rowIndex,
						lastRow: rowIndex,
						column: start,
						lastColumn: start + span - 1,
						rowCount: table.rows.length,
						columnCount,
					},
					model.tableStyles,
					model.theme,
					tableStyle,
				);
				let borders: LayoutCellBorders | undefined;
				if (visuals.borders) {
					const top =
						cell.verticalMerge === 'continue'
							? undefined
							: border(visuals.borders.top, model.theme, true);
					const right = border(visuals.borders.right, model.theme, true);
					const bottom =
						hasVerticalMerge && cellAt(rowIndex + 1, start)?.verticalMerge === 'continue'
							? undefined
							: border(visuals.borders.bottom, model.theme, true);
					const left = border(visuals.borders.left, model.theme, true);
					if (top || right || bottom || left) {
						borders = {};
						if (top) borders.top = top;
						if (right) borders.right = right;
						if (bottom) borders.bottom = bottom;
						if (left) borders.left = left;
					}
				}
				const padding =
					overrides?.cellMargins || cell.margins
						? cellPaddingPx({ ...tableMargins, ...overrides?.cellMargins, ...cell.margins })
						: defaultPadding;
				const width =
					gridWidth(start, span) ?? (cell.widthTwips ? twipsToPx(cell.widthTwips) : undefined);
				const xPx = grid ? gridWidth(0, start) : undefined;
				const fill = cssHex(visuals.shadingFill);
				const entry = merges?.rows[rowIndex]?.[cellIndex];
				const rowSpan = merges && entry ? rowSpanOf(merges, entry) : 1;
				const blocks = cellSourceBlocks(cell);
				const first = blocks[0];
				const last = blocks.at(-1);
				const adaptCellParagraph = (paragraph: Paragraph): LayoutParagraph => {
					// An exact-height cell starts its first paragraph without automatic space above it.
					const suppressAutoBefore = layout.heightRule === 'exact' && first?.id === paragraph.id;
					const laidOut = adaptParagraph(paragraph, undefined, tableStyle, suppressAutoBefore);
					// Word ignores explicit page-break runs inside cells. Keep their source offsets.
					if (laidOut.runs.some((run) => run.breakAfter === 'page')) {
						laidOut.runs = laidOut.runs.map((run) => {
							if (run.breakAfter !== 'page') return run;
							const { breakAfter: _ignored, ...text } = run;
							return text;
						});
					}
					const adapted = withAutoTextColor(laidOut, laidOut.shading ?? fill);
					return cell.hideMark && last?.id === paragraph.id
						? { ...adapted, hideCellEndMark: true }
						: adapted;
				};
				return {
					paragraphs: cell.paragraphs.map(adaptCellParagraph),
					...(cell.gridSpan !== undefined ? { gridSpan: cell.gridSpan } : {}),
					...(cell.verticalMerge ? { verticalMerge: cell.verticalMerge } : {}),
					...(rowSpan > 1 ? { rowSpan } : {}),
					...(cell.sourceBlocks
						? {
								blocks: blocks.map((block) =>
									block.type === 'paragraph'
										? adaptCellParagraph(block)
										: adaptTable(block, model, adaptParagraph, true),
								),
							}
						: {}),
					...(width !== undefined ? { widthPx: width } : {}),
					...(grid && xPx !== undefined ? { xPx } : {}),
					...(cell.widthTwips ? { preferredWidthPx: twipsToPx(cell.widthTwips) } : {}),
					...(cell.widthPercent ? { preferredFraction: cell.widthPercent } : {}),
					...(cell.noWrap ? { noWrap: true as const } : {}),
					...(addSpacing ? { addParagraphSpacing: true as const } : {}),
					padding,
					...(borders ? { borders } : {}),
					...(fill ? { shading: fill } : {}),
					// `both` (vertically justified) has no layout support yet and renders as top, as before.
					...(cell.verticalAlign
						? { verticalAlign: cell.verticalAlign === 'both' ? 'top' : cell.verticalAlign }
						: {}),
				};
			}),
		};
	});
	resolveSharedCellBorders(rows, gridIndexes);
	return {
		kind: 'table',
		id: table.id,
		...(grid ? { widthPx: grid.reduce((sum, width) => sum + width, 0) } : {}),
		...(effectiveIndentPx ? { indentPx: effectiveIndentPx } : {}),
		...(table.alignment ? { alignment: table.alignment } : {}),
		...(autofit
			? {
					autofit: {
						columns: Math.max(
							columnCount,
							...table.rows.map((row) => row.reduce((sum, cell) => sum + (cell.gridSpan ?? 1), 0)),
						),
						...(table.widthTwips ? { widthPx: twipsToPx(table.widthTwips) } : {}),
						...(table.widthPercent ? { widthFraction: table.widthPercent } : {}),
						...(autofitOverhangsCellMargins(profile) ? { legacyMargins: true } : {}),
					},
				}
			: {}),
		...(table.floating && !_nested ? { floating: floatingFrame(table.floating) } : {}),
		rows,
	};
}

/** Picks the heavier of two conflicting borders on a shared cell edge; nil/absent never erases a visible one (#597). */
function strongerBorder(
	first: LayoutBorder | undefined,
	second: LayoutBorder | undefined,
): LayoutBorder | undefined {
	if (!first) return second;
	if (!second) return first;
	return first.widthPx > second.widthPx ? first : second;
}

/** Resolves conflicting shared borders between adjacent cells so the stronger side wins on both cells (#597). */
function resolveSharedCellBorders(rows: LayoutTableRow[], gridIndexes: number[][]): void {
	const setSide = (
		cell: LayoutTableCell,
		side: keyof LayoutCellBorders,
		value: LayoutBorder | undefined,
	) => {
		if (!value) return;
		if (!cell.borders) cell.borders = {};
		cell.borders[side] = value;
	};
	for (let r = 0; r < rows.length; r++) {
		const row = rows[r]!;
		for (let c = 0; c + 1 < row.cells.length; c++) {
			const leftCell = row.cells[c]!;
			const rightCell = row.cells[c + 1]!;
			const winner = strongerBorder(leftCell.borders?.right, rightCell.borders?.left);
			setSide(leftCell, 'right', winner);
			setSide(rightCell, 'left', winner);
		}
		if (r + 1 >= rows.length) continue;
		const nextRow = rows[r + 1]!;
		const upperStarts = gridIndexes[r]!;
		const lowerStarts = gridIndexes[r + 1]!;
		// Both rows are in grid order, so the lower cells that overlap an upper cell form a window
		// that only moves right: the pass costs the cells of the two rows, not their product.
		let first = 0;
		for (let c = 0; c < row.cells.length; c++) {
			const upper = row.cells[c]!;
			const uStart = upperStarts[c]!;
			const uEnd = uStart + (upper.gridSpan ?? 1);
			while (
				first < nextRow.cells.length &&
				lowerStarts[first]! + (nextRow.cells[first]!.gridSpan ?? 1) <= uStart
			)
				first++;
			for (let nc = first; nc < nextRow.cells.length; nc++) {
				const lower = nextRow.cells[nc]!;
				const lStart = lowerStarts[nc]!;
				if (lStart >= uEnd) break;
				if (lower.verticalMerge === 'continue') continue;
				const lEnd = lStart + (lower.gridSpan ?? 1);
				if (lEnd <= uStart) continue;
				const winner = strongerBorder(upper.borders?.bottom, lower.borders?.top);
				setSide(upper, 'bottom', winner);
				setSide(lower, 'top', winner);
			}
		}
	}
}

/** `sums[i]` is the width of the first `i` grid columns, added left to right. */
function gridPrefixSums(grid: readonly number[]): number[] {
	const sums: number[] = new Array(grid.length + 1);
	let total = 0;
	sums[0] = 0;
	for (let i = 0; i < grid.length; i++) sums[i + 1] = total += grid[i]!;
	return sums;
}

/** Spans up to this many columns are summed directly, which keeps their float result exact. */
const DIRECT_SPAN_SUM = 16;

/** Width of `span` grid columns from `start`, past the grid end counting nothing. */
function spanWidth(grid: readonly number[], sums: readonly number[], start: number, span: number) {
	if (start === 0) return sums[Math.min(span, grid.length)]!;
	if (span <= DIRECT_SPAN_SUM) {
		let width = 0;
		for (let i = start; i < start + span && i < grid.length; i++) width += grid[i]!;
		return width;
	}
	const from = Math.min(start, grid.length);
	return sums[Math.min(start + span, grid.length)]! - sums[from]!;
}
