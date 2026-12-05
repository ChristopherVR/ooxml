import { rowSpanOf, tableGrid } from '../table-grid';
import { gridPrefixSums, spanWidth } from './grid-sums';
import { spanOf } from '../table-grid';
import {
	resolveCellVisuals,
	resolveThemeColorReference,
	twips,
	twipsToPixels,
	type DocumentModel,
	type Paragraph,
	type Table,
	type TableBorderSide,
} from '../index';
import {
	resolveTableStyleFormattingCached,
	bandingTableLook,
	tableLookForRow,
	tableStyleRegionMask,
} from '../resolve-table';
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
import { contextualSpacingTwips, contextualStyleId } from '../contextual-spacing';
import { isEmptyParagraph } from '../paragraph-content';
import { fontOf } from './paragraph-tokens';
import { sameList } from './keep-rules';
import { NO_TWIPS, ptToPx } from './units';
import type { TableLook, TableStyleConditionalFormatting } from '../table-model';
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

/** Word drops automatic spacing at cell edges and compares the final paragraph with the end mark. */
function applyCellParagraphSpacing(
	blocks: (LayoutParagraph | LayoutTable)[],
	defaultStyle: { styleId: string },
): (LayoutParagraph | LayoutTable)[] {
	const withStyle = (paragraph: LayoutParagraph) =>
		paragraph.styleId ? paragraph : { ...paragraph, styleId: defaultStyle.styleId };
	const asParagraph = (block: LayoutParagraph | LayoutTable | undefined) =>
		block?.kind === 'paragraph' ? withStyle(block) : undefined;
	return blocks.map((block, index) => {
		if (block.kind !== 'paragraph') return block;
		const previous = asParagraph(blocks[index - 1]);
		const atEnd = index + 1 === blocks.length;
		const following = asParagraph(blocks[index + 1]);
		// An automatic space also goes next to an item of the same list, as in the body.
		const autoBefore =
			block.autoSpacing?.before && (index === 0 || (!!previous && sameList(previous, block)));
		const autoAfter =
			block.autoSpacing?.after && (atEnd || (!!following && sameList(block, following)));
		if (!autoBefore && !autoAfter && !block.contextualSpacing && !previous?.contextualSpacing)
			return block;
		const next = atEnd ? defaultStyle : following;
		const { beforeTwips, afterTwips } = contextualSpacingTwips(previous, withStyle(block), next);
		const before = autoBefore ? 0 : beforeTwips;
		const after = autoAfter ? 0 : afterTwips;
		return {
			...block,
			...(before !== undefined ? { spacingBeforeTwips: twips(before) } : {}),
			...(after !== undefined ? { spacingAfterTwips: twips(after) } : {}),
		};
	});
}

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
	const thinStroke = preserveSingleWidth && (style === 'solid' || side.style === 'dashSmallGap');
	// `sz` is in eighths of a point; a compound border takes the sum of its bands and gaps.
	const widthPx = compound
		? compound.reduce((sum, width) => sum + width, 0)
		: Math.max(
				style === 'double' ? 3 : thinStroke ? 0 : 1,
				(((side.sizeEighthPoints ?? 4) / 8) * 96) / 72,
			);
	const result: LayoutBorder = {
		widthPx,
		style,
		color: themed ?? hex ?? '#000000',
		...(side.style === 'dashSmallGap' ? { shortDash: true } : {}),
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
	parentLayout?: NonNullable<Table['layout']>,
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
	const merges = tableGrid(table, { allowTrailingGaps: true });
	const hasVerticalMerge = table.rows.some((row) =>
		row.some((cell) => cell.verticalMerge === 'continue'),
	);
	const profile = compatibilityProfile(model);
	const addSpacing = addsParagraphSpacing(profile);
	// Default cell margins: the table's own, its style chain, then the default table style.
	const tableMargins = resolveTableCellMargins(table, model.tableStyles);
	const defaultPadding = cellPaddingPx(tableMargins);
	// Legacy Word aligns top-level tables by the first cell's text, including when no mode was saved.
	const firstRow = table.rows[0];
	const legacyCellPadding = (cell: Table['rows'][number][number] | undefined) =>
		profile.generation === 'legacy' && cell
			? cellPaddingPx({ ...tableMargins, ...rowOverrides[0]?.cellMargins, ...cell.margins })
			: undefined;
	const firstCellLeftMarginPx = legacyCellPadding(firstRow?.[0])?.left ?? 0;
	const lastCellRightMarginPx = table.floating
		? (legacyCellPadding(firstRow?.at(-1))?.right ?? 0)
		: 0;
	const outerCellMarginsPx =
		firstCellLeftMarginPx || lastCellRightMarginPx
			? { left: firstCellLeftMarginPx, right: lastCellRightMarginPx }
			: undefined;
	const alignFirstCellText =
		profile.generation === 'legacy' &&
		(profile.mode !== undefined || indent !== undefined) &&
		parentLayout === undefined &&
		!table.floating &&
		(!table.alignment || table.alignment === 'left');
	const effectiveIndentPx =
		(indent ? twipsToPx(indent) : 0) - (alignFirstCellText ? firstCellLeftMarginPx : 0);
	const styleByMask = new Map<number, TableStyleConditionalFormatting>();
	const defaultParagraphStyle = {
		styleId: contextualStyleId({}, model.paragraphStyles) ?? 'Normal',
	};
	const tableStyleFor = (
		rowIndex: number,
		start: number,
		look: TableLook,
	): TableStyleConditionalFormatting => {
		if (!table.style || !model.tableStyles) return {};
		const mask = tableStyleRegionMask(
			bandingTableLook(look, table.style, model.tableStyles),
			rowIndex,
			table.rows.length,
			start,
			columnCount,
		);
		let cached = styleByMask.get(mask);
		if (!cached) {
			cached = resolveTableStyleFormattingCached(
				table.style,
				model.tableStyles,
				look,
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
		// Leftmost match: a zero-span cell shares its start with the next one, and the first wins.
		let low = 0;
		let high = starts.length - 1;
		let found = -1;
		while (low <= high) {
			const mid = (low + high) >> 1;
			const at = starts[mid]!;
			if (at === gridIndex) found = mid;
			if (at < gridIndex) low = mid + 1;
			else high = mid - 1;
		}
		return found < 0 ? undefined : table.rows[rowIndex]?.[found];
	};
	let mergedRowParagraph: LayoutParagraph | undefined;
	const rows: LayoutTableRow[] = table.rows.map((row, rowIndex) => {
		const look = tableLookForRow(table, rowIndex);
		const overrides = rowOverrides[rowIndex];
		const layout = rowLayout(table.rowProperties?.[rowIndex]);
		const defaultMergeMark =
			layout.heightRule !== 'exact' &&
			merges &&
			row.some((cell) => cell.hideMark) &&
			row.every((cell, index) => {
				const entry = merges.rows[rowIndex]?.[index];
				return cell.verticalMerge === 'continue' || (entry && rowSpanOf(merges, entry) > 1);
			});
		let mergedRowTopBorderPx = 0;
		const tableBorders = overrides?.borders
			? { ...table, borders: { ...table.borders, ...overrides.borders } }
			: table;
		return {
			...layout,
			...(autofit && layoutFor(rowIndex) === 'fixed' ? { fixedGrid: true as const } : {}),
			cells: row.map((cell, cellIndex): LayoutTableCell => {
				const start = expectDefined(gridIndexes[rowIndex]?.[cellIndex], 'table cell grid index');
				const span = cell.gridSpan ?? 1;
				const tableStyle = tableStyleFor(rowIndex, start, look);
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
					const declaredTop = border(visuals.borders.top, model.theme, true);
					if (defaultMergeMark)
						mergedRowTopBorderPx = Math.max(mergedRowTopBorderPx, declaredTop?.widthPx ?? 0);
					const top = cell.verticalMerge === 'continue' ? undefined : declaredTop;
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
				// Layout can size a valid merge even if a different row prevents structure edits.
				let rowSpan = 1;
				if (cell.verticalMerge === 'restart') {
					for (let index = rowIndex + 1; index < table.rows.length; index++) {
						const below = cellAt(index, start);
						if (below?.verticalMerge !== 'continue' || spanOf(below) !== span) break;
						rowSpan++;
					}
				}
				const blocks = cellSourceBlocks(cell);
				const first = blocks[0];
				const last = blocks.at(-1);
				const nestedTableEnd = blocks.at(-2)?.type === 'table';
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
					adapted.inTableCell = true;
					if (last?.id !== paragraph.id) return adapted;
					if (cell.hideMark) return { ...adapted, hideCellEndMark: true };
					if (
						!nestedTableEnd ||
						!isEmptyParagraph(paragraph) ||
						adapted.runs.some((run) => run.text || run.object || run.breakAfter)
					)
						return adapted;
					// Word gives the required empty paragraph immediately after a nested table no
					// layout height, but writes its mark as a half-point space in the PDF.
					return {
						...adapted,
						emptyLineFont: {
							...(adapted.emptyLineFont ?? fontOf({ text: '' })),
							sizePx: ptToPx(0.5),
						},
						spacingBeforeTwips: NO_TWIPS,
						spacingAfterTwips: NO_TWIPS,
						lineSpacingRule: 'exact',
						lineSpacingTwips: NO_TWIPS,
					};
				};
				const cellBlocks = applyCellParagraphSpacing(
					blocks.map((block) =>
						block.type === 'paragraph'
							? adaptCellParagraph(block)
							: adaptTable(block, model, adaptParagraph, layoutFor(rowIndex) ?? 'fixed'),
					),
					defaultParagraphStyle,
				);
				const textRotation =
					!table.floating &&
					parentLayout === undefined &&
					cellBlocks.every(
						(block) =>
							block.kind === 'paragraph' && !block.floats?.length && !block.footnotes?.length,
					)
						? cell.textDirection === 'tbRl'
							? 90
							: cell.textDirection === 'btLr'
								? 270
								: undefined
						: undefined;
				return {
					paragraphs: cellBlocks.filter((block) => block.kind === 'paragraph'),
					...(cell.gridSpan !== undefined ? { gridSpan: cell.gridSpan } : {}),
					...(cell.verticalMerge ? { verticalMerge: cell.verticalMerge } : {}),
					...(rowSpan > 1 ? { rowSpan } : {}),
					...(cell.sourceBlocks ? { blocks: cellBlocks } : {}),
					...(width !== undefined ? { widthPx: width } : {}),
					...(grid && xPx !== undefined ? { xPx } : {}),
					...(cell.widthTwips ? { preferredWidthPx: twipsToPx(cell.widthTwips) } : {}),
					...(cell.widthPercent ? { preferredFraction: cell.widthPercent } : {}),
					...(cell.noWrap ? { noWrap: true as const } : {}),
					...(addSpacing ? { addParagraphSpacing: true as const } : {}),
					padding,
					...(borders ? { borders } : {}),
					...(fill ? { shading: fill } : {}),
					...(textRotation ? { textRotation } : {}),
					// `both` (vertically justified) has no layout support yet and renders as top, as before.
					...(cell.verticalAlign
						? { verticalAlign: cell.verticalAlign === 'both' ? 'top' : cell.verticalAlign }
						: {}),
				};
			}),
			...(defaultMergeMark
				? {
						mergedRowMark: {
							paragraph: (mergedRowParagraph ??= adaptParagraph({
								type: 'paragraph',
								id: '',
								runs: [],
							})),
							topBorderPx: mergedRowTopBorderPx,
						},
					}
				: {}),
		};
	});
	resolveSharedCellBorders(rows, gridIndexes);
	return {
		kind: 'table',
		id: table.id,
		...(grid ? { widthPx: grid.reduce((sum, width) => sum + width, 0) } : {}),
		...(effectiveIndentPx ? { indentPx: effectiveIndentPx } : {}),
		...(alignFirstCellText ? { alignFirstCellText: true } : {}),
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
						...(parentLayout === 'autofit'
							? { fitParentCell: true as const }
							: autofitOverhangsCellMargins(profile)
								? { legacyMargins: true }
								: {}),
					},
				}
			: {}),
		...(table.floating
			? {
					floating: {
						...floatingFrame(
							table.floating,
							parentLayout === undefined ? outerCellMarginsPx : undefined,
						),
						...(table.floating.horizontalAnchor === 'margin' &&
							!table.floating.xAlign &&
							table.floating.xTwips === undefined &&
							firstCellLeftMarginPx !== 0 && { offsetXPx: -firstCellLeftMarginPx }),
						...(model.doNotBreakWrappedTables ? { keepWhole: true as const } : {}),
					},
				}
			: {}),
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
