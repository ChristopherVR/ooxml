import { groupedBorderSides, type ParagraphBorderJoin } from '../paragraph-border-groups';
import { cellBoxWidths, readCellSpacingView } from './cell-spacing-view';
import { isPercentageShading, percentageShadingColor } from '../percentage-shading';
// Visual rendering helpers for table/cell borders, shading and layout.
// Direct margins, borders and shading are edited in the shared editor;
// inherited visual formatting is kept separate from direct document formatting.
interface BorderSide {
	style?: string;
	sizeEighthPoints?: number;
	color?: string;
	shadow?: boolean;
}
interface Borders {
	top?: BorderSide;
	bottom?: BorderSide;
	left?: BorderSide;
	right?: BorderSide;
	insideH?: BorderSide;
	insideV?: BorderSide;
}

// The attributes are JSON that a co-author can write, so only a checked colour, number or style
// name goes into style text.
const cssHex = (value: unknown): string | undefined =>
	typeof value === 'string' && /^#?[0-9a-f]{6}$/i.test(value)
		? `#${value.replace(/^#/, '')}`
		: undefined;
const finite = (value: unknown): number => (Number.isFinite(value) ? (value as number) : 0);

const NONE_STYLES = new Set(['none', 'nil']);
function cssBorderStyle(style: unknown): string {
	if (typeof style !== 'string' || !style || NONE_STYLES.has(style)) return 'none';
	if (style === 'double') return 'double';
	if (style.toLowerCase().includes('dot')) return 'dotted';
	if (style.toLowerCase().includes('dash')) return 'dashed';
	return 'solid';
}
export function cssBorderSide(side: BorderSide | undefined): string | null {
	if (!side || NONE_STYLES.has(side.style ?? '')) return null;
	const widthPx = Math.max(1, Math.round((finite(side.sizeEighthPoints) / 8) * (4 / 3)));
	return `${widthPx}px ${cssBorderStyle(side.style)} ${cssHex(side.color) ?? '#000000'}`;
}

export function parseBordersJson(value: unknown): Borders | undefined {
	if (typeof value !== 'string' || !value) return undefined;
	try {
		return JSON.parse(value) as Borders;
	} catch {
		return undefined;
	}
}

const twipsPx = (value: unknown): string | null =>
	Number.isSafeInteger(value) ? `${Number(value) / 15}px` : null;

/** Where a side of a table or a cell is drawn: a right-to-left table is mirrored. */
const drawnSide = (side: 'top' | 'right' | 'bottom' | 'left', mirrored: unknown) =>
	!mirrored || side === 'top' || side === 'bottom' ? side : side === 'left' ? 'right' : 'left';

export function tableStyle(attrs: Record<string, unknown>): string {
	const borders = parseBordersJson(attrs.borders);
	// The table's own alignment and indent win; its style's apply when it sets none.
	const alignment = attrs.alignment ?? attrs.styleAlignment;
	const indent = attrs.indentTwips ?? attrs.styleIndentTwips;
	const margins = marginValues(attrs.cellMargins);
	const spaced = readCellSpacingView(attrs.cellSpacingView);
	const declarations = [
		...(spaced
			? [
					`border-collapse:separate;border-spacing:${(2 * spaced.twips) / 15}px`,
					cssHex(spaced.fill) && `background-color:${cssHex(spaced.fill)}`,
					...(['top', 'right', 'bottom', 'left'] as const).map((side) => {
						const line = cssBorderSide(spaced.borders?.[side]);
						return line && `border-${drawnSide(side, attrs.rightToLeft)}:${line}`;
					}),
				]
			: ['border-collapse:collapse']),
		twipsPx(attrs.widthTwips) && `width:${twipsPx(attrs.widthTwips)}`,
		typeof attrs.widthPercent === 'number' &&
			Number.isFinite(attrs.widthPercent) &&
			`width:${attrs.widthPercent * 100}%`,
		attrs.tableLayout === 'fixed' && 'table-layout:fixed',
		attrs.tableLayout === 'autofit' && 'table-layout:auto',
		attrs.tableLayout === 'autofit' &&
			attrs.widthPercent === null &&
			attrs.widthTwips === null &&
			'width:max-content;max-width:100%',
		// Without a width of its own a fixed table is as wide as its columns.
		attrs.tableLayout === 'fixed' &&
			!attrs.widthPercent &&
			!attrs.widthTwips &&
			twipsPx(gridWidth(attrs)) &&
			`width:${twipsPx(gridWidth(attrs))}`,
		alignment === 'center' && 'margin-left:auto;margin-right:auto',
		// The rows of a right-to-left table start at the right, and so do `left` and the indent.
		alignment !== 'center' &&
			(alignment === 'right') !== Boolean(attrs.rightToLeft) &&
			'margin-left:auto',
		twipsPx(indent) &&
			alignment !== 'center' &&
			alignment !== 'right' &&
			`margin-${attrs.rightToLeft ? 'right' : 'left'}:${twipsPx(indent)}`,
		// Cells without their own resolved borders (e.g. a table inserted in the editor) draw the
		// table's inside line; tables with no border information fall back to dashed gridlines.
		borders && `--dve-cell-border:${cssBorderSide(borders.insideH ?? borders.top) ?? 'none'}`,
		// Cells without their own margins use the table's (`w:tblCellMar`).
		...(['top', 'right', 'bottom', 'left'] as const).map(
			(side) => `--dve-cell-padding-${side}:${margins[side] ?? DEFAULT_CELL_MARGINS[side] / 15}px`,
		),
	].filter(Boolean);
	return declarations.join(';');
}

/** The columns a table is drawn with, in twips: those of its layout, else those of its grid. */
function gridWidths(source: unknown): number[] | undefined {
	if (typeof source !== 'string') return undefined;
	try {
		const grid: unknown = JSON.parse(source);
		return Array.isArray(grid) &&
			grid.length &&
			grid.every((width) => Number.isFinite(width) && width > 0)
			? grid
			: undefined;
	} catch {
		return undefined;
	}
}

const gridWidth = (attrs: Record<string, unknown>): number | undefined =>
	(gridWidths(attrs.layoutGrid) ?? gridWidths(attrs.grid))?.reduce((sum, width) => sum + width, 0);

/**
 * The table grid's column widths in CSS pixels (`w:tblGrid`, as JSON in `attrs.grid`), when it
 * has one positive width per column. Word sizes columns from the grid; a cell's own preferred
 * width (`w:tcW`) can be stale (some generators write the table width on every cell), so a view
 * that set columns from the cells could draw the table wider than the page. With cell spacing the
 * grid also holds the space around the cells, which the columns of a CSS table leave out.
 */
export function tableGridColumns(
	attrs: Record<string, unknown>,
	columnCount: number,
): number[] | null {
	// Inserting or deleting a column leaves the layout grid behind until the table is laid out again.
	for (const source of [attrs.layoutGrid, attrs.grid]) {
		const grid = gridWidths(source);
		if (grid?.length === columnCount)
			return cellBoxWidths(grid, readCellSpacingView(attrs.cellSpacingView)).map(
				(width) => width / 15,
			);
	}
	return null;
}

/** Word's default cell margins: none above/below, 0.075" (108 twips) left and right. */
const DEFAULT_CELL_MARGINS = { top: 0, bottom: 0, left: 108, right: 108 };

function marginValues(value: unknown): Partial<typeof DEFAULT_CELL_MARGINS> {
	return Object.fromEntries(
		Object.entries(marginTwips(value))
			.filter(([, twips]) => Number.isFinite(twips))
			.map(([key, twips]) => [key, Number(twips) / 15]),
	);
}

/** A margins JSON attribute as an object, or an empty one. */
function marginTwips(value: unknown): Record<string, unknown> {
	if (typeof value !== 'string' || !value) return {};
	try {
		const parsed: unknown = JSON.parse(value);
		return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : {};
	} catch {
		return {};
	}
}

function cellPadding(value: unknown): string {
	const margins = marginValues(value);
	return `padding:${(['top', 'right', 'bottom', 'left'] as const)
		.map((side) =>
			margins[side] === undefined
				? `var(--dve-cell-padding-${side}, ${DEFAULT_CELL_MARGINS[side] / 15}px)`
				: `${margins[side]}px`,
		)
		.join(' ')}`;
}

export function tableCellStyle(attrs: Record<string, unknown>): string {
	const shading = cssHex(attrs.shadingFill);
	const borders = parseBordersJson(attrs.borders);
	const shadow = borders && borderShadowCss(borders);
	// Word aligns cell content to the top unless `w:vAlign` says otherwise.
	const align = attrs.verticalAlign ?? attrs.styleVerticalAlign;
	const verticalAlign = align === 'center' ? 'middle' : align === 'bottom' ? 'bottom' : 'top';
	const declarations = [
		cellPadding(
			attrs.styleMargins
				? JSON.stringify({ ...marginTwips(attrs.styleMargins), ...marginTwips(attrs.margins) })
				: attrs.margins,
		),
		`vertical-align:${verticalAlign}`,
		shadow && `box-shadow:${shadow}`,
		twipsPx(attrs.widthTwips) && `width:${twipsPx(attrs.widthTwips)}`,
		// Draft's stylesheet keeps cells at least 44px wide (#322); a narrower preferred width wins,
		// or an auto-fit grid of narrow columns runs past the paper (#713).
		twipsPx(attrs.widthTwips) && `min-width:min(44px, ${twipsPx(attrs.widthTwips)})`,
		shading && `background-color:${shading}`,
		...(['top', 'bottom', 'left', 'right'] as const).map(
			(side) =>
				borders &&
				(cssBorderSide(borders[side])
					? `border-${drawnSide(side, attrs.mirrored)}:${cssBorderSide(borders[side])}`
					: `border-${drawnSide(side, attrs.mirrored)}-style:none`),
		),
	].filter(Boolean);
	return declarations.join(';');
}

/** Where a paragraph sits in its border group, and the spacing drawn inside the shared box. */
export interface ParagraphBoxGroup extends ParagraphBorderJoin {
	/** Paragraph spacing below the text that falls inside the group's box, in px. */
	readonly insideBelowPx?: number;
}

type ParagraphBorderLine = BorderSide & { spacePoints?: number };

const pointsPx = (points: unknown) => (finite(points) * 4) / 3;
const linePx = (line: string) => Number.parseFloat(line);

/**
 * CSS for paragraph borders (`w:pBdr`) and shading: each side's line plus its `w:space` gap as
 * padding, so the text keeps its position and the border sits outside it as in Word. Paragraphs
 * of one border group (`group`, see `paragraphBorderJoins`) share one box: the joined edges lose
 * their line (or draw the `between` line), the spacing between them moves inside the box so the
 * sides and shading run through it, and a `w:shadow` falls along the group's right and bottom.
 */
export function paragraphBoxCss(
	borders: unknown,
	fill: unknown,
	pattern?: unknown,
	group?: ParagraphBoxGroup,
): string[] {
	const parsed = (typeof borders === 'string' ? parseBordersJson(borders) : borders) as
		| Partial<Record<'top' | 'bottom' | 'left' | 'right' | 'between', ParagraphBorderLine>>
		| undefined;
	const between = cssBorderSide(parsed?.between) ? parsed?.between : undefined;
	const join = group ?? { joinPrevious: false, joinNext: false };
	const { top, bottom, left, right } = parsed ?? {};
	const sides = groupedBorderSides<ParagraphBorderLine>(
		{
			...(top ? { top } : {}),
			...(bottom ? { bottom } : {}),
			...(left ? { left } : {}),
			...(right ? { right } : {}),
		},
		between,
		join,
	);
	const padding = { top: 0, bottom: 0, left: 0, right: 0 };
	const css: string[] = [];
	for (const side of ['top', 'bottom', 'left', 'right'] as const) {
		const line = cssBorderSide(sides[side]);
		// The paragraph's own style may draw the side a group drops; a group overrides it.
		if (!line && group) css.push(`border-${side}:none`);
		if (!line) continue;
		css.push(`border-${side}:${line}`);
		padding[side] = pointsPx(sides[side]!.spacePoints);
	}
	// Word leaves the between line's `w:space` under the paragraph above it as well.
	if (join.joinNext && between) padding.bottom = pointsPx(between.spacePoints);
	padding.bottom += finite(group?.insideBelowPx);
	for (const side of ['top', 'bottom', 'left', 'right'] as const)
		if (padding[side] || group) css.push(`padding-${side}:${padding[side]}px`);
	const shadow = borderShadowCss(sides, join);
	if (shadow || group) css.push(`box-shadow:${shadow ?? 'none'}`);
	const shading = cssHex(
		percentageShadingColor(
			typeof fill === 'string' ? fill : undefined,
			isPercentageShading(pattern) ? pattern : undefined,
		),
	);
	if (shading) css.push(`background-color:${shading}`);
	return css;
}

/**
 * `w:shadow` as box shadows: a strip as wide as the right line along the right edge of every
 * paragraph of the group, and one as high as the bottom line under the last, offset by its width.
 */
export function borderShadowCss(
	sides: Borders,
	join: ParagraphBorderJoin = { joinPrevious: false, joinNext: false },
): string | undefined {
	const strip = (side: 'right' | 'bottom') => {
		const line = sides[side]?.shadow ? cssBorderSide(sides[side]) : null;
		return line ? { width: linePx(line), color: line.split(' ').slice(2).join(' ') } : undefined;
	};
	const right = strip('right');
	const bottom = join.joinNext ? undefined : strip('bottom');
	// One offset copy of a lone box draws both strips, the right one starting below its top line.
	if (
		right &&
		bottom &&
		!join.joinPrevious &&
		right.width === bottom.width &&
		right.color === bottom.color
	)
		return `${right.width}px ${right.width}px 0 0 ${right.color}`;
	const shadows: string[] = [];
	if (right) shadows.push(`${right.width}px 0 0 0 ${right.color}`);
	if (bottom) shadows.push(`${right ? bottom.width : 0}px ${bottom.width}px 0 0 ${bottom.color}`);
	return shadows.length ? shadows.join(',') : undefined;
}
