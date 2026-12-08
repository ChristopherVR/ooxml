// Shares a table width between AutoFit columns (see table-autofit.ts for the measured rules).

export interface AutofitColumn {
	/** Content minimum and maximum, cell margins included (CSS pixels, whole twips). */
	minPx: number;
	maxPx: number;
	/** The largest preferred width (`w:tcW` dxa) of the column's cells. */
	preferredPx?: number;
	/** The largest preferred percentage (`w:tcW` pct) as a fraction of the table width. */
	preferredFraction?: number;
	/** The widest left plus right cell margin in the column (part of `minPx`). */
	marginPx?: number;
}

/** A percentage-width cell that covers one or more adjacent grid columns. */
export interface AutofitPercentSegment {
	span: number;
	fraction: number;
}

export interface AutofitTarget {
	/** Repeated cell geometry whose authored percentage spans can be kept intact. */
	percentSegments?: AutofitPercentSegment[];
	/** Room in the text column. */
	availablePx: number;
	/** The table's preferred width (`w:tblW` dxa or pct), when it has one. */
	targetPx?: number;
	/**
	 * Room for an automatic-width table whose columns all have percentage widths, when it differs
	 * from `availablePx`: under the legacy cell margins, both outer cell margins of the text column.
	 */
	percentRoomPx?: number;
	/**
	 * Room the columns' longest words may not push the table past: Word breaks the words instead
	 * (absent when the table's own width reaches the text column, where the words widen it).
	 */
	wrapWithinPx?: number;
}

const toTwips = (px: number) => Math.round(px * 15);

/** Moves each column from `from` towards `to` by the same fraction so that they add up to `total`. */
function interpolate(from: number[], to: number[], total: number): number[] {
	const low = from.reduce((sum, value) => sum + value, 0);
	const high = to.reduce((sum, value) => sum + value, 0);
	const k = high > low ? Math.min(1, Math.max(0, (total - low) / (high - low))) : 0;
	return from.map((value, index) => value + (to[index]! - value) * k);
}

/** Whole twips that keep the rounded total (largest remainders take the spare twips). */
function roundToTotal(widths: number[]): number[] {
	const total = Math.round(widths.reduce((sum, value) => sum + value, 0));
	const floors = widths.map(Math.floor);
	let spare = total - floors.reduce((sum, value) => sum + value, 0);
	const order = widths
		.map((value, index) => ({ index, rest: value - Math.floor(value) }))
		.sort((a, b) => b.rest - a.rest);
	for (const { index } of order) {
		if (spare <= 0) break;
		floors[index]! += 1;
		spare -= 1;
	}
	return floors;
}

/**
 * Caps the widest columns at one common width so that they add up to `total`: narrow columns keep
 * their minimum and only the columns that need more than their share give way.
 */
export function capToTotal(widths: number[], total: number): number[] {
	if (!widths.length || total <= 0) return widths.map(() => 0);
	const sorted = [...widths].sort((a, b) => a - b);
	let rest = total;
	let cap = total / widths.length;
	for (const [index, width] of sorted.entries()) {
		cap = rest / (sorted.length - index);
		if (width > cap) break;
		rest -= width;
	}
	return widths.map((width) => Math.min(width, cap));
}

/**
 * The width of an automatic-width table whose every column has a percentage width: the narrowest
 * table in which each column's share holds its content at its maximum, within the text column.
 * Word then lays the table out at that width, as if it were the table's preferred width, so
 * shares that add up to less than the whole grow in proportion.
 */
function percentTableWidth(
	contentMax: number[],
	fractions: number[],
	available: number,
): number | undefined {
	if (!fractions.every((fraction) => fraction > 0)) return undefined;
	const need = Math.max(...contentMax.map((width, index) => width / fractions[index]!));
	return Math.min(available, need);
}

/**
 * Columns whose longest words do not fit the room: Word keeps each column's cell margins and
 * shares the rest in proportion to those words (measured, `table-word-layout` q17-q19).
 */
function breakWords(min: number[], margins: number[], room: number): number[] {
	const content = min.map((value, index) => Math.max(0, value - margins[index]!));
	const total = content.reduce((acc, value) => acc + value, 0);
	const left = Math.max(0, room - margins.reduce((acc, value) => acc + value, 0));
	return roundToTotal(
		content.map(
			(value, index) => margins[index]! + (total > 0 ? (left * value) / total : left / min.length),
		),
	);
}

/**
 * Where every row uses the same cell boundaries, a spanning cell can keep its whole percentage
 * share. Word uses the final cell for the remainder when all cells still fit their content.
 */
function percentSegmentWidths(
	segments: AutofitPercentSegment[],
	min: number[],
	contentMax: number[],
	tableWidth: number,
): number[] | undefined {
	const result: number[] = [];
	let start = 0;
	let remaining = tableWidth;
	for (const [index, { span, fraction }] of segments.entries()) {
		const end = start + span;
		const width = index === segments.length - 1 ? remaining : Math.round(tableWidth * fraction);
		const ownMin = min.slice(start, end);
		const minTotal = ownMin.reduce((sum, value) => sum + value, 0);
		if (width < minTotal) return undefined;
		const weights = contentMax.slice(start, end).map((value, i) => value - ownMin[i]!);
		const weightTotal = weights.reduce((sum, value) => sum + value, 0);
		for (const part of roundToTotal(
			ownMin.map((value, i) => {
				const share = weightTotal > 0 ? weights[i]! / weightTotal : 1 / span;
				return value + (width - minTotal) * share;
			}),
		))
			result.push(part);
		remaining -= width;
		start = end;
	}
	return result;
}

/** Column widths in whole twips. */
export function distributeColumns(columns: AutofitColumn[], target: AutofitTarget): number[] {
	if (!columns.length) return [];
	const available = toTwips(target.availablePx);
	const min = columns.map((column) => toTwips(column.minPx));
	const contentMax = columns.map((column, index) => Math.max(min[index]!, toTwips(column.maxPx)));
	// A percentage column takes its share of the table width; an automatic-width table is as wide
	// as the other columns at their maximum need, within the text column.
	const fractions = columns.map((column) =>
		column.preferredPx === undefined ? (column.preferredFraction ?? 0) : 0,
	);
	const tableWidth =
		target.targetPx !== undefined
			? toTwips(target.targetPx)
			: percentTableWidth(
					contentMax,
					fractions,
					target.percentRoomPx === undefined ? available : toTwips(target.percentRoomPx),
				);
	if (target.targetPx !== undefined && tableWidth !== undefined && target.percentSegments) {
		const widths = percentSegmentWidths(target.percentSegments, min, contentMax, tableWidth);
		if (widths) return widths;
	}
	const fractionSum = Math.min(
		0.99,
		fractions.reduce((sum, value) => sum + value, 0),
	);
	const percentBase =
		tableWidth ??
		Math.min(
			available,
			columns.reduce(
				(sum, column, index) =>
					fractions[index]
						? sum
						: sum + Math.max(contentMax[index]!, toTwips(column.preferredPx ?? 0)),
				0,
			) /
				(1 - fractionSum),
		);
	const preferred = columns.map((column, index) =>
		column.preferredPx !== undefined
			? toTwips(column.preferredPx)
			: fractions[index]
				? fractions[index]! * percentBase
				: undefined,
	);
	const fixed = preferred.map((value) => value !== undefined);
	const max = contentMax.map((value, index) =>
		fixed[index] ? Math.max(min[index]!, preferred[index]!) : value,
	);
	const sum = (values: number[]) => values.reduce((acc, value) => acc + value, 0);
	const limit = tableWidth ?? available;
	// A preferred table width below the content minimum gives way to the minimum: Word widens
	// auto-fit columns to their longest unbreakable word (or noWrap line), even past margins (#591, #592).
	if (sum(min) >= limit) {
		const ceiling = target.wrapWithinPx === undefined ? undefined : toTwips(target.wrapWithinPx);
		if (ceiling !== undefined && sum(min) > ceiling)
			return breakWords(
				min,
				columns.map((column) => toTwips(column.marginPx ?? 0)),
				ceiling,
			);
		return roundToTotal(min);
	}
	if (sum(max) <= limit) {
		if (tableWidth === undefined) return roundToTotal(max);
		// A table wider than its content grows the automatic columns in proportion to their
		// maximum (every column, when all have a preferred width), in equal shares when they are
		// empty (a column that only merged cells cover).
		const grow = fixed.every(Boolean) ? fixed.map(() => true) : fixed.map((value) => !value);
		const growing = sum(max.filter((_, index) => grow[index]));
		const growCount = grow.filter(Boolean).length;
		const extra = tableWidth - sum(max);
		return roundToTotal(
			max.map((value, index) =>
				grow[index] ? value + (growing > 0 ? (extra * value) / growing : extra / growCount) : value,
			),
		);
	}
	// Shrink the automatic columns first; preferred widths give way only when those are at minimum.
	const pick = (values: number[], wanted: boolean) =>
		values.map((value, index) => (fixed[index] === wanted ? value : 0));
	const fixedMax = sum(pick(max, true));
	const autoMin = sum(pick(min, false));
	const widths =
		fixedMax + autoMin <= limit
			? interpolate(pick(min, false), pick(max, false), limit - fixedMax).map((value, index) =>
					fixed[index] ? max[index]! : value,
				)
			: interpolate(pick(min, true), pick(max, true), limit - autoMin).map((value, index) =>
					fixed[index] ? value : min[index]!,
				);
	return roundToTotal(widths);
}
