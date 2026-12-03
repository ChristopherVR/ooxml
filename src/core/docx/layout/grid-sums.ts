// Running sums over table grid columns, so a wide span costs O(1) instead of its width.

/** `sums[i]` is the width of the first `i` grid columns, added left to right. */
export function gridPrefixSums(grid: readonly number[]): number[] {
	const sums: number[] = new Array(grid.length + 1);
	let total = 0;
	sums[0] = 0;
	for (let i = 0; i < grid.length; i++) sums[i + 1] = total += grid[i]!;
	return sums;
}

/** Spans up to this many columns are summed directly, which keeps their float result exact. */
export const DIRECT_SPAN_SUM = 16;

/** Width of `span` grid columns from `start`, past the grid end counting nothing. */
export function spanWidth(
	grid: readonly number[],
	sums: readonly number[],
	start: number,
	span: number,
) {
	if (start === 0) return sums[Math.min(span, grid.length)]!;
	if (span <= DIRECT_SPAN_SUM) {
		let width = 0;
		for (let i = start; i < start + span && i < grid.length; i++) width += grid[i]!;
		return width;
	}
	const from = Math.min(start, grid.length);
	return sums[Math.min(start + span, grid.length)]! - sums[from]!;
}
