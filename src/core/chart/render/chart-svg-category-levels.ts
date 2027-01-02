// The parents of a multi-level category axis: one row per outer level under the leaf labels, or one
// column to their left beside horizontal bars, each parent centred over the run of categories it
// covers. A data table shows the same rows in its header. The text stays upright, and the distances
// are ours, not measured from Office. A parent is cached only where its run starts, so a repeated
// parent under another ancestor starts a run of its own.
import type { ChartViewModel } from './chart-view';

type DrawLabel = (x: number, y: number, label: string, width: number) => string;

/**
 * The levels to draw, leaf first, or `undefined` to label each category with its joined path, when
 * the axis switches multi-level labels off (`c:noMultiLvlLbl`) or there is only one level.
 */
export const drawnCategoryLevels = (model: ChartViewModel): string[][] | undefined =>
	model.axes?.category?.source.noMultiLevelLabels !== true &&
	(model.categoryLevels?.length ?? 0) > 1
		? model.categoryLevels
		: undefined;

/**
 * What the parents may take of `free`, the extent of the plot without them: at most a third of the
 * chart area's `room`, and never so much that the plot keeps less than a quarter of it.
 */
export const categoryParentRoom = (room: number, free: number): number =>
	Math.min(room / 3, free - room / 4);

/** The leaves and the parents nearest them that fit `room`; the outermost levels go first. */
export const fitCategoryLevels = (levels: string[][], room: number, row: number): string[][] =>
	levels.slice(0, 1 + Math.max(0, Math.floor(room / row)));

/** The height of one parent row, and the least width of a column. */
export const categoryLevelRow = (fontSize: number): number => fontSize * 1.5;

/** The runs of one level over `count` categories: a label and the categories it covers. */
export function categoryLevelRuns(
	level: readonly string[],
	count: number,
): { label: string; start: number; end: number }[] {
	const runs: { label: string; start: number; end: number }[] = [];
	for (let i = 0; i < count; i++) {
		const label = level[i];
		const last = runs[runs.length - 1];
		if (label) runs.push({ label, start: i, end: i });
		else if (last) last.end = i;
	}
	return runs;
}

/** The parent rows below the leaf labels, whose baseline is `baseline`. */
export function categoryLevelsSvg(
	levels: readonly (readonly string[])[],
	axis: { count: number; band: (i: number) => number; bandSize: number; baseline: number },
	fontSize: number,
	draw: DrawLabel,
): string {
	const out: string[] = [];
	levels.slice(1).forEach((level, row) => {
		for (const { label, start, end } of categoryLevelRuns(level, axis.count)) {
			const width = axis.bandSize * (end - start + 1);
			// A run too narrow for a letter is left out, as a crowded leaf label is.
			if (width < fontSize) continue;
			out.push(
				draw(
					(axis.band(start) + axis.band(end)) / 2,
					axis.baseline + (row + 1) * categoryLevelRow(fontSize),
					label,
					width,
				),
			);
		}
	});
	return out.join('');
}

/** The widths of the parent columns, nearest the leaves first, within `room`. */
export function categoryLevelColumns(
	levels: readonly (readonly string[])[],
	room: number,
	least: number,
	measure: (label: string) => number,
): number[] {
	const parents = levels.slice(1);
	return parents.map((level) => {
		let width = least;
		for (const label of level) if (label) width = Math.max(width, measure(label) + 6);
		return Math.min(room / parents.length, width);
	});
}

/** The parent columns of horizontal bars, to the left of the leaf labels, which start at `right`. */
export function categoryLevelColumnsSvg(
	levels: readonly (readonly string[])[],
	widths: readonly number[],
	axis: { count: number; band: (i: number) => number; bandSize: number; right: number },
	fontSize: number,
	draw: DrawLabel,
): string {
	const out: string[] = [];
	let { right } = axis;
	levels.slice(1).forEach((level, column) => {
		const width = widths[column]!;
		for (const { label, start, end } of categoryLevelRuns(level, axis.count)) {
			if (axis.bandSize * (end - start + 1) < fontSize) continue;
			out.push(
				draw(
					right - width / 2,
					(axis.band(start) + axis.band(end)) / 2 + fontSize * 0.3,
					label,
					width - 4,
				),
			);
		}
		right -= width;
	});
	return out.join('');
}
