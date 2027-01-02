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

/** Parents of smaller text keep the room of this size, so that a tiny font cannot multiply them. */
const LEAST_PARENT_SIZE = 4;
/** The most parents one chart draws. No readable axis comes near it. */
export const MAX_DRAWN_PARENTS = 4000;

/** The height of one parent row, and the least width of a column. */
export const categoryLevelRow = (fontSize: number): number =>
	Math.max(LEAST_PARENT_SIZE, fontSize) * 1.5;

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

/** The runs of the parents that have room for a letter, nearest the leaves first. */
export function categoryParentRuns(
	levels: readonly (readonly string[])[],
	count: number,
	bandSize: number,
	fontSize: number,
) {
	const least = Math.max(LEAST_PARENT_SIZE, fontSize);
	const runs: { label: string; start: number; end: number; width: number; row: number }[] = [];
	for (let row = 0; row + 1 < levels.length && runs.length < MAX_DRAWN_PARENTS; row++)
		for (const run of categoryLevelRuns(levels[row + 1]!, count)) {
			const width = bandSize * (run.end - run.start + 1);
			if (width >= least && runs.length < MAX_DRAWN_PARENTS) runs.push({ ...run, width, row });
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
	return categoryParentRuns(levels, axis.count, axis.bandSize, fontSize)
		.map(({ label, start, end, width, row }) =>
			draw(
				(axis.band(start) + axis.band(end)) / 2,
				axis.baseline + (row + 1) * categoryLevelRow(fontSize),
				label,
				width,
			),
		)
		.join('');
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
	let { right } = axis;
	const centres = widths.map((width) => {
		right -= width;
		return right + width / 2;
	});
	return categoryParentRuns(levels, axis.count, axis.bandSize, fontSize)
		.map(({ label, start, end, row }) =>
			draw(
				centres[row]!,
				(axis.band(start) + axis.band(end)) / 2 + fontSize * 0.3,
				label,
				widths[row]! - 4,
			),
		)
		.join('');
}
