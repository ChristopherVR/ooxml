// The parent rows of a multi-level category axis: under the leaf labels, one row per outer level,
// each parent centred over the run of categories it covers. A parent is cached only where its run
// starts, so a repeated parent under another ancestor starts a run of its own.
import type { ChartSvgOptions } from './chart-svg-text-metrics';
import { fit, text } from './chart-svg-util';
import type { ChartViewModel } from './chart-view';

/**
 * The levels to draw, leaf first, or `undefined` to label each category with its joined path: along
 * the left of horizontal bars, on a date axis, with a data table, in the print layouts, and when the
 * axis switches multi-level labels off (`c:noMultiLvlLbl`). So are more rows than a third of the
 * `room` holds, which would leave the plot no height.
 */
export function drawnCategoryLevels(
	model: ChartViewModel,
	labelled: boolean,
	room: { height: number; fontSize: number },
	options?: ChartSvgOptions,
): string[][] | undefined {
	const axis = model.axes?.category?.source;
	const rows = (model.categoryLevels?.length ?? 0) - 1;
	return labelled &&
		rows > 0 &&
		rows * categoryLevelRow(room.fontSize) <= room.height / 3 &&
		!model.horizontal &&
		!options?.calcPrint &&
		!options?.powerpointPrint &&
		!options?.wordAxisTitleLayout &&
		axis?.kind !== 'date' &&
		axis?.noMultiLevelLabels !== true
		? model.categoryLevels
		: undefined;
}

/** The height of one parent row. */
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
	attrs: NonNullable<Parameters<typeof text>[3]>,
): string {
	const out: string[] = [];
	levels.slice(1).forEach((level, row) => {
		for (const { label, start, end } of categoryLevelRuns(level, axis.count)) {
			const width = axis.bandSize * (end - start + 1);
			// A run too narrow for a letter is left out, as a crowded leaf label is.
			if (width < fontSize) continue;
			out.push(
				text(
					(axis.band(start) + axis.band(end)) / 2,
					axis.baseline + (row + 1) * categoryLevelRow(fontSize),
					fit(label, width, fontSize),
					{ anchor: 'middle', ...attrs },
				),
			);
		}
	});
	return out.join('');
}
