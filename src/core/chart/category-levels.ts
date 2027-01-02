import type { ChartCachePoint, ChartDataSource } from './model-series';
import {
	chartCacheWithPoint,
	chartCacheWithoutRow,
	chartDensePoints,
	chartPointsLength,
	slottedPoints,
	type ChartPointCache,
} from './point-limit';

export const MAX_CHART_LABEL = 256;
export const MAX_CATEGORY_LEVELS = 64;
export const MAX_CATEGORY_POINTS = 50_000;

export function chartLabel(values: Iterable<unknown>): string {
	let text = '';
	for (const value of values) {
		if (text) text += ' / ';
		text += String(value ?? '').slice(0, MAX_CHART_LABEL - text.length);
		if (text.length >= MAX_CHART_LABEL - 3) break;
	}
	return text;
}

/** Leaf first. Never expand a level past its own budget or the plotted series. */
export function cachedCategoryLevels(source: ChartDataSource | undefined, count: number) {
	const levels = source?.levels;
	if (
		!levels?.length ||
		levels.length > MAX_CATEGORY_LEVELS ||
		count < 1 ||
		count > MAX_CATEGORY_POINTS
	)
		return undefined;
	return levels.map((level) => {
		const viewLength = Math.min(count, chartPointsLength(level, source?.levelPointCount));
		return chartDensePoints({ ...level, viewLength }, (point) => point.value, '');
	});
}

/** Only parent labels span rows. An omitted leaf must not repeat the previous one. */
export function categoryPaths(
	levels: readonly (readonly string[])[],
	count: number,
	source?: ChartDataSource,
): string[] {
	// Missing positions extend a run, while an explicitly empty parent ends it.
	const stops = source?.levels?.map((level) =>
		level.points.some((point) => !point.value)
			? new Set(slottedPoints(level).flatMap(([index, point]) => (point.value ? [] : [index])))
			: undefined,
	);
	const path: string[] = [];
	return Array.from({ length: count }, (_, index) => {
		for (let i = levels.length - 1; i >= 0; i--) {
			const label = levels[i]![index];
			if (label || i === 0 || stops?.[i]?.has(index)) path[levels.length - 1 - i] = label ?? '';
		}
		return chartLabel(path.filter(Boolean));
	});
}

/** `levels` with the leaf of row `row` renamed. */
export const categoryLevelsWithLabel = (
	levels: readonly (readonly string[])[],
	row: number,
	label: string,
): string[][] =>
	levels.map((level, depth) =>
		level.map((text, index) => (depth === 0 && index === row ? label : text)),
	);

/** `levels` with a leaf `label` in the new row `row`, under the parents of the row before it. */
export const categoryLevelsWithRow = (
	levels: readonly (readonly string[])[],
	row: number,
	label: string,
): string[][] =>
	levels.map((level, depth) => {
		const blank = depth ? (level.at(-1) ?? '') : '';
		return Array.from({ length: Math.max(row + 1, level.length) }, (_, index) =>
			depth === 0 && index === row ? label : (level[index] ?? blank),
		);
	});

/** `levels` without row `row`. A parent named only there names the row after it instead. */
export const categoryLevelsWithoutRow = (
	levels: readonly (readonly string[])[],
	row: number,
): string[][] =>
	levels.map((level, depth) =>
		level.flatMap((text, index) => {
			if (index === row) return [];
			return depth && index === row + 1 && !text ? [level[row] ?? ''] : [text];
		}),
	);

/**
 * A parent level's cache without the row at `slot` of `rows`. Files name a parent in its first row
 * only, so when that row goes, the next one takes the name unless it starts a parent of its own.
 */
export function parentCacheWithoutRow<
	P extends ChartCachePoint,
	C extends ChartPointCache<P> = ChartPointCache<P>,
>(level: C, slot: number, rows: number): C {
	const points = slottedPoints<P>(level);
	const named = points.filter(([at]) => at === slot).at(-1)?.[1];
	const moved =
		named?.value && slot + 1 < rows && !points.some(([at]) => at === slot + 1)
			? chartCacheWithPoint<P, C>(level, slot + 1, named)
			: level;
	return chartCacheWithoutRow<P, C>(moved, slot);
}

/** `levels` while their leaves are still `categories`, which a host may set on their own. */
export const currentCategoryLevels = (
	categories: readonly string[],
	levels: string[][] | undefined,
): string[][] | undefined =>
	levels?.[0]?.length === categories.length &&
	levels[0].every((label, index) => label === categories[index])
		? levels
		: undefined;

/**
 * Where a run starts in each of `levels` (leaf first) that repeat a parent over its run: where its
 * label, or the label of a level above it, changes.
 */
export function categoryRunStarts(levels: readonly (readonly string[])[]): boolean[][] {
	const starts: boolean[][] = [];
	for (let depth = levels.length - 1; depth >= 0; depth--) {
		const above = starts[depth + 1];
		starts[depth] = levels[depth]!.map(
			(label, index, level) => index === 0 || label !== level[index - 1] || above?.[index] === true,
		);
	}
	return starts;
}

/** The sparse hierarchy of a rectangular worksheet range, with its original reference. */
export function categoryLevelSource(
	levels: readonly (readonly string[])[],
	previous: ChartDataSource | undefined,
): ChartDataSource {
	return {
		kind: 'multiLvlStrRef',
		...(previous?.formula ? { formula: previous.formula } : {}),
		levelPointCount: levels[0]!.length,
		levels: levels.map((values, index) => ({
			...previous?.levels?.[index],
			type: 'string',
			pointCount: values.length,
			points: values.flatMap((value, index) => (value === '' ? [] : [{ index, value }])),
		})),
	};
}
