import { layoutVisioArrowPath, visioDrawsArrowheads } from './arrow-path';
import { keepHeap, PatternLimit, type PatternBudget } from './custom-pattern-budget';
import type { CustomPatternCell } from './custom-pattern-cells';
import { lineEndPaints, lineEndScale, SCALED_END, type CustomEnd } from './custom-pattern-end';
import {
	sectionBoxes,
	fillPatternPaints,
	SCALED_FILL,
	type SectionBoxes,
} from './custom-pattern-fill';
import { ANNOTATE, linePatternPaints, SCALED_LINE } from './custom-pattern-line';
import { charge, type Ink, type PatternInks } from './custom-pattern-paint';
import type { PatternSource } from './custom-pattern-source';
import { visioFilledArrow } from './filled-arrow';
import type { VisioGeometry, VisioGeometryPattern, VisioShape } from './model';

export type PatternSources = Partial<Record<CustomPatternCell, PatternSource>>;

/**
 * Adds custom patterns to the geometry of a shape. A pattern that takes more than `budget` allows is
 * taken out of `sources` and left out from there on, after a call to `fail` for each of its cells.
 */
export function drawPatterns(
	shape: VisioShape,
	sources: PatternSources,
	/** The outlines with their line jumps, where the shape has any. */
	paths: readonly string[] | undefined,
	pageScale: number,
	budget: PatternBudget,
	fail: (cell: CustomPatternCell, limit: PatternLimit) => void,
	/** Called when a pattern cannot be drawn just as Visio does. */
	approximate: () => void,
	solid?: PatternInks['solid'],
): void {
	const { style } = shape;
	const line: Ink = { color: style.lineColor, opacity: style.lineColorOpacity ?? 1 };
	const inks: PatternInks = { black: line, pen: style.lineWidth, pageScale, approximate, solid };
	/** Draws one kind of pattern, or leaves the shape as it is where there is too much to draw. */
	const attempt = (cells: readonly CustomPatternCell[], draw: () => void) => {
		const before = { ...budget };
		try {
			keepHeap(before.chargeHeap, (chargeHeap) => {
				budget.chargeHeap = chargeHeap;
				draw();
			});
			budget.chargeHeap = before.chargeHeap;
		} catch (error) {
			if (!(error instanceof PatternLimit)) throw error;
			// Nothing of it is drawn, but the work was done.
			Object.assign(budget, before, { work: budget.work });
			for (const cell of cells) {
				if (!sources[cell]) continue;
				delete sources[cell];
				fail(cell, error);
			}
		}
	};
	let boxes: SectionBoxes | undefined;
	const drawFill = (source: PatternSource) => {
		boxes ??= sectionBoxes(shape, budget);
		const background: Ink = {
			color: style.fillBackgroundColor ?? '#ffffff',
			opacity: style.fillBackgroundOpacity ?? 1,
		};
		const fill: PatternInks = {
			// The color of a layer, which the line has too, is that of the black parts.
			...(shape.ownPaint
				? { black: line, white: background }
				: {
						black: background,
						white: { color: style.fill, opacity: style.fillForegroundOpacity ?? 1 },
					}),
			pen: 0,
			pageScale,
			approximate,
			solid,
		};
		const scale = source.flags & SCALED_FILL ? pageScale : 1;
		return fillPatternPaints(source, boxes, scale, fill, budget);
	};
	const drawEnds = (geometry: VisioGeometry, path: string) => {
		const end = (source: PatternSource | undefined, size = 2): CustomEnd | undefined =>
			source && {
				source,
				scale: source.flags & SCALED_END ? pageScale : lineEndScale(source, style.lineWidth, size),
			};
		const start = end(sources.BeginArrow, style.startArrowSize),
			stop = end(sources.EndArrow, style.endArrowSize);
		const drawn = lineEndPaints(
			{ ...(start ? { start } : {}), ...(stop ? { end: stop } : {}) },
			geometry,
			path,
			shape.rotation?.angle ?? 0,
			inks,
			budget,
		);
		charge({ path: drawn.path, style }, budget);
		return drawn;
	};
	const drawLine = (geometry: VisioGeometry, path: string, source: PatternSource) => {
		// The pattern covers the line between Visio's own line ends.
		const [start, end] = visioDrawsArrowheads(geometry)
			? ([
					visioFilledArrow(style.startArrow, style.startArrowSize ?? 2, style.lineWidth),
					visioFilledArrow(style.endArrow, style.endArrowSize ?? 2, style.lineWidth),
				] as const)
			: [];
		const drawn = layoutVisioArrowPath(path, start, end, geometry.ends)?.path ?? path;
		const scaled = source.flags & SCALED_LINE;
		const scale = scaled ? pageScale : style.lineWidth / source.height;
		return linePatternPaints(source, drawn, scale, scaled ? { ...inks, pen: 0 } : inks, budget);
	};
	/** The section that carries the fill of all of them, which Visio paints as one area. */
	const first = shape.geometry.find((geometry) => geometry.fill);
	for (const [index, geometry] of shape.geometry.entries()) {
		const pattern: VisioGeometryPattern = {};
		let path = paths?.[index] ?? geometry.path;
		const over: NonNullable<VisioGeometryPattern['over']> = [];
		const { LinePattern, FillPattern } = sources;
		if (geometry === first && FillPattern && style.fillPatternIndex !== 0)
			attempt(['FillPattern'], () => void (pattern.fill = drawFill(FillPattern)));
		if (geometry.stroke && style.linePattern !== 0) {
			if ((sources.BeginArrow || sources.EndArrow) && visioDrawsArrowheads(geometry))
				attempt(['BeginArrow', 'EndArrow'], () => {
					const drawn = drawEnds(geometry, path);
					over.push(...drawn.paints);
					pattern.path = path = drawn.path;
				});
			if (LinePattern)
				attempt(['LinePattern'], () => {
					const paints = drawLine(geometry, path, LinePattern);
					if ((LinePattern.flags & ANNOTATE) === ANNOTATE) over.unshift(...paints);
					else pattern.line = paints;
				});
		}
		if (over.length) pattern.over = over;
		if (pattern.fill || pattern.line || pattern.over) geometry.pattern = pattern;
	}
}
