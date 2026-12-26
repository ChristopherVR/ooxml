// Patterns a drawing defines itself: line patterns, line ends and fill patterns whose cell names a
// master with USE("name"). Read on demand, since few drawings have one. The result is plain outlines
// on the geometry of each shape, so every way of drawing a page shows them the same.
import { layoutVisioArrowPath, visioDrawsArrowheads } from './arrow-path';
import {
	CUSTOM_PATTERN_CELLS,
	isCustomPattern,
	type CustomPatternCell,
} from './custom-pattern-cells';
import { lineEndPaints, lineEndScale, SCALED_END, type CustomEnd } from './custom-pattern-end';
import { fillPatternPaints, SCALED_FILL } from './custom-pattern-fill';
import { ANNOTATE, linePatternPaints, SCALED_LINE } from './custom-pattern-line';
import { MAX_SHAPE_NODES, PatternLimit, type PatternBudget } from './custom-pattern-outline';
import type { Ink, PatternInks } from './custom-pattern-paint';
import {
	customPatternName,
	findPatternMaster,
	readPatternSource,
	type PatternSource,
} from './custom-pattern-source';
import { visioFilledArrow } from './filled-arrow';
import { visioLineJumpPaths } from './line-jumps';
import type { MasterRecord } from './master-list';
import type { VisioGeometry, VisioGeometryPattern, VisioPage, VisioShape } from './model';
import type { ShapeContext } from './shapes';
import type { Cells, Report } from './sheet';

const FALLBACK: Record<CustomPatternCell, readonly [code: string, name: string, shown: string]> = {
	LinePattern: ['unsupported-custom-line-pattern', 'line pattern', 'a solid line is shown'],
	FillPattern: ['unsupported-fill-pattern', 'fill pattern', 'the foreground color is shown'],
	BeginArrow: ['unsupported-custom-line-end', 'line end', 'the line is shown without it'],
	EndArrow: ['unsupported-custom-line-end', 'line end', 'the line is shown without it'],
};
/** What all custom patterns of one read may add, well inside the limits of a scene. */
const BUDGET = { nodes: 400_000, paints: 5000, stops: 40_000, characters: 4_000_000 };
/** What a page's patterns may take of the 16 MiB an SVG export allows. */
const PAGE_OUTPUT = 10 * 1024 * 1024;

/** Adds the custom patterns to the shapes of a page whose geometry is in page inches. */
export function customPatterns(
	records: readonly MasterRecord[],
	context: ShapeContext,
): (page: VisioPage, patterned: ReadonlyMap<VisioGeometry[], Cells>, report: Report) => void {
	const known = new Map<string, PatternSource | string>();
	const total: PatternBudget = {
		...BUDGET,
		output: PAGE_OUTPUT,
		// The scene counts each outline as a shape.
		paints: Math.min(BUDGET.paints, Math.floor((context.maxShapes - context.shapeCount) / 4)),
		checkTime: context.checkTime,
	};
	const sourceOf = (cells: Cells, cell: CustomPatternCell): PatternSource | string => {
		const name = customPatternName(cells, cell);
		if (name === undefined) return 'its formula does not name one master';
		const kind = cell === 'BeginArrow' ? 'EndArrow' : cell;
		const key = `${kind}:${name}`;
		let source = known.get(key);
		if (source === undefined) {
			const master = findPatternMaster(records, name, cell);
			source = master
				? (readPatternSource(master, context) ?? 'its master is too large to repeat')
				: 'its master is missing';
			known.set(key, source);
		}
		return source;
	};
	return (page, patterned, report) => {
		total.output = PAGE_OUTPUT;
		let jumps: ReturnType<typeof visioLineJumpPaths> | undefined;
		const pending = [...page.shapes];
		while (pending.length) {
			const shape = pending.pop()!;
			pending.push(...shape.children);
			const cells = patterned.get(shape.geometry);
			if (!cells) continue;
			jumps ??= visioLineJumpPaths(page);
			const paths = jumps.get(shape);
			const sources: Partial<Record<CustomPatternCell, PatternSource>> = {};
			const fail = (cell: CustomPatternCell, reason: string) => {
				const [code, name, shown] = FALLBACK[cell];
				report(code, `A custom ${name} is not drawn: ${reason}; ${shown}.`, { shapeId: shape.id });
			};
			for (const cell of CUSTOM_PATTERN_CELLS) {
				if (!isCustomPattern(cells, cell)) continue;
				const source = shape.style.rotation3d
					? 'it is not projected with a 3-D rotation'
					: sourceOf(cells, cell);
				if (typeof source === 'string') fail(cell, source);
				else sources[cell] = source;
			}
			drawShape(shape, sources, paths, page.drawingToPageScale ?? 1, total, fail, report);
		}
	};
}

function drawShape(
	shape: VisioShape,
	sources: Partial<Record<CustomPatternCell, PatternSource>>,
	paths: readonly string[] | undefined,
	pageScale: number,
	total: PatternBudget,
	fail: (cell: CustomPatternCell, reason: string) => void,
	report: Report,
): void {
	const { style } = shape;
	const nodes = Math.min(MAX_SHAPE_NODES, total.nodes);
	const budget: PatternBudget = { ...total, nodes };
	const approximate = () =>
		report(
			'approximated-custom-pattern',
			'A custom pattern holds a gradient that is only drawn approximately.',
			{ shapeId: shape.id },
		);
	if (Object.values(sources).some((source) => source.pictures))
		report('approximated-custom-pattern', 'Pictures in a custom pattern are not drawn.', {
			shapeId: shape.id,
		});
	const line: Ink = { color: style.lineColor, opacity: style.lineColorOpacity ?? 1 };
	const inks: PatternInks = { black: line, pen: style.lineWidth, pageScale, approximate };
	/** Draws one kind of pattern, or leaves the shape as it is where there is too much to draw. */
	const attempt = (cell: CustomPatternCell, draw: () => void) => {
		try {
			draw();
		} catch (error) {
			if (!(error instanceof PatternLimit)) throw error;
			delete sources[cell];
			fail(cell, 'it repeats too often');
		}
	};
	for (const [index, geometry] of shape.geometry.entries()) {
		const pattern: VisioGeometryPattern = {};
		let path = paths?.[index] ?? geometry.path;
		const over: NonNullable<VisioGeometryPattern['over']> = [];
		const { LinePattern, FillPattern } = sources;
		if (geometry.fill && FillPattern && style.fillPatternIndex !== 0)
			attempt('FillPattern', () => {
				const fill: PatternInks = {
					black: {
						color: style.fillBackgroundColor ?? '#ffffff',
						opacity: style.fillBackgroundOpacity ?? 1,
					},
					white: { color: style.fill, opacity: style.fillForegroundOpacity ?? 1 },
					pen: 0,
					pageScale,
					approximate,
				};
				const scale = FillPattern.flags & SCALED_FILL ? pageScale : 1;
				pattern.fill = fillPatternPaints(FillPattern, shape, geometry.path, scale, fill, budget);
			});
		if (geometry.stroke && style.linePattern !== 0) {
			if ((sources.BeginArrow || sources.EndArrow) && visioDrawsArrowheads(geometry))
				attempt(sources.EndArrow ? 'EndArrow' : 'BeginArrow', () => {
					const end = (source: PatternSource | undefined, size = 2): CustomEnd | undefined =>
						source && {
							source,
							scale:
								source.flags & SCALED_END ? pageScale : lineEndScale(source, style.lineWidth, size),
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
					over.push(...drawn.paints);
					pattern.path = path = drawn.path;
				});
			if (LinePattern)
				attempt('LinePattern', () => {
					// The pattern covers the line between Visio's own line ends.
					const [start, end] = visioDrawsArrowheads(geometry)
						? ([
								visioFilledArrow(style.startArrow, style.startArrowSize ?? 2, style.lineWidth),
								visioFilledArrow(style.endArrow, style.endArrowSize ?? 2, style.lineWidth),
							] as const)
						: [];
					const drawn = layoutVisioArrowPath(path, start, end, geometry.ends)?.path ?? path;
					const scaled = LinePattern.flags & SCALED_LINE;
					const scale = scaled ? pageScale : style.lineWidth / LinePattern.height;
					const own = scaled ? { ...inks, pen: 0 } : inks;
					const paints = linePatternPaints(LinePattern, drawn, scale, own, budget);
					if ((LinePattern.flags & ANNOTATE) === ANNOTATE) over.unshift(...paints);
					else pattern.line = paints;
				});
		}
		if (over.length) pattern.over = over;
		if (pattern.fill || pattern.line || pattern.over) geometry.pattern = pattern;
	}
	Object.assign(total, budget, { nodes: total.nodes - (nodes - budget.nodes) });
}
