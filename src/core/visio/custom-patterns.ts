// Patterns a drawing defines itself: line patterns, line ends and fill patterns whose cell names a
// master with USE("name"). Read on demand, since few drawings have one. The result is plain outlines
// on the geometry of each shape, so every way of drawing a page shows them the same.
import { PatternLimit, type PatternBudget } from './custom-pattern-budget';
import {
	CUSTOM_PATTERN_CELLS,
	isCustomPattern,
	type CustomPatternCell,
} from './custom-pattern-cells';
import { drawPatterns, type PatternSources } from './custom-pattern-shape';
import {
	customPatternName,
	findPatternMaster,
	MAX_SOURCE_WORK,
	readPatternSource,
	type PatternSource,
} from './custom-pattern-source';
import { LIMITS, PATTERN_BUDGET, patternsFitScene, SHAPE_BUDGET } from './custom-pattern-use';
import { visioLineJumpPaths } from './line-jumps';
import type { MasterRecord } from './master-list';
import type { VisioGeometry, VisioPage, VisioPatternUse, VisioShape } from './model';
import type { ShapeContext } from './shapes';
import type { Cells, Report } from './sheet';
import { startsScene } from './scene-3d';
import { visioShapeSvgBytes } from './ui/svg-estimate';
import { visioHidesMembers } from './visibility';

const FALLBACK: Record<CustomPatternCell, readonly [code: string, name: string, shown: string]> = {
	LinePattern: ['unsupported-custom-line-pattern', 'line pattern', 'a solid line is shown'],
	FillPattern: ['unsupported-fill-pattern', 'fill pattern', 'the foreground color is shown'],
	BeginArrow: ['unsupported-custom-line-end', 'line end', 'the line is shown without it'],
	EndArrow: ['unsupported-custom-line-end', 'line end', 'the line is shown without it'],
};
const TOO_OFTEN = 'it repeats too often',
	NO_ROOM = 'the drawing has too many custom patterns';

const MEGABYTE = 1024 * 1024;
/** What an SVG export allows a page, and the part of it kept for what is not counted here. */
const EXPORT = 16 * MEGABYTE;
const RESERVE = 1.5 * MEGABYTE;
/** The most a page's patterns may take of it, so that the page stays quick to draw. */
const PAGE_OUTPUT = 10 * MEGABYTE;
/** The size of one notice in the export, and how many a page can have before they are cut off. */
const NOTICE = 4500;
const MAX_NOTICES = 1000;
/** The longest list of substitutes painted after a font's own name. */
export const FONT_LIST = 160;

/**
 * What the patterns of a page may add to its SVG after everything else on it. A background is drawn
 * with the page before it, so each of the two only counts on half.
 */
function outputRoom(page: VisioPage, patterned: number): number {
	let own = RESERVE + Math.min(patterned, MAX_NOTICES) * NOTICE;
	const images = new Map<Uint8Array, Set<string>>();
	const stack = [...page.shapes];
	while (stack.length) {
		const shape = stack.pop()!;
		if (shape.hidden && visioHidesMembers(shape)) continue;
		own += visioShapeSvgBytes(shape, images, (family) => family.length + FONT_LIST);
		for (const child of shape.children) stack.push(child);
	}
	const shared = page.isBackground || page.backgroundPageId !== undefined;
	return Math.max(0, Math.min(PAGE_OUTPUT, EXPORT / (shared ? 2 : 1) - own));
}

export interface CustomPatterns {
	/** Adds the patterns to the shapes of a page whose geometry is in page inches. */
	draw(page: VisioPage, patterned: ReadonlyMap<VisioGeometry[], Cells>, report: Report): void;
	/** Takes the patterns off the last pages again where the drawing as a whole became too large. */
	finish(pages: readonly VisioPage[], report: Report): void;
}

export function customPatterns(
	records: readonly MasterRecord[],
	context: ShapeContext,
): CustomPatterns {
	const known = new Map<string, { source: PatternSource | string; work: number }>();
	const total = { ...PATTERN_BUDGET };
	const readSource = (name: string, cell: CustomPatternCell) => {
		const key = `${cell === 'BeginArrow' ? 'EndArrow' : cell}:${name}`;
		let found = known.get(key);
		if (!found) {
			const master = findPatternMaster(records, name, cell);
			const read = master ? readPatternSource(master, context) : { work: 0 };
			const { source, work } = { source: undefined, ...read };
			found = { source: 'its master is missing', work };
			if (master) found.source = source ?? 'its master is too large to repeat';
			// An empty master draws nothing in Visio as well.
			if (source?.pictures && !source.items.length)
				found.source = 'its master only holds a picture';
			known.set(key, found);
		}
		return found;
	};

	const draw: CustomPatterns['draw'] = (page, patterned, report) => {
		const use: VisioPatternUse = { work: 0, paints: 0, stops: 0, characters: 0 };
		page.patternUse = use;
		const take = (key: (typeof LIMITS)[number], amount: number) => {
			use[key] += amount;
			total[key] -= amount;
		};
		const seen = new Set<unknown>();
		/** Each page pays for the masters it uses, though they are read once. */
		const sourceOf = (cells: Cells, cell: CustomPatternCell): PatternSource | string => {
			const name = customPatternName(cells, cell);
			if (name === undefined) return 'its formula does not name one master';
			if (total.work < MAX_SOURCE_WORK) {
				use.omitted = 'drawing';
				return NO_ROOM;
			}
			let found: ReturnType<typeof readSource>;
			try {
				found = readSource(name, cell);
			} catch (error) {
				if (!(error instanceof PatternLimit)) throw error;
				use.omitted = 'drawing';
				return NO_ROOM;
			}
			if (!seen.has(found)) take('work', found.work);
			seen.add(found);
			return found.source;
		};
		let output = outputRoom(page, patterned.size);
		let jumps: ReturnType<typeof visioLineJumpPaths> | undefined;
		const pending = [...page.shapes];
		/** Members of a group turned in 3-D, which are projected with it. */
		const projected = new Set<VisioShape>();
		while (pending.length) {
			const shape = pending.pop()!;
			const scene = projected.has(shape) || startsScene(shape);
			for (const child of shape.children) {
				pending.push(child);
				if (scene) projected.add(child);
			}
			const cells = patterned.get(shape.geometry);
			if (!cells) continue;
			jumps ??= visioLineJumpPaths(page);
			const sources: PatternSources = {};
			const fail = (cell: CustomPatternCell, reason: string) => {
				const [code, name, shown] = FALLBACK[cell];
				report(code, `A custom ${name} is not drawn: ${reason}; ${shown}.`, { shapeId: shape.id });
			};
			for (const cell of CUSTOM_PATTERN_CELLS) {
				if (!isCustomPattern(cells, cell)) continue;
				const source =
					shape.style.rotation3d || projected.has(shape)
						? 'it is not projected with a 3-D rotation'
						: sourceOf(cells, cell);
				if (typeof source === 'string') fail(cell, source);
				else sources[cell] = source;
			}
			const about = (message: string) =>
				report('approximated-custom-pattern', message, { shapeId: shape.id });
			if (Object.values(sources).some((source) => source.pictures))
				about('Pictures in a custom pattern are not drawn.');
			const given: PatternBudget = {
				...SHAPE_BUDGET,
				output,
				checkTime: context.checkTime,
				chargeHeap: context.chargeHeap,
			};
			for (const key of LIMITS) given[key] = Math.min(SHAPE_BUDGET[key], total[key]);
			// With room for the largest shape a limit is the shape's own, whatever the other pages hold.
			const short = LIMITS.some((key) => total[key] < SHAPE_BUDGET[key]);
			const left = { ...given };
			drawPatterns(
				shape,
				sources,
				jumps.get(shape),
				page.drawingToPageScale ?? 1,
				left,
				(cell, limit) => {
					const shared = limit.shared || short;
					if (shared) use.omitted = 'drawing';
					use.omitted ??= 'page';
					fail(cell, shared ? NO_ROOM : TOO_OFTEN);
				},
				() => about('A custom pattern holds a gradient that is only drawn approximately.'),
			);
			({ output } = left);
			for (const key of LIMITS) take(key, given[key] - left[key]);
		}
	};
	const finish: CustomPatterns['finish'] = (pages, report) => {
		for (let at = pages.length - 1; at >= 0 && !patternsFitScene(pages, context.maxShapes); at--) {
			const page = pages[at]!;
			if (!page.patternUse) continue;
			page.patternUse = { work: 0, paints: 0, stops: 0, characters: 0, omitted: 'drawing' };
			const stack: VisioShape[] = [...page.shapes];
			while (stack.length) {
				const shape = stack.pop()!;
				for (const geometry of shape.geometry) delete geometry.pattern;
				for (const child of shape.children) stack.push(child);
			}
			report('unsupported-custom-pattern', `Custom patterns are not drawn: ${NO_ROOM}.`, {
				pageId: page.id,
			});
		}
	};
	return { draw, finish };
}
