// Patterns a drawing defines itself: line patterns, line ends and fill patterns whose cell names a
// master with USE("name"). Read on demand, since few drawings have one. The result is plain outlines
// on the geometry of each shape, so every way of drawing a page shows them the same.
import { getSubstituteFontFamily } from '../text';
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
import {
	EXPORT_BYTES,
	fitsExport,
	LIMITS,
	PATTERN_BUDGET,
	patternOutputs,
	patternsFitScene,
	SHAPE_BUDGET,
} from './custom-pattern-use';
import { visioLineJumpPaths } from './line-jumps';
import type { MasterRecord } from './master-list';
import type { VisioGeometry, VisioPage, VisioPatternUse, VisioShape } from './model';
import type { ShapeContext } from './shapes';
import type { Cells, Report } from './sheet';
import { isTurned, startsScene } from './scene-3d';
import { hasBevelSize, isLitSolid } from './bevel-3d';
import { VisioGradientStopCounter } from './native-gradient-stops';
import { visioCompoundBudget } from './ui/compound-line';
import { visioShapeSvgBytes } from './ui/svg-estimate';
import { visioHidesMembers } from './visibility';

const FALLBACK: Record<CustomPatternCell, readonly [code: string, name: string, shown: string]> = {
	LinePattern: ['unsupported-custom-line-pattern', 'line pattern', 'a solid line is shown'],
	FillPattern: ['unsupported-fill-pattern', 'fill pattern', 'the foreground color is shown'],
	BeginArrow: ['unsupported-custom-line-end', 'line end', 'the line is shown without it'],
	EndArrow: ['unsupported-custom-line-end', 'line end', 'the line is shown without it'],
};
const TOO_OFTEN = 'it repeats too often',
	NO_ROOM = 'the drawing has too many custom patterns',
	TOO_LARGE = 'the page would be too large to export';
const NOTHING = { work: 0, paints: 0, stops: 0, characters: 0, plain: 0, output: 0 };

/** The most a page's patterns may add to its SVG, so that the page stays quick to draw. */
const PAGE_OUTPUT = 10 * 1024 * 1024;
/** The size of one notice in the export, and how many a page can have before they are cut off. */
const NOTICE = 4500;
const MAX_NOTICES = 1000;

/** The size of a page as SVG without its custom patterns, as its export estimates it. */
function plainBytes(page: VisioPage, patterned = 0): number {
	let bytes = Math.min(patterned, MAX_NOTICES) * NOTICE;
	const images = new Map<Uint8Array, Set<string>>();
	const stopCounter = new VisioGradientStopCounter();
	const strands = visioCompoundBudget();
	const fonts = new Map<string, number>();
	const fontLength = (family: string) => {
		let length = fonts.get(family);
		if (length === undefined) fonts.set(family, (length = getSubstituteFontFamily(family).length));
		return length;
	};
	const stack = [...page.shapes];
	while (stack.length) {
		const shape = stack.pop()!;
		if (shape.hidden && visioHidesMembers(shape)) continue;
		bytes += visioShapeSvgBytes(shape, images, fontLength, stopCounter, false, strands);
		for (const child of shape.children) stack.push(child);
	}
	return bytes;
}

/** A page with custom patterns whose geometry is in page inches, and the cells that name them. */
export interface PatternedPage {
	page: VisioPage;
	cells: ReadonlyMap<VisioGeometry[], Cells>;
	report: Report;
	crossPage?: boolean;
}

/**
 * Adds custom patterns to the shapes of a drawing. This comes after everything else in it is read:
 * what the patterns take can then not keep the rest from opening.
 */
export function drawCustomPatterns(
	uses: readonly PatternedPage[],
	pages: readonly VisioPage[],
	records: readonly MasterRecord[],
	context: ShapeContext,
): void {
	const draw = patternDrawer(records, context);
	for (const use of uses) draw(use);
	const reports = new Map(uses.map(({ page, report }) => [page, report]));
	/** Takes the patterns off a page again. */
	const strip = (page: VisioPage, reason: string) => {
		const { plain } = page.patternUse!;
		page.patternUse = { ...NOTHING, plain, omitted: 'drawing' };
		const stack: VisioShape[] = [...page.shapes];
		while (stack.length) {
			const shape = stack.pop()!;
			for (const geometry of shape.geometry) delete geometry.pattern;
			for (const child of shape.children) stack.push(child);
		}
		reports.get(page)!('unsupported-custom-pattern', `Custom patterns are not drawn: ${reason}.`);
	};
	for (let at = uses.length - 1; at >= 0 && !patternsFitScene(pages, context.maxShapes); at--)
		strip(uses[at]!.page, NO_ROOM);
	// A background is drawn with every page before it, so together they can be too large to export.
	const byId = new Map(pages.map((page) => [page.id, page]));
	const layersOf = (page: VisioPage) => {
		const layers = new Set<VisioPage>();
		for (let at: VisioPage | undefined = page; at && !layers.has(at);) {
			layers.add(at);
			at = byId.get(at.backgroundPageId ?? '');
		}
		return [...layers];
	};
	for (const [page, { plain, output }] of patternOutputs(pages))
		if (output && Number.isNaN(plain))
			for (const layer of layersOf(page))
				layer.patternUse ??= { ...NOTHING, plain: plainBytes(layer) };
	for (;;) {
		context.checkTime();
		const [large] = [...patternOutputs(pages)].find(([, sum]) => !fitsExport(sum)) ?? [];
		if (!large) return;
		const output = (page: VisioPage) => page.patternUse!.output;
		strip(
			layersOf(large).reduce((most, page) => (output(page) > output(most) ? page : most)),
			TOO_LARGE,
		);
	}
}

function patternDrawer(
	records: readonly MasterRecord[],
	context: ShapeContext,
): (use: PatternedPage) => void {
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
			// A master whose shapes paint nothing draws nothing in Visio as well, but one without any
			// shape counts as missing (recorded for fills).
			if (cell === 'FillPattern' && master && !master.record.shapes.length)
				found.source = 'its master is empty';
			if (source?.pictures && !source.picture && !source.items.length)
				found.source = 'its master only holds a metafile or an object';
			known.set(key, found);
		}
		return found;
	};

	return ({ page, cells: patterned, report, crossPage }) => {
		const plain = plainBytes(page, patterned.size);
		const use: VisioPatternUse = { ...NOTHING, plain };
		if (crossPage) use.crossPage = true;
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
		const room = plain > EXPORT_BYTES ? PAGE_OUTPUT : Math.min(PAGE_OUTPUT, EXPORT_BYTES - plain);
		let output = room;
		let jumps: ReturnType<typeof visioLineJumpPaths> | undefined;
		const pictures = new Set<Uint8Array>();
		/** An export writes each picture once. */
		const roomForPicture = ({ picture }: PatternSource): boolean => {
			if (!picture || pictures.has(picture.image.bytes)) return true;
			const size = Math.ceil((picture.image.bytes.byteLength * 4) / 3) + 512;
			if (size > output) return false;
			output -= size;
			pictures.add(picture.image.bytes);
			return true;
		};
		const pending = [...page.shapes];
		/** Members of a group turned in 3-D, which are projected with it, and whether they converge. */
		const projected = new Map<VisioShape, boolean>();
		while (pending.length) {
			const shape = pending.pop()!;
			const own = !!shape.style.rotation3d?.perspective;
			const member = projected.get(shape);
			const scene = member ?? (startsScene(shape) ? own : undefined);
			for (const child of shape.children) {
				pending.push(child);
				if (scene !== undefined) projected.set(child, scene);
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
				const source = sourceOf(cells, cell);
				if (typeof source === 'string') fail(cell, source);
				else if (roomForPicture(source)) sources[cell] = source;
				else {
					use.omitted ??= 'page';
					fail(cell, TOO_LARGE);
				}
			}
			const about = (message: string) =>
				report('approximated-custom-pattern', message, { shapeId: shape.id });
			if (Object.values(sources).some((source) => source.pictures))
				about('Metafiles and objects in a custom pattern are not drawn.');
			const lit = isLitSolid(shape.style);
			const solid = lit || isTurned(shape) || own || member !== undefined;
			const line = sources.LinePattern || sources.BeginArrow || sources.EndArrow;
			if (lit && line && (hasBevelSize(shape.style.bevel) || shape.style.extrusion?.depth))
				about('The bevel and the depth of a custom line are not drawn.');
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
					const large = limit.kind === 'output' && room < PAGE_OUTPUT;
					fail(cell, shared ? NO_ROOM : large ? TOO_LARGE : TOO_OFTEN);
				},
				() => about('A custom pattern holds a gradient that is only drawn approximately.'),
				solid ? { apart: member ?? own } : undefined,
			);
			({ output } = left);
			for (const key of LIMITS) take(key, given[key] - left[key]);
		}
		use.output = room - output;
	};
}
