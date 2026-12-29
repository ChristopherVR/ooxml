import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../geometry/affine';
import { parsePath, type PathSegment } from '../geometry/absolute-svg-path';
import { keepHeap } from './custom-pattern-budget';
import type { CustomPatternCell } from './custom-pattern-cells';
import { cutBack } from './custom-pattern-cut';
import { patternPicture, type PatternPicture } from './custom-pattern-picture';
import { visioFillOutline } from './fill-outline';
import { createLayerBudget } from './layers';
import type { MasterRecord } from './master-list';
import type { VisioShape, VisioStyle } from './model';
import { VisioPackageError } from './package';
import { createMetadataBudget } from './shape-metadata';
import { normalizeShapes, type ShapeContext } from './shapes';
import { attribute, child, number, readSheet, type Cells } from './sheet';
import { pageThemeCells } from './style-inheritance';

/** One outline of a pattern master, in drawing inches from the lower left of the repeated region. */
export interface PatternItem {
	segments: PathSegment[];
	/** The outline is filled, or drawn with a pen. */
	fill: boolean;
	/** Several outlines are filled as one area, with holes where they overlap. */
	evenOdd?: boolean;
	stroke: boolean;
	style: VisioStyle;
	/** The item's own size and cells, for its classic gradient or hatch. */
	width: number;
	height: number;
	cells: Cells;
}
export interface PatternSource {
	flags: number;
	/** The region that repeats. */
	width: number;
	height: number;
	/** How far the region lies to each side of the line; 0 when the pattern is a flat line. */
	half: number;
	/** The point a line end puts on the end of the line. */
	pin: readonly [number, number];
	items: PatternItem[];
	/** Path commands of one repeat. */
	nodes: number;
	/** The lowest picture of the master, which Visio then paints alone. */
	picture?: PatternPicture;
	/** The master holds a metafile or an object, which is not drawn. */
	pictures: boolean;
}

/** PatternFlags of a Visio master (VisMasterProperties): the kind of pattern in the low bits. */
const KIND: Record<CustomPatternCell, number> = {
	LinePattern: 1,
	BeginArrow: 2,
	EndArrow: 2,
	FillPattern: 4,
};
const MAX_SHAPES = 500;
export const MAX_SOURCE_WORK = 20_000;

/** A formula that names one master, and nothing else: with arithmetic Visio 16 shows a plain line. */
const NAMED =
	/^\s*(?:(?:GUARD|THEMEGUARD|SETATREFEXPR)?\(\s*)*USE\(\s*"((?:[^"]|"")*)"\s*\)[\s)]*$/i;

/** The master a cell names: `USE("name")`, also in a function that keeps its value, such as GUARD. */
export function customPatternName(cells: Cells, cell: CustomPatternCell): string | undefined {
	const source = cells.get(cell);
	const formula = source?.formula === 'Inh' ? source.inheritedFormula : source?.formula;
	if (!formula || formula.length > 4096) return undefined;
	// A quote inside the name is written twice.
	return NAMED.exec(formula)?.[1]!.replaceAll('""', '"');
}

/** The master with this name that is marked as a pattern of the cell's kind, or with this ID. */
export function findPatternMaster(
	records: readonly MasterRecord[],
	name: string,
	cell: CustomPatternCell,
): { record: MasterRecord; flags: number } | undefined {
	// `Master.n` is the master with that ID, whatever its name and kind; a master without a name has no
	// other (`custom-pattern-names-native.md`).
	const id = /^master\.(\d+)$/i.exec(name)?.[1];
	if (id !== undefined) {
		const record = records.find((master) => Number(attribute(master.node, 'ID')) === Number(id));
		return record && { record, flags: Number(attribute(record.node, 'PatternFlags')) || 0 };
	}
	const wanted = name.toLowerCase();
	// Where one master's local name is the universal name of another, Visio takes the local name.
	for (const key of ['Name', 'NameU'])
		for (const record of records) {
			if (attribute(record.node, key)?.toLowerCase() !== wanted) continue;
			const flags = Number(attribute(record.node, 'PatternFlags') ?? 0);
			if (Number.isInteger(flags) && flags & KIND[cell]) return { record, flags };
		}
	return undefined;
}

/**
 * What a pattern master repeats. With one shape on the master page the region is that shape's box in
 * its own coordinates (turning the shape changes nothing); with several it is the master page.
 * There is no `source` when the master is too large to repeat; `work` is what reading it took.
 */
export function readPatternSource(
	{ record, flags }: { record: MasterRecord; flags: number },
	context: ShapeContext,
): { source?: PatternSource; work: number } {
	const sheets = new Map<string, Cells>();
	const pageSheet = child(record.node, 'PageSheet');
	const page = readSheet(pageSheet).cells;
	const size = (name: string) => {
		const value = number(page, name, NaN);
		return Number.isFinite(value) && value > 0 ? value : 1;
	};
	const pageSize = { width: size('PageWidth'), height: size('PageHeight') };
	let work = 0;
	const spend = (units = 1) => {
		if ((work += units) > MAX_SOURCE_WORK) throw new PatternTooLarge();
	};
	let roots: VisioShape[];
	try {
		roots = keepHeap(context.chargeHeap, (chargeHeap) =>
			normalizeShapes(record.shapes, {
				...context,
				// The theme is that of the master's own page, on whichever page the pattern is used.
				resources: { ...context.resources, pageCells: pageThemeCells(pageSheet, page, context) },
				metadataBudget: createMetadataBudget(),
				layerBudget: createLayerBudget(),
				layers: new Map(),
				report: () => undefined,
				visitSheet: (id, effective) => void (id && sheets.set(id, effective.cells)),
				patterned: undefined,
				shapeCount: 0,
				maxShapes: MAX_SHAPES,
				pageSize,
				chargeHeap,
				consumeExpansion: () => spend(),
				polylines: undefined,
				consumeGeometry: () => spend(),
				consumeCurveWork: spend,
				consumeText: () => undefined,
				consumeParagraph: () => undefined,
			}),
		);
	} catch (error) {
		// A runtime limit is the caller's; anything else only costs this pattern.
		if (error instanceof VisioPackageError && error.code === 'LIMIT_RUNTIME') throw error;
		return { work };
	}
	const only = roots.length === 1 ? roots[0]! : undefined;
	const box = only ?? pageSize;
	const source: PatternSource = {
		flags,
		// A flat or upright line has no extent across; Visio then counts one inch.
		width: box.width || 1,
		height: box.height || 1,
		half: box.height / 2,
		pin: [box.width / 2, box.height / 2],
		items: [],
		nodes: 0,
		pictures: false,
	};
	if (only) {
		const cells = sheets.get(only.id);
		if (cells)
			source.pin = [
				number(cells, 'LocPinX', source.pin[0]),
				number(cells, 'LocPinY', source.pin[1]),
			];
	}
	const visit = (shape: VisioShape, matrix: AffineMatrix) => {
		if (shape.hidden) return;
		const picture = shape.foreignVector ? undefined : patternPicture(shape);
		if (picture) source.picture ??= picture;
		else if (shape.image || shape.foreignVector || shape.embeddedObject) source.pictures = true;
		// Visio paints only the members of a group in a pattern, never the geometry of the group itself.
		if (shape.kind !== 'group') addItems(source, shape, matrix, sheets.get(shape.id));
		for (const member of shape.children) visit(member, composeAffine(matrix, member.transform));
	};
	for (const root of roots) visit(root, only ? IDENTITY_AFFINE : root.transform);
	const usable = source.nodes <= MAX_SOURCE_WORK && source.pin.every(Number.isFinite);
	return { work, ...(usable ? { source } : {}) };
}

class PatternTooLarge extends Error {}

function addItems(
	source: PatternSource,
	shape: VisioShape,
	matrix: AffineMatrix,
	cells: Cells = new Map(),
): void {
	const { style, width, height } = shape;
	const add = (path: string, paint: Pick<PatternItem, 'fill' | 'stroke' | 'evenOdd'>) => {
		const segments = mapSegments(parsePath(path) ?? [], ([x, y]) => [
			matrix[0] * x + matrix[2] * y + matrix[4],
			matrix[1] * x + matrix[3] * y + matrix[5],
		]);
		if (!segments.length) return;
		source.nodes += segments.length;
		source.items.push({ segments, ...paint, style, width, height, cells });
	};
	// As outside a pattern, all sections of a shape are filled as one area, below its lines.
	const filled = shape.geometry.filter((geometry) => geometry.fill && style.fill !== 'none');
	const area = filled.map(({ path }) => visioFillOutline(path)).join(' ');
	const whole = filled.length > 1 || (filled.length === 1 && area !== filled[0]!.path);
	if (whole) add(area, { fill: true, stroke: false, evenOdd: true });
	for (const geometry of shape.geometry) {
		const fill = !whole && filled.includes(geometry);
		// Visio draws nothing for a line inside a pattern that has a custom pattern itself.
		const stroke = geometry.stroke && style.linePattern !== 0 && style.linePattern !== 254;
		if (fill || stroke) add(stroke ? cutBack(geometry, style) : geometry.path, { fill, stroke });
	}
}

type Xy = readonly [number, number];
/** Path commands with every point moved by an affine map. */
export const mapSegments = (segments: readonly PathSegment[], map: (point: Xy) => Xy) =>
	segments.map((segment): PathSegment => {
		if (segment.t === 'Z') return segment;
		const [x, y] = map([segment.x, segment.y]);
		if (segment.t !== 'C') return { t: segment.t, x, y };
		const [x1, y1] = map([segment.x1, segment.y1]);
		const [x2, y2] = map([segment.x2, segment.y2]);
		return { t: 'C', x1, y1, x2, y2, x, y };
	});
