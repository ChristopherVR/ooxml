import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import type { VisioEdit } from './edit-commands';
import { connectRows, glueBox, type ConnectorGlue } from './edit-connector';
import type { VisioGlueBox } from './edit-connector-glue';
import { ENDS, prefix, routeBox, type End } from './edit-connector-layout';
import { HOLDS_PIN } from './edit-instance-geometry';
import { pagePoint, shapeChain, worldFrame } from './edit-connector-world';
import {
	effectiveCells,
	effectiveNumber,
	effectiveRows,
	isStencilConnector,
	stencilConnectorRoute,
} from './edit-stencil-connector';
import { stencilPath, stencilRowTypes } from './edit-stencil-path';
import { transform } from './geometry';
import { hasBend, runsOn } from './line-jumps';
import type { VisioPackage } from './package';
import { fail, VisioPackageError } from './package-common';
import { visioXml } from './parts';
import { attribute, children, readCells } from './sheet';

// What is remembered of the straight connectors that were bent by hand, and of the shapes they are
// glued to, while a page is edited (`edit-connector-bend.ts`).

interface HeldEnd {
	target: string;
	box: VisioGlueBox;
	bounds: VisioRouteBox;
}
/** The way by which a shape is still to move, to which the line has gone already. */
interface Ahead {
	end: End;
	by: VisioRoutePoint;
}
export interface HeldBends {
	path: readonly VisioRoutePoint[];
	ends: Partial<Record<End, HeldEnd>>;
	ahead?: Ahead | undefined;
}
/** The bent connectors of the pages being edited, as they were before the edit that moves them. */
const held = new WeakMap<Element, HeldBends>();
export const heldBends = (shape: Element): HeldBends | undefined => held.get(shape);

/** LineToLineX and LineToLineY of the pages that have such a connector, where they are known. */
export interface LineGaps {
	x?: number | undefined;
	y?: number | undefined;
}
const gaps = new WeakMap<Element, LineGaps>();
export const lineGaps = (root: Element): LineGaps => gaps.get(root) ?? {};

/** Where this step moves the shapes of a page to; undefined for one that it edits more than once. */
const moves = new WeakMap<Element, ReadonlyMap<string, VisioRoutePoint | undefined>>();

const MAX_BENDS = 1000;
export const near = (a: number, b: number) => Math.abs(a - b) <= 1e-6;
const same = (a: VisioRoutePoint, b: VisioRoutePoint) => near(a.x, b.x) && near(a.y, b.y);
export const refuseBend = (why: string): never =>
	fail(
		'UNSUPPORTED_GEOMETRY_EDIT',
		`A straight connector here was bent by hand, and ${why}. Give it another route first, which removes the bends.`,
	);

/** The path of a bent straight connector in its parent's coordinates, without its line jumps. */
export function bentPath(shape: Element): VisioRoutePoint[] | undefined {
	if (!isStencilConnector(shape) || stencilConnectorRoute(shape) !== 'straight') return undefined;
	const local = stencilPath(shape);
	if (!local || local.length < 3 || local.length > MAX_BENDS) return undefined;
	const own = effectiveCells(shape);
	const number = (name: string, fallback?: number) => effectiveNumber(own, name, fallback);
	const width = number('Width'),
		height = number('Height', 0);
	const matrix = transform(
		number('PinX'),
		number('PinY'),
		number('LocPinX', width / 2),
		number('LocPinY', height / 2),
		number('Angle', 0),
		number('FlipX', 0) !== 0,
		number('FlipY', 0) !== 0,
	);
	const types = stencilRowTypes(shape)!;
	const rows = [...effectiveRows(shape, 'Geometry').keys()].sort((a, b) => a - b);
	const jump = rows.map((row, index) => index > 0 && !/LineTo$/.test(types.get(row) ?? ''));
	const points = local.map((point) => pagePoint(matrix, point));
	// A jump (an arc or a gap) leaves the run it is on and comes back to it: its points are no bends.
	const path = points.filter(
		(point, index) =>
			!(jump[index] || jump[index + 1]) ||
			index === 0 ||
			index === points.length - 1 ||
			!runsOn(points[index - 1]!, point, points[index + 1]!),
	);
	return hasBend(path, path[0]!, path.at(-1)!) ? path : undefined;
}

function hold(
	shape: Element,
	path: readonly VisioRoutePoint[],
	targets: readonly (readonly [End, string])[],
	box: (target: string) => VisioGlueBox,
): void {
	const ends: HeldBends['ends'] = {};
	for (const [end, target] of targets) {
		const own = box(target);
		ends[end] = { target, box: own, bounds: routeBox(own) };
	}
	held.set(shape, { path, ends });
}

/** Remember where a connector is after it was laid out, for the next edit of this step. */
export function holdAgain(root: Element, { shape, ends }: ConnectorGlue): void {
	const ahead = held.get(shape)?.ahead;
	const path = bentPath(shape);
	held.delete(shape);
	if (!path) return;
	const targets = ENDS.flatMap((end) => (ends[end] ? [[end, ends[end].target] as const] : []));
	hold(shape, path, targets, (target) => glueBox(root, { target }));
	held.get(shape)!.ahead = ahead;
}

/** Remember the bent connectors of a page before its edits run, and say whether it has any. */
function holdBends(root: Element, check: () => void): boolean {
	const paths = new Map<string, { shape: Element; path: readonly VisioRoutePoint[] }>();
	for (const shape of children(children(root, 'Shapes')[0], 'Shape')) {
		check();
		try {
			const path = bentPath(shape);
			if (path) paths.set(attribute(shape, 'ID') ?? '', { shape, path });
		} catch (error) {
			// One that cannot be laid out at all refuses the edit that reaches it.
			if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
		}
	}
	if (!paths.size) return false;
	// The page is read once for all of them. Their glue is proven when one is laid out.
	const glued = new Map<string, [End, string][]>();
	const chains = new Map<string, Element[]>();
	for (const row of connectRows(root)) {
		const from = attribute(row, 'FromSheet') ?? '',
			to = attribute(row, 'ToSheet') ?? '';
		const end = ENDS.find((name) => attribute(row, 'FromCell') === `${prefix(name)}X`);
		if (!end || !paths.has(from)) continue;
		const ends = glued.get(from);
		if (ends) ends.push([end, to]);
		else glued.set(from, [[end, to]]);
		chains.set(to, []);
	}
	const walk = (parent: Element, above: readonly Element[]): void => {
		for (const container of children(parent, 'Shapes'))
			for (const shape of children(container, 'Shape')) {
				check();
				const chain = [...above, shape];
				const id = attribute(shape, 'ID') ?? '';
				if (chains.get(id)?.length === 0) chains.set(id, chain);
				walk(shape, chain);
			}
	};
	walk(root, []);
	for (const [id, { shape, path }] of paths) {
		check();
		held.delete(shape);
		try {
			hold(shape, path, glued.get(id) ?? [], (target) => worldFrame(chains.get(target)!));
		} catch (error) {
			if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
		}
	}
	return true;
}

/** Remember the bent connectors of a copy of a page on which an edit is tried. */
export function copyBends(from: Element, to: Element, check: () => void): void {
	if (holdBends(to, check)) gaps.set(to, lineGaps(from));
}

/** A cell of a page or, when it stores none, of the line styles the page takes it from. */
function inherited(
	sheet: Element | undefined,
	styles: ReadonlyMap<string, Element>,
	name: string,
): number | undefined {
	const seen = new Set<Element>();
	for (let from = sheet; from && !seen.has(from);) {
		seen.add(from);
		const value = readCells(from).get(name)?.value;
		if (value !== undefined) {
			const size = value.trim() === '' ? NaN : Number(value);
			return Number.isFinite(size) && size >= 0 ? size : undefined;
		}
		from = styles.get(attribute(from, 'LineStyle') ?? '');
	}
	return undefined;
}

function movesOf(
	pageId: string,
	commands: readonly VisioEdit[],
): Map<string, VisioRoutePoint | undefined> {
	const to = new Map<string, VisioRoutePoint | undefined>();
	for (const edit of commands)
		// A group made in the same step is moved as any other shape.
		if (
			'shapeId' in edit &&
			edit.shapeId !== undefined &&
			edit.pageId === pageId &&
			edit.type !== 'group-shapes'
		)
			to.set(edit.shapeId, edit.type === 'move-shape' && !to.has(edit.shapeId) ? edit : undefined);
	return to;
}

/** Remember the bent connectors of the pages being edited, and how far apart their lines are. */
export async function registerBends(
	pkg: VisioPackage,
	documentPart: string,
	pages: Element,
	roots: ReadonlyMap<string, Element>,
	commands: readonly VisioEdit[],
	check: () => void,
): Promise<void> {
	let styles: Map<string, Element> | undefined;
	for (const page of children(pages, 'Page')) {
		const pageId = attribute(page, 'ID') ?? '';
		const root = roots.get(pageId);
		if (!root || !holdBends(root, check)) continue;
		moves.set(root, movesOf(pageId, commands));
		// A distance that is set in the same step is not read: what depends on it is refused.
		if (commands.some((edit) => edit.type === 'set-page-layout' && edit.pageId === pageId))
			continue;
		if (!styles) {
			const document = await visioXml(pkg, documentPart, 'VisioDocument');
			styles = new Map(
				children(children(document, 'StyleSheets')[0], 'StyleSheet').map((style) => [
					attribute(style, 'ID') ?? '',
					style,
				]),
			);
		}
		const sheet = children(page, 'PageSheet')[0];
		gaps.set(root, {
			x: inherited(sheet, styles, 'LineToLineX'),
			y: inherited(sheet, styles, 'LineToLineY'),
		});
	}
}

/** The same box elsewhere, or of another size but level as before. */
export function boxChange(before: VisioGlueBox, after: VisioGlueBox): 'moved' | 'sized' | 'turned' {
	const [one, two] = [before.transform, after.transform];
	const same = [0, 1, 2, 3].every((index) => near(one[index]!, two[index]!));
	const sized = !near(before.width, after.width) || !near(before.height, after.height);
	if (same && !sized) return 'moved';
	const level = [one, two].every((matrix) => near(matrix[1]!, 0) && near(matrix[2]!, 0));
	return level ? 'sized' : 'turned';
}

/** The way by which this step still moves a shape of the page, or a group around it. */
function pending(root: Element, target: string): VisioRoutePoint | undefined {
	const shape = shapeChain(root, target)?.[0];
	const to = moves.get(root)?.get(attribute(shape, 'ID') ?? '');
	if (!shape || !to) return undefined;
	const own = effectiveCells(shape);
	return {
		x: to.x - effectiveNumber(own, 'PinX', NaN),
		y: to.y - effectiveNumber(own, 'PinY', NaN),
	};
}

/**
 * The way by which a bent connector goes along as a whole, since both the shapes it is glued to move
 * by it: in a group, by a formula, or one after the other. In the last case the first of the moves
 * takes the line along, and the second brings the other shape to it. Undefined when they do not.
 */
export function wholeMove(root: Element, glue: ConnectorGlue): VisioRoutePoint | undefined {
	const before = held.get(glue.shape)!;
	const { ahead } = before;
	const apart = () =>
		ahead ? refuseBend('the shapes it is glued to would not move alike') : undefined;
	const ways: Partial<Record<End, VisioRoutePoint>> = {};
	for (const end of ENDS) {
		const was = before.ends[end];
		if (!was || glue.ends[end]?.target !== was.target) return apart();
		const box = glueBox(root, glue.ends[end]);
		if (boxChange(was.box, box) !== 'moved') return apart();
		const [from, to] = [was.box.transform, box.transform];
		ways[end] = { x: to[4] - from[4], y: to[5] - from[5] };
	}
	const still = { x: 0, y: 0 };
	const { begin, end } = ways as Record<End, VisioRoutePoint>;
	if (ahead) {
		const [next, other] = ahead.end === 'begin' ? [begin, end] : [end, begin];
		if (!same(other, still)) return apart();
		if (same(next, still)) return still;
		if (!same(next, ahead.by)) return apart();
		before.ahead = undefined;
		return still;
	}
	if (same(begin, end)) return same(begin, still) ? undefined : begin;
	if (!same(begin, still) && !same(end, still)) return undefined;
	const [by, later, now] = same(begin, still)
		? ([end, 'begin', 'end'] as const)
		: ([begin, 'end', 'begin'] as const);
	const first = attribute(shapeChain(root, before.ends[now]!.target)?.[0], 'ID') ?? '';
	const plan = moves.get(root);
	if (plan?.has(first) && !plan.get(first)) return undefined;
	const { target } = before.ends[later]!;
	const way = pending(root, target);
	if (!way || !same(way, by)) return undefined;
	const pins = effectiveCells(shapeChain(root, target)![0]!);
	// Where such a shape ends up is known only after its move.
	if (['PinX', 'PinY'].some((name) => HOLDS_PIN.test(attribute(pins.get(name), 'F') ?? '')))
		return refuseBend('a formula places a shape it is glued to');
	before.ahead = { end: later, by };
	return by;
}
