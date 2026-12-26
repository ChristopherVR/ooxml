/**
 * The 1-D connectors of a layout (`conn` with `dim="1D"`): the straight and bent lines between two
 * shapes, routed from the public layout definition alone (ECMA-376 Part 1, 21.4.2 and 21.4.7):
 * `begPts` / `endPts` name the points joined, `connRout` the route (`stra` when absent), `bendPt`
 * the end the bend is measured from and the `bendDist` constraint how far away it is.
 *
 * What the definition leaves to the application is not guessed: a line with an arrowhead or a
 * padding, an `auto` or `radial` connection point, a bend that meets a corner (the definition does
 * not say from which side) or a curve is reported as missing.
 */

import { connectorEnds } from './alg-connector';
import type { Box, EngineNode } from './engine-node';
import { engineStyleLabel } from './style-label';

interface Point {
	x: number;
	y: number;
}

/** One connector as the corners of its polyline, in points. */
export interface ConnectorLine {
	points: Point[];
	styleLabel?: string;
	/** The data point the line leads to. */
	nodeId?: string;
	/** The transition point the line presents, and the layout node that presents it. */
	transitionId: string;
	role: string;
}

export interface ConnectorLines {
	lines: ConnectorLine[];
	/** Whether the layout has a connector this module does not route. */
	missing: boolean;
}

/** A point on an edge's middle, and whether a line meets that edge vertically. */
interface Site extends Point {
	vertical: boolean;
}

function site(box: Box, name: string): Site | undefined {
	const midX = box.x + box.w / 2;
	const midY = box.y + box.h / 2;
	switch (name) {
		case 'tCtr':
			return { x: midX, y: box.y, vertical: true };
		case 'bCtr':
			return { x: midX, y: box.y + box.h, vertical: true };
		case 'midL':
			return { x: box.x, y: midY, vertical: false };
		case 'midR':
			return { x: box.x + box.w, y: midY, vertical: false };
		default:
			return undefined;
	}
}

/** The place of any connection point the definition fixes, corners and the centre included. */
export function connectionPoint(box: Box, name: string): Point | undefined {
	switch (name) {
		case 'ctr':
			return { x: box.x + box.w / 2, y: box.y + box.h / 2 };
		case 'tL':
			return { x: box.x, y: box.y };
		case 'tR':
			return { x: box.x + box.w, y: box.y };
		case 'bL':
			return { x: box.x, y: box.y + box.h };
		case 'bR':
			return { x: box.x + box.w, y: box.y + box.h };
		default: {
			const middle = site(box, name);
			return middle && { x: middle.x, y: middle.y };
		}
	}
}

/** The points a `begPts` / `endPts` list names; `undefined` when `find` does not know one. */
function named<T extends Point>(
	box: Box,
	list: string | undefined,
	find: (box: Box, name: string) => T | undefined,
): T[] | undefined {
	// The list comes from the file: repeated names must not multiply the pairs compared below.
	const names = [...new Set((list ?? '').split(/[\s,]+/u).filter(Boolean))];
	const found = names.flatMap((name) => find(box, name) ?? []);
	return found.length > 0 && found.length === names.length ? found : undefined;
}

/** The pair of points closest to each other. */
function nearest<T extends Point>(begins: readonly T[], ends: readonly T[]): [T, T] {
	let best: [T, T] = [begins[0]!, ends[0]!];
	let distance = Infinity;
	for (const begin of begins) {
		for (const end of ends) {
			const next = Math.hypot(end.x - begin.x, end.y - begin.y);
			if (next < distance) {
				distance = next;
				best = [begin, end];
			}
		}
	}
	return best;
}

/** The bend's distance from the begin site along the leaving axis; half way when none is given. */
function bendOffset(
	span: number,
	bendDist: number | undefined,
	bendPt: string | undefined,
): number {
	if (bendDist === undefined || !Number.isFinite(bendDist) || bendPt === 'def') {
		return span / 2;
	}
	const distance = Math.sign(span) * Math.min(Math.abs(span), Math.max(0, bendDist));
	return bendPt === 'end' ? span - distance : distance;
}

/** The corners of a bent line: one bend between crossing directions, two between parallel ones. */
export function bentRoute(
	begin: Site,
	end: Site,
	bendDist: number | undefined,
	bendPt: string | undefined,
): Point[] {
	const from = { x: begin.x, y: begin.y };
	const to = { x: end.x, y: end.y };
	let bends: Point[];
	if (begin.vertical !== end.vertical) {
		bends = [begin.vertical ? { x: from.x, y: to.y } : { x: to.x, y: from.y }];
	} else if (begin.vertical) {
		const y = from.y + bendOffset(to.y - from.y, bendDist, bendPt);
		bends = [
			{ x: from.x, y },
			{ x: to.x, y },
		];
	} else {
		const x = from.x + bendOffset(to.x - from.x, bendDist, bendPt);
		bends = [
			{ x, y: from.y },
			{ x, y: to.y },
		];
	}
	const straight = from.x === to.x || from.y === to.y;
	return straight && begin.vertical === end.vertical ? [from, to] : [from, ...bends, to];
}

/** The scale of the hierarchy item that holds a shape (often a box inside the placed composite). */
function placedScale(shape: EngineNode): number {
	let node: EngineNode | undefined = shape;
	while (node && node.hierScale === undefined) node = node.parent;
	return node?.hierScale ?? 1;
}

function route(node: EngineNode): Point[] | undefined {
	const { params } = node.alg;
	const { src, dst } = connectorEnds(node);
	if (!src?.box || !dst?.box) {
		return undefined;
	}
	if (params.connRout !== 'bend') {
		const begins = named(src.box, params.begPts, connectionPoint);
		const ends = named(dst.box, params.endPts, connectionPoint);
		return begins && ends && nearest(begins, ends);
	}
	const begins = named(src.box, params.begPts, site);
	const ends = named(dst.box, params.endPts, site);
	if (!begins || !ends) {
		return undefined;
	}
	const bendDist = node.values.get('bendDist');
	return bentRoute(
		...nearest(begins, ends),
		// The constraint is in the definition's own space, which the hierarchy scaled to fit.
		bendDist === undefined ? undefined : bendDist * placedScale(dst),
		params.bendPt,
	);
}

function connectorLine(node: EngineNode): ConnectorLine | undefined {
	const { params } = node.alg;
	if (
		!['stra', 'bend'].includes(params.connRout ?? 'stra') ||
		params.dim !== '1D' ||
		(params.begSty ?? 'noArr') !== 'noArr' ||
		(params.endSty ?? 'arr') !== 'noArr' ||
		(node.values.get('begPad') ?? 0) !== 0 ||
		(node.values.get('endPad') ?? 0) !== 0
	) {
		return undefined;
	}
	const points = route(node);
	if (!points) {
		return undefined;
	}
	if (!points.every(({ x, y }) => Number.isFinite(x) && Number.isFinite(y))) {
		return undefined;
	}
	const styleLabel = engineStyleLabel(node);
	const nodeId = connectorEnds(node).dst?.point.source?.id;
	return {
		points,
		transitionId: node.point.id,
		role: node.name,
		...(styleLabel ? { styleLabel } : {}),
		...(nodeId ? { nodeId } : {}),
	};
}

/** Every drawn 1-D connector of a laid-out tree. */
export function connectorLines(root: EngineNode): ConnectorLines {
	const out: ConnectorLines = { lines: [], missing: false };
	const visit = (node: EngineNode): void => {
		const shape = node.shape;
		if (
			node.alg.type === 'conn' &&
			node.alg.params.dim === '1D' &&
			shape?.type === 'conn' &&
			!shape.hideGeom
		) {
			const line = connectorLine(node);
			if (line) out.lines.push(line);
			else out.missing = true;
		}
		node.children.forEach(visit);
	};
	visit(root);
	return out;
}
