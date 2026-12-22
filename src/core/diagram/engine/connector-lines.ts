/**
 * The bent 1-D connectors of a hierarchy (`conn` with `connRout="bend"`, `dim="1D"`): the lines
 * from a parent to its children, routed from the public layout definition alone (ECMA-376 Part 1,
 * 21.4.2 and 21.4.7): `begPts` / `endPts` name the points joined, `bendPt` the end the bend is
 * measured from and the `bendDist` constraint how far away it is.
 *
 * What the definition leaves to the application is not guessed: a line with an arrowhead, a
 * padding, a corner, `auto` or `radial` connection point, or another route is reported as missing.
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
}

export interface ConnectorLines {
	lines: ConnectorLine[];
	/** Whether the layout has a connector this module does not route. */
	missing: boolean;
}

/** A connection point, and whether a line meets that edge vertically. */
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

/** The sites a `begPts` / `endPts` list names; `undefined` when one of them is not routed here. */
function sites(box: Box, list: string | undefined): Site[] | undefined {
	const names = (list ?? '').split(/[\s,]+/u).filter(Boolean);
	const found = names.flatMap((name) => site(box, name) ?? []);
	return found.length > 0 && found.length === names.length ? found : undefined;
}

/** The pair of sites closest to each other. */
function nearest(begins: readonly Site[], ends: readonly Site[]): [Site, Site] {
	let best: [Site, Site] = [begins[0]!, ends[0]!];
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

function connectorLine(node: EngineNode): ConnectorLine | undefined {
	const { params } = node.alg;
	if (
		params.connRout !== 'bend' ||
		params.dim !== '1D' ||
		(params.begSty ?? 'noArr') !== 'noArr' ||
		(params.endSty ?? 'arr') !== 'noArr' ||
		(node.values.get('begPad') ?? 0) !== 0 ||
		(node.values.get('endPad') ?? 0) !== 0
	) {
		return undefined;
	}
	const { src, dst } = connectorEnds(node);
	const begins = src?.box && sites(src.box, params.begPts);
	const ends = dst?.box && sites(dst.box, params.endPts);
	if (!begins || !ends) {
		return undefined;
	}
	const bendDist = node.values.get('bendDist');
	const points = bentRoute(
		...nearest(begins, ends),
		// The constraint is in the definition's own space, which the hierarchy scaled to fit.
		bendDist === undefined ? undefined : bendDist * placedScale(dst),
		params.bendPt,
	);
	if (!points.every(({ x, y }) => Number.isFinite(x) && Number.isFinite(y))) {
		return undefined;
	}
	const styleLabel = engineStyleLabel(node);
	const nodeId = dst.point.source?.id;
	return { points, ...(styleLabel ? { styleLabel } : {}), ...(nodeId ? { nodeId } : {}) };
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
