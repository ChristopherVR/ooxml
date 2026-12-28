import { executableCellFormula, inertDoubleClickFormula } from './cell-formula';
import { unquotedVisioFormula } from './formula-source';
import type { VisioConnectorRoute } from './edit-connector-commands';
import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import type { VisioWalkEnd } from './connector-route-sides';
import { visioWalkPath, visioWalkRoute } from './connector-route-walk';
import type { VisioSpacedConnector } from './connector-spacing';
import type { VisioGlueBox } from './edit-connector-glue';
import { dynamicSites, type ConnectorSite } from './edit-connector-layout';
import { effectiveCells, effectiveNumber } from './edit-stencil-connector';
import { fail } from './package-common';
import { routing } from './routing-code';
import { attribute } from './sheet';

const same = (a: number, b: number) =>
	Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));

/** Where the line from `from` through the middle of a shape ends on what it draws, if that is known. */
export type VisioDrawnEnd = (
	from: VisioRoutePoint,
	through: VisioRoutePoint,
	box: VisioRouteBox,
) => VisioRoutePoint | undefined;

/** A dynamically glued shape as a walking-glue end: side midpoints, bounds, middle and outline. */
export function walkShape(
	box: VisioGlueBox,
	floating = false,
	drawnEnd?: VisioDrawnEnd,
): VisioWalkEnd {
	const [a, b, c, d, e, f] = box.transform;
	const at = (x: number, y: number): VisioRoutePoint => ({
		x: a * x + c * y + e,
		y: b * x + d * y + f,
	});
	const sites = dynamicSites(box, floating);
	const bounds = sites[0]!.box!,
		center = at(box.width / 2, box.height / 2);
	return {
		shape: {
			sites: sites.map((site) => ({ point: site.point, normal: site.normal! })),
			bounds,
			center,
			corners: [at(0, 0), at(box.width, 0), at(box.width, box.height), at(0, box.height)],
			...(floating ? { floating } : {}),
			...(drawnEnd
				? { drawnEnd: (from, through = center) => drawnEnd(from, through, bounds) }
				: {}),
		},
	};
}

/** An end glued to a connection point; one on a side of its shape leaves the shape there. */
export function walkPoint(site: ConnectorSite): VisioWalkEnd {
	const { point, normal, box } = site;
	const onSide =
		normal &&
		box &&
		((Math.abs(normal.y) < 1e-9 && same(point.x, normal.x > 0 ? box.maxX : box.minX)) ||
			(Math.abs(normal.x) < 1e-9 && same(point.y, normal.y > 0 ? box.maxY : box.minY)));
	return { point, ...(onSide ? { leaves: normal } : {}), ...(box ? { of: box } : {}) };
}

/** The path of a stencil connector between its ends, or undefined to use the general router. */
export function stencilConnectorPath(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	route: VisioConnectorRoute,
	obstacles: readonly VisioRouteBox[],
	/** The routing style in effect: the connector's own, or the page's. */
	style = 0,
): VisioRoutePoint[] | undefined {
	return (
		(route === 'right-angle' ? routing().visioStraightWay(style, begin, end) : undefined) ??
		visioWalkRoute(begin, end, route, obstacles, style) ??
		(route === 'right-angle' ? routing().visioWayAround(begin, end, obstacles, style) : undefined)
	);
}

/**
 * What {@link spaceVisioRoute} needs to know of the two ends. Two whole shapes, one of them with
 * connection points, can also be joined over their other sides.
 */
export function spacedEnds(
	begin: VisioWalkEnd,
	end: VisioWalkEnd,
	walked: boolean,
	/** The routing style in effect. */
	style = 0,
): Pick<VisioSpacedConnector, 'begin' | 'end' | 'walked' | 'across' | 'others'> {
	const path = walked && begin.shape && end.shape ? visioWalkPath(begin, end, style) : undefined;
	return {
		begin,
		end,
		walked,
		...(path?.length === 2 ? { across: path[0]!.y === path[1]!.y ? 'y' : 'x' } : {}),
		...(path && path.length !== 3 ? { others: routing().visioWalkWays(begin, end, path) } : {}),
	};
}

/** Other shapes that compute cells from this connector are not recalculated here. */
export function assertNoStencilDependents(root: Element, shape: Element, check: () => void): void {
	const mention = new RegExp(`\\bSheet\\.${attribute(shape, 'ID')}\\s*!`, 'i');
	for (const node of Array.from(root.getElementsByTagName('*'))) {
		check();
		const source = executableCellFormula(attribute(node, 'F'));
		if (
			!source ||
			!mention.test(source) ||
			inertDoubleClickFormula(attribute(node, 'N') ?? '', source)
		)
			continue;
		if (!mention.test(unquotedVisioFormula(source)) && !/\bINDIRECT\s*\(/i.test(source)) continue;
		let owner: Node | null = node;
		while (owner && owner !== shape) owner = owner.parentNode;
		// The connector's own cells (an unglued trigger names its own sheet) follow the layout.
		if (owner === shape) continue;
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'Another shape computes its cells from this connector; they cannot be recalculated.',
		);
	}
}

/**
 * Lay a stencil connector (Visio's Dynamic connector) out along `vertices`. Its own cells are
 * written in Visio's instance form; nothing else on the page may depend on them.
 */
export function layoutStencilConnector(
	root: Element,
	pageId: string,
	shape: Element,
	route: VisioConnectorRoute,
	vertices: readonly VisioRoutePoint[],
	check: () => void,
): readonly string[] {
	const effective = effectiveCells(shape);
	for (const [prefix, point] of [
		['Begin', vertices[0]!],
		['End', vertices.at(-1)!],
	] as const)
		if (
			(!same(effectiveNumber(effective, `${prefix}X`), point.x) ||
				!same(effectiveNumber(effective, `${prefix}Y`), point.y)) &&
			effectiveNumber(effective, `Lock${prefix}`, 0) !== 0
		)
			fail('EDIT_PROTECTED_CELL', 'This connector is protected against moving its ends.');
	assertNoStencilDependents(root, shape, check);
	// A path that cannot follow is only found once the route is written; the connector is then left
	// as it was, since a reroute that was not asked for goes on without it.
	const before = shape.cloneNode(true);
	try {
		routing().writeStencilConnector(shape, route, vertices, check);
	} catch (error) {
		while (shape.firstChild) shape.removeChild(shape.firstChild);
		while (before.firstChild) shape.appendChild(before.firstChild);
		throw error;
	}
	return [pageId];
}
