import type { VisioPage, VisioShape } from '../model';
import type { VisioConnectorRoute } from '../edit-connector-commands';
import {
	chooseSites,
	dynamicSites,
	pointSite,
	routeBox,
	routeVertices,
	type ConnectorSite,
} from '../edit-connector-layout';
import {
	connectionPointIndex,
	isWholeShapeGlueCell,
	type VisioGlueBox,
} from '../edit-connector-glue';
import { walkPoint, walkShape, type VisioDrawnEnd } from '../edit-stencil-connector-layout';
import { loadOnDemand } from '../load-on-demand';
import { connectorRoutePoints, VISIO_LINE_JUMP_LIMITS } from '../line-jumps';
import type { VisioSpacedRoute } from '../connector-spacing';
import { connectorCurveSpans } from '../connector-curve-spans';
import { connectorsFromShape, connectorsToShape, pageShapeIndex } from './page-shape-index';

/** Bound pointer work just as the page painter bounds connector crossings. */
function drawnRoutes(page: VisioPage): Map<string, VisioSpacedRoute> {
	const routes = new Map<string, VisioSpacedRoute>();
	let segments = 0;
	for (const shape of page.shapes) {
		if (shape.kind !== 'connector' || !shape.lineEnds || !shape.geometry?.length) continue;
		const points = connectorRoutePoints(shape);
		if (!points) continue;
		segments += points.length - 1;
		if (
			segments > VISIO_LINE_JUMP_LIMITS.segments ||
			routes.size >= VISIO_LINE_JUMP_LIMITS.connectors
		)
			break;
		const targets = new Set(connectorsFromShape(page, shape.id).map((row) => row.toShapeId));
		routes.set(shape.id, { points, targets });
	}
	return routes;
}

let drawn: Awaited<ReturnType<typeof loadOnDemand>> | undefined;
/**
 * Finds the ways of connectors as Visio draws them, their ends on what a shape draws and their places
 * beside each other. Until it is loaded, with the first preview, they take a general way between the
 * boxes.
 */
export const loadConnectorPreviews = async (): Promise<void> => {
	drawn ??= await loadOnDemand();
};

/** Characters of path data that one preview looks through for the ends of straight connectors. */
const MAX_OUTLINE_WORK = 2_000_000;

/** A connector redrawn for a move preview, in page coordinates with y down (SVG page inches). */
export interface VisioConnectorPreview {
	connectorId: string;
	route: VisioConnectorRoute;
	/** Route vertices, or four/five controls for a curved connector. */
	points: { x: number; y: number }[];
}

/**
 * While shapes are dragged, the connectors glued to them re-routed for the translated shapes,
 * with the same site choice and router the core uses when the move is committed, including the
 * detour a right-angle connector takes around the other shapes of the page. Connectors that move
 * themselves or cannot be resolved are left out.
 */
export function visioConnectorMovePreviews(
	page: VisioPage,
	moved: ReadonlySet<string>,
	delta: { x: number; y: number },
): VisioConnectorPreview[] {
	if (!page.connectors.length || !moved.size) return [];
	const index = pageShapeIndex(page);
	const byId = index.firstTop;
	// Collect only connectors actually glued to at least one moved shape, in page order.
	const candidateIds = new Set<string>();
	for (const movedId of moved) {
		for (const row of connectorsToShape(page, movedId)) {
			if (!moved.has(row.fromShapeId)) candidateIds.add(row.fromShapeId);
		}
	}
	if (!candidateIds.size) return [];
	if (!drawn) loadConnectorPreviews().catch(() => {});
	const code = drawn;
	const spacing = code?.visioConnectorSpacing(page.layout, page.drawingToPageScale ?? 1);
	let routes: Map<string, VisioSpacedRoute> | undefined;
	const box = (shape: VisioShape): VisioGlueBox => {
		const [a, b, c, d, e, f] = shape.transform;
		if (!moved.has(shape.id)) {
			return { width: shape.width, height: shape.height, transform: shape.transform };
		}
		return {
			width: shape.width,
			height: shape.height,
			transform: [a, b, c, d, e + delta.x, f + delta.y],
		};
	};
	let outlineWork = 0;
	/** On what a shape draws, or on its box once the paths are too long to follow the pointer. */
	const drawnEnd =
		(shape: VisioShape): VisioDrawnEnd =>
		(...line) => {
			if (!code) return undefined;
			const outlines = code.shapeOutlines(shape, box(shape).transform);
			for (const { path } of outlines) outlineWork += path.length;
			return outlineWork > MAX_OUTLINE_WORK ? undefined : code.visioOutlineEnd(outlines, ...line);
		};
	// Compute candidate obstacles lazily at most once per call.
	let obstacleEntries: { id: string; box: ReturnType<typeof routeBox> }[] | undefined;
	const obstaclesExcluding = (glued: ReadonlySet<string>) => {
		if (!obstacleEntries) {
			obstacleEntries = [];
			for (let i = 0; i < page.shapes.length; i++) {
				const shape = page.shapes[i]!;
				if (
					shape.kind !== 'connector' &&
					shape.placeable === true &&
					!shape.children.length &&
					!shape.lineEnds &&
					shape.width > 0 &&
					shape.height > 0
				) {
					obstacleEntries.push({ id: shape.id, box: routeBox(box(shape)) });
				}
			}
		}
		const filtered: ReturnType<typeof routeBox>[] = [];
		for (let i = 0; i < obstacleEntries.length; i++) {
			const entry = obstacleEntries[i]!;
			if (!glued.has(entry.id)) filtered.push(entry.box);
		}
		return filtered;
	};
	const result: VisioConnectorPreview[] = [];
	const ordered =
		candidateIds.size === 1
			? (() => {
					const only = byId.get(candidateIds.values().next().value!);
					return only ? [only] : [];
				})()
			: page.shapes.filter((shape) => candidateIds.has(shape.id));
	for (const connector of ordered) {
		if (connector.kind !== 'connector' || !connector.lineEnds) continue;
		const rows = connectorsFromShape(page, connector.id);
		const sites = (cell: 'BeginX' | 'EndX'): ConnectorSite[] | undefined => {
			const row = rows.find((candidate) => candidate.fromCell === cell);
			const target = row ? byId.get(row.toShapeId) : undefined;
			if (row && !target) return undefined;
			if (!row || !target) {
				const [a, b, c, d, e, f] = connector.transform;
				const local = cell === 'BeginX' ? connector.lineEnds!.begin : connector.lineEnds!.end;
				return [{ point: { x: a * local.x + c * local.y + e, y: b * local.x + d * local.y + f } }];
			}
			if (isWholeShapeGlueCell(row.toCell))
				return dynamicSites(box(target), !target.connectionPoints?.length);
			const idx = connectionPointIndex(row.toCell);
			const point = target.connectionPoints?.find((p) => p.index === idx);
			return point ? [pointSite(box(target), point.x, point.y)] : undefined;
		};
		const begin = sites('BeginX'),
			end = sites('EndX');
		if (!begin || !end) continue;
		const walk = (cell: 'BeginX' | 'EndX', found: ConnectorSite[]) => {
			const row = rows.find((candidate) => candidate.fromCell === cell);
			const target = row && isWholeShapeGlueCell(row.toCell) ? byId.get(row.toShapeId) : undefined;
			return target
				? walkShape(box(target), !target.connectionPoints?.length, drawnEnd(target))
				: walkPoint(found[0]!);
		};
		// A stencil connector (Visio's Dynamic connector) is right-angle unless its cells say otherwise.
		const stencil = connector.masterId !== undefined;
		const route = connector.connectorRoute ?? (stencil ? 'right-angle' : 'straight');
		const glued = new Set(rows.map((row) => row.toShapeId));
		// As the core's `connectorObstacles`: the other local placeable shapes of the page.
		const obstacles = route === 'right-angle' ? obstaclesExcluding(glued) : [];
		// A straight connector that was bent by hand keeps its bends; only the moved ends go along.
		const bent = stencil && route === 'straight' ? connectorRoutePoints(connector) : undefined;
		if (bent && bent.length > 2) {
			const goes = (cell: 'BeginX' | 'EndX') =>
				rows.some((row) => row.fromCell === cell && moved.has(row.toShapeId));
			const whole = goes('BeginX') && goes('EndX');
			result.push({
				connectorId: connector.id,
				route,
				points: bent.map(({ x, y }, at) => {
					const along =
						whole || (at === 0 ? goes('BeginX') : at === bent.length - 1 && goes('EndX'));
					return along
						? { x: x + delta.x, y: page.height - y - delta.y }
						: { x, y: page.height - y };
				}),
			});
			continue;
		}
		try {
			const chosen = chooseSites(begin, end);
			// As the core lays a stencil connector out: Visio's side choice, else the router.
			const from = walk('BeginX', begin),
				to = walk('EndX', end);
			const style = connector.connectorStyle ?? spacing?.style ?? 0;
			const walked = stencil
				? ((route === 'right-angle' ? code?.visioStraightWay(style, from, to) : undefined) ??
					code?.visioWalkRoute(from, to, route, obstacles, style) ??
					(route === 'right-angle' ? code?.visioWayAround(from, to, obstacles, style) : undefined))
				: undefined;
			let points = walked ?? routeVertices(route, chosen, obstacles);
			if (route === 'right-angle' && code && spacing) {
				if (!routes) {
					routes = drawnRoutes(page);
					// The lines that follow get their places in order, as in the saved move.
					for (const id of candidateIds) routes.delete(id);
				}
				points = code.spaceVisioRoute(
					points,
					{
						targets: glued,
						style,
						...code.spacedEnds(from, to, !!walked, style),
					},
					[...routes.values()],
					spacing,
					obstacles,
				);
				// Later moved connectors must see earlier ones in their new positions.
				routes.set(connector.id, { points, targets: glued });
			}
			result.push({
				connectorId: connector.id,
				route,
				points: points.map((point) => ({ x: point.x, y: page.height - point.y })),
			});
		} catch {
			// Coinciding ends are refused by the core on release as well.
		}
	}
	return result;
}

/** SVG path data for a connector preview. */
export function visioConnectorPreviewPath(preview: VisioConnectorPreview): string {
	const [first, ...rest] = preview.points;
	if (!first) return '';
	const point = (p: { x: number; y: number }) => `${p.x} ${p.y}`;
	const spans = preview.route === 'curved' ? connectorCurveSpans(preview.points) : [];
	return spans.length
		? `M ${point(first)} ${spans.map((span) => `C ${span.slice(1).map(point).join(' ')}`).join(' ')}`
		: `M ${point(first)} ${rest.map((p) => `L ${point(p)}`).join(' ')}`;
}
