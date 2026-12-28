import {
	relevantObstacles,
	routeCrossings,
	VISIO_ROUTE_CLEARANCE as CLEARANCE,
} from './connector-route-avoid';
import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import { visioPassShapes } from './connector-route-ways';

/**
 * The path recorded from Visio 16 for an aligned free Dynamic connector while placeable shapes
 * move across it (see {@link visioPassShapes}). When the last one clears, the run does not return to
 * a straight line: it lies beside it, below a horizontal line or right of an upright one.
 */
export function freeConnectorObstaclePath(
	begin: VisioRoutePoint,
	end: VisioRoutePoint,
	obstacles: readonly VisioRouteBox[],
	cleared: boolean,
): VisioRoutePoint[] | undefined {
	const around = visioPassShapes(begin, end, obstacles);
	if (around || !cleared) return around;
	const upright = Math.abs(begin.x - end.x) < 1e-9;
	if (!upright && Math.abs(begin.y - end.y) >= 1e-9) return undefined;
	const beside = ({ x, y }: VisioRoutePoint) =>
		upright ? { x: x + CLEARANCE, y } : { x, y: y - CLEARANCE };
	const path = [begin, beside(begin), beside(end), end];
	return routeCrossings(path, relevantObstacles(begin, end, obstacles)) ? undefined : path;
}
