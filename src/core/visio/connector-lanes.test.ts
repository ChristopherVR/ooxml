import { beforeAll, describe, expect, it } from 'vitest';
import recorded from './__fixtures__/connector-lanes-native.json';
import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import type { VisioEdit } from './edit-commands';
import type { VisioWalkEnd } from './connector-route-sides';
import { spaceVisioRoute, visioConnectorSpacing, type VisioSpacedRoute } from './connector-spacing';
import { pointSite, routeBox, routeVertices } from './edit-connector-layout';
import type { VisioGlueBox } from './edit-connector-glue';
import {
	spacedEnds,
	stencilConnectorPath,
	walkPoint,
	walkShape,
} from './edit-stencil-connector-layout';
import { transform } from './geometry';
import { prepareRouting } from './routing-code';

interface Case {
	name: string;
	page: Readonly<Record<string, number>>;
	/** x y width height, then an angle in radians, `points` and `block`. */
	shapes: readonly string[];
	/** Begin and end: a shape, a connection point of a shape, or a point of the page. */
	connectors: readonly string[];
	routes: readonly string[];
}
const cases = recorded.cases as unknown as Case[];

/** What the recording of a case looks like when this editor draws its connectors one by one. */
function replay({ page, shapes, connectors }: Case): string[] {
	const drawn = shapes.map((spec) => {
		const [x, y, width, height, ...rest] = spec.split(' ');
		const [w, h] = [Number(width), Number(height)];
		const angle = Number(rest.find((item) => /\d/.test(item)) ?? 0);
		const box: VisioGlueBox = {
			width: w,
			height: h,
			transform: transform(Number(x), Number(y), w / 2, h / 2, angle, false, false),
		};
		return { box, points: rest.includes('points'), block: rest.includes('block') };
	});
	const spacing = visioConnectorSpacing({
		lineAdjustFrom: page.LineAdjustFrom ?? 0,
		lineAdjustTo: page.LineAdjustTo ?? 0,
		routeStyle: page.RouteStyle ?? 0,
		...(page.LineToLineX === undefined ? {} : { lineToLineX: page.LineToLineX }),
		...(page.LineToLineY === undefined ? {} : { lineToLineY: page.LineToLineY }),
		...(page.AvenueSizeX === undefined ? {} : { avenueSizeX: page.AvenueSizeX }),
		...(page.AvenueSizeY === undefined ? {} : { avenueSizeY: page.AvenueSizeY }),
		...(page.BlockSizeX === undefined ? {} : { blockSizeX: page.BlockSizeX }),
		...(page.BlockSizeY === undefined ? {} : { blockSizeY: page.BlockSizeY }),
	});
	const routes: VisioSpacedRoute[] = [];
	const joined = new Set<string>();
	for (const line of connectors) {
		const targets = new Set<string>();
		const site = (text: string): VisioWalkEnd => {
			if (text.includes(',')) {
				const [x, y] = text.split(',').map(Number);
				return { point: { x: x!, y: y! } };
			}
			const [id, point] = text.split('.');
			targets.add(id!);
			const { box, points } = drawn[Number(id) - 1]!;
			if (!point) return walkShape(box, !points);
			const [x, y] = [
				[box.width / 2, 0],
				[box.width, box.height / 2],
				[box.width / 2, box.height],
				[0, box.height / 2],
			][Number(point) - 1]!;
			return walkPoint(pointSite(box, x!, y!));
		};
		const [begin, end] = line.split(' ').map(site) as [VisioWalkEnd, VisioWalkEnd];
		// Visio makes a shape placeable once a connector is glued to it.
		for (const id of targets) joined.add(id);
		const obstacles: VisioRouteBox[] = drawn
			.filter((shape, index) => {
				const id = String(index + 1);
				return (shape.block || joined.has(id)) && !targets.has(id);
			})
			.map((shape) => routeBox(shape.box));
		const walked = stencilConnectorPath(begin, end, 'right-angle', obstacles, page.RouteStyle ?? 0);
		const at = (side: VisioWalkEnd) => ({ point: side.point ?? side.shape!.center });
		const points = spaceVisioRoute(
			walked ?? routeVertices('right-angle', { begin: at(begin), end: at(end) }, obstacles),
			{ targets, ...spacedEnds(begin, end, !!walked, page.RouteStyle ?? 0) },
			routes,
			spacing,
			obstacles,
		);
		routes.push({ points, targets });
	}
	return routes.map(({ points }) =>
		points.map(({ x, y }: VisioRoutePoint) => `${x},${y}`).join(' '),
	);
}
const numbers = (routes: readonly string[]) =>
	routes.map((route) => route.split(' ').map((point) => point.split(',').map(Number)));
/**
 * Not drawn like Visio: ways round several shapes from a free begin to a glued end, which the general
 * router draws, one of the lines from a point past a whole shape, and the cases recorded as open.
 */
const OPEN =
	/^open: |at the end: corner, level legs of both$|^point to shape, style 3, shifted 1\.6$/;

describe('connectors where Visio 16 puts them', () => {
	beforeAll(() => prepareRouting([], [{ type: 'glue-connector' } as VisioEdit]));
	for (const item of cases)
		if (!OPEN.test(item.name))
			it(item.name, () => {
				const drawn = numbers(replay(item)),
					visio = numbers(item.routes);
				// Equal to a thousandth of an inch, or shown as the two routes that differ.
				const same = visio.every(
					(route, index) =>
						route.length === drawn[index]!.length &&
						route.every((point, at) =>
							point.every((value, axis) => Math.abs(value - drawn[index]![at]![axis]!) < 1e-3),
						),
				);
				if (!same) expect(drawn).toEqual(visio);
				expect(same).toBe(true);
			});
});
