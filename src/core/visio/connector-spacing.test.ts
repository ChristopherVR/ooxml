import { describe, expect, it } from 'vitest';
import {
	VISIO_CONNECTOR_SPACING_DEFAULTS,
	spaceVisioRoute,
	visioConnectorSpacing,
	type VisioSpacedRoute,
} from './connector-spacing';
import { VISIO_LANE_LIMIT, visioLanes } from './connector-lanes';
import type { VisioRouteBox } from './connector-route';
import { walkShape } from './edit-stencil-connector-layout';

const p = (x: number, y: number) => ({ x, y });
/** A Z route from (0, 0) to (4, 2) whose middle run is vertical at x = 2. */
const zed = [p(0, 0), p(2, 0), p(2, 2), p(4, 2)];
const other = (points: { x: number; y: number }[], ...targets: string[]): VisioSpacedRoute => ({
	points,
	targets: new Set(targets),
});
const defaults = VISIO_CONNECTOR_SPACING_DEFAULTS;

describe('parallel connector spacing', () => {
	it('reads the cells of Page Setup > Layout and Routing', () => {
		expect(visioConnectorSpacing(undefined)).toEqual(defaults);
		expect(visioConnectorSpacing({ lineAdjustFrom: 2, lineAdjustTo: 1 })).toMatchObject({
			separate: 2,
			overlap: 1,
		});
		expect(visioConnectorSpacing({ lineToLineX: 0.25, lineToLineY: -1 }, 2)).toMatchObject({
			lineToLineX: 0.5,
			lineToLineY: 0,
			avenueSizeX: 0.75,
		});
	});

	it('moves an interior run that lies on an unrelated connector by one line spacing', () => {
		const spaced = spaceVisioRoute(
			zed,
			{ targets: new Set(['A', 'B']) },
			[other([p(2, -1), p(2, 3)], 'C', 'D')],
			defaults,
		);
		expect(spaced).toEqual([p(0, 0), p(2.125, 0), p(2.125, 2), p(4, 2)]);
	});

	it('keeps the ends where they are glued', () => {
		const spaced = spaceVisioRoute(
			zed,
			{ targets: new Set() },
			[other([p(2, -1), p(2, 3)])],
			defaults,
		);
		expect(spaced[0]).toEqual(zed[0]);
		expect(spaced.at(-1)).toEqual(zed.at(-1));
	});

	it('steps further out while the nearer place is also taken', () => {
		const spaced = spaceVisioRoute(
			zed,
			{ targets: new Set() },
			[other([p(2, -1), p(2, 3)]), other([p(2.125, -1), p(2.125, 3)])],
			defaults,
		);
		// +1/8 is taken, so the other side, -1/8, is next.
		expect(spaced[1]).toEqual(p(1.875, 0));
	});

	it('lets related connectors (sharing a glued shape) overlap unless all lines are separated', () => {
		const shared = [other([p(2, -1), p(2, 3)], 'A')];
		expect(spaceVisioRoute(zed, { targets: new Set(['A', 'B']) }, shared, defaults)).toEqual(zed);
		expect(
			spaceVisioRoute(
				zed,
				{ targets: new Set(['A', 'B']) },
				shared,
				visioConnectorSpacing({ lineAdjustFrom: 1 }),
			)[1],
		).toEqual(p(2.125, 0));
	});

	it('does nothing when the page separates no lines or the spacing is zero', () => {
		const blocker = [other([p(2, -1), p(2, 3)])];
		expect(
			spaceVisioRoute(
				zed,
				{ targets: new Set() },
				blocker,
				visioConnectorSpacing({ lineAdjustFrom: 2 }),
			),
		).toEqual(zed);
		expect(
			spaceVisioRoute(
				zed,
				{ targets: new Set() },
				blocker,
				visioConnectorSpacing({ lineToLineX: 0, lineToLineY: 0 }),
			),
		).toEqual(zed);
	});

	it('leaves runs that only touch, cross or are parallel at a distance', () => {
		const touching = [other([p(2, 2), p(2, 5)])];
		const crossing = [other([p(1, 1), p(3, 1)])];
		const apart = [other([p(2.5, -1), p(2.5, 3)])];
		for (const others of [touching, crossing, apart])
			expect(spaceVisioRoute(zed, { targets: new Set() }, others, defaults)).toEqual(zed);
	});

	it('never moves a run so far that a neighbouring run turns back into its shape', () => {
		// The first run is 0.1 long, so the middle run may only move right.
		const short = [p(0, 0), p(0.1, 0), p(0.1, 2), p(4, 2)];
		const spaced = spaceVisioRoute(
			short,
			{ targets: new Set() },
			[other([p(0.1, -1), p(0.1, 3)])],
			defaults,
		);
		expect(spaced[1]).toEqual(p(0.225, 0));
	});

	it('does not move a run into an obstacle', () => {
		const spaced = spaceVisioRoute(
			zed,
			{ targets: new Set() },
			[other([p(2, -1), p(2, 3)])],
			defaults,
			[{ minX: 2.05, minY: 0.5, maxX: 2.2, maxY: 1.5 }],
		);
		expect(spaced[1]).toEqual(p(1.875, 0));
	});

	it('keeps one- and two-run routes fixed without a sliding end', () => {
		const straight = [p(0, 0), p(4, 0)];
		const ell = [p(0, 0), p(2, 0), p(2, 2)];
		expect(
			spaceVisioRoute(straight, { targets: new Set() }, [other([p(-1, 0), p(5, 0)])], defaults),
		).toEqual(straight);
		expect(
			spaceVisioRoute(ell, { targets: new Set() }, [other([p(-1, 0), p(5, 0)])], defaults),
		).toEqual(ell);
	});

	const side = (x: number, y: number, size = 1) =>
		walkShape({ width: size, height: size, transform: [1, 0, 0, 1, x, y] }, true);

	it('spreads a single run only when both ends lie on sides that let them', () => {
		const straight = [p(0, 0), p(4, 0)];
		const others = [other([p(1, 0), p(3, 0)])];
		const begin = side(-1, -0.5),
			end = side(4, -0.5);
		const spread = (ends: object, obstacles: VisioRouteBox[] = []) =>
			spaceVisioRoute(straight, { targets: new Set(), ...ends }, others, defaults, obstacles);
		expect(spread({ begin, end })).toEqual([p(0, -0.28125), p(4, -0.28125)]);
		expect(spread({ begin })).toEqual(straight);
		expect(spread({ end })).toEqual(straight);
		// The lower part of the side is covered, so the line lies in the middle of the free part.
		expect(spread({ begin, end }, [{ minX: 2, maxX: 3, minY: -1, maxY: 0.1 }])).toEqual([
			p(0, 0.3),
			p(4, 0.3),
		]);
	});

	it('moves only the floating leg of an elbow when the far end is fixed', () => {
		const elbow = [p(0, 0), p(2, 0), p(2, 2)];
		expect(
			spaceVisioRoute(
				elbow,
				{ targets: new Set(), begin: side(-1, -0.5), end: { point: p(2, 2) } },
				[other(elbow)],
				defaults,
			),
		).toEqual([p(0, 0.25), p(2, 0.25), p(2, 2)]);
	});

	it('halves the space between lines when a side is full, whatever the avenue is', () => {
		// Recorded in Visio 16: five lines between two columns, by avenue, line and block size.
		const places = (kind: 'right-angle' | 'flow', avenue: number, line: number, up = true) =>
			visioLanes(kind, { line, avenue, block: 0.25, across: 5, increasing: true, rising: up }, 9)
				.slice(0, 4)
				.map((place) => Number(place.toFixed(5)));
		expect(places('right-angle', 0.9, 0.2)).toEqual([0.45, 0.25, 0.35, 0.15]);
		expect(places('right-angle', 0.5, 0.125)).toEqual([0.25, 0.125, 0.1875, 0.0625]);
		expect(places('flow', 0.6, 0.17)).toEqual([0.3, 0.47, 0.385, 0.215]);
	});

	it('looks at a bounded number of places whatever the page and its connectors say', () => {
		const layouts = [
			{ lineToLineX: 1e-9, lineToLineY: 1e-9, avenueSizeX: 1e4, blockSizeX: 1e6 },
			{ lineToLineX: 1e6, lineToLineY: 1e6, avenueSizeX: 1e-9 },
			{ lineToLineX: 0, lineToLineY: 0, avenueSizeX: 0, blockSizeX: 0 },
			{ lineToLineX: 1e-300, lineToLineY: 1e-300 },
			{ avenueSizeX: 1e-300 },
			{ lineToLineX: 1e-300, avenueSizeX: 1e-300, blockSizeX: 1e-300 },
		];
		for (const layout of layouts)
			for (const routeStyle of [0, 5, 17, 22, 99]) {
				const page = visioConnectorSpacing({ ...layout, routeStyle, lineAdjustFrom: 1 });
				for (const increasing of [true, false])
					for (const [kind, rising] of [
						['flow', true],
						['right-angle', true],
						['right-angle', false],
					] as const) {
						const lanes = visioLanes(
							kind,
							{
								line: page.lineToLineX,
								avenue: page.avenueSizeX,
								block: page.blockSizeX,
								across: 1e6,
								increasing,
								rising,
							},
							1e6,
						);
						expect(lanes.length).toBeLessThanOrEqual(VISIO_LANE_LIMIT + 2);
					}
			}
		const many = Array.from({ length: 5000 }, () => other([p(0, 0), p(4, 0)]));
		const start = performance.now();
		spaceVisioRoute(
			[p(0, 0), p(4, 0)],
			{ targets: new Set(), begin: side(-1, -0.5), end: side(4, -0.5) },
			many,
			defaults,
			Array.from({ length: 5000 }, (_, index) => ({
				minX: 1,
				maxX: 2,
				minY: index / 1e4 - 0.5,
				maxY: index / 1e4 - 0.49995,
			})),
		);
		expect(performance.now() - start).toBeLessThan(5000);
	});
});
