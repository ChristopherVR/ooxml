import { describe, expect, it } from 'vitest';

import { LASER_POINTER_DOT_SIZE_PX } from './annotation-overlay';
import {
	PRESENTATION_HIGHLIGHTER_OPACITY,
	PRESENTATION_HIGHLIGHTER_WIDTH,
	PRESENTATION_PEN_WIDTH,
} from './controller/presentation-ink-controller';
import { PRESENT_BLACKOUT_Z } from './presentation-blackboard';
import { createInitialPresentationSnapshot } from './presentation-session';
import type { PresentationInkStroke, PresentationSnapshot } from './presentation-session-types';
import {
	createPresenterInkInput,
	PRESENTER_MIRROR_LAYER_STYLE,
	PRESENTER_MIRROR_SVG,
	PRESENTER_MIRROR_Z,
	presenterInkMirror,
	presenterInkPoint,
} from './presenter-ink-mirror';

const stroke = (overrides: Partial<PresentationInkStroke> = {}): PresentationInkStroke => ({
	id: 's1',
	slideIndex: 0,
	tool: 'pen',
	color: '#ff0000',
	width: 3,
	points: [
		{ x: 0.1, y: 0.2 },
		{ x: 0.5, y: 0.5 },
	],
	...overrides,
});

const snapshotWith = (patch: Partial<PresentationSnapshot>): PresentationSnapshot => ({
	...createInitialPresentationSnapshot(),
	...patch,
});

describe('presenterInkMirror', () => {
	it('draws the strokes of the snapshot slide in the stretched 0..100 box', () => {
		const mirror = presenterInkMirror(
			snapshotWith({
				slideIndex: 1,
				inkStrokes: [
					stroke({ id: 'a', slideIndex: 0 }),
					stroke({ id: 'b', slideIndex: 1, tool: 'highlighter', color: '#ffff00', width: 14 }),
				],
			}),
		);
		expect(mirror.paths).toEqual([
			{
				id: 'b',
				d: 'M 10 20 L 50 50',
				stroke: '#ffff00',
				strokeWidth: 14,
				opacity: PRESENTATION_HIGHLIGHTER_OPACITY,
			},
		]);
		expect(PRESENTER_MIRROR_SVG).toEqual({ viewBox: '0 0 100 100', preserveAspectRatio: 'none' });
	});

	it('hides the ink while Ctrl+M hides the markup', () => {
		const mirror = presenterInkMirror(
			snapshotWith({ inkStrokes: [stroke()], inkMarkupVisible: false }),
		);
		expect(mirror.paths).toEqual([]);
	});

	it('places the laser dot by fraction of the slide box, at a fixed size', () => {
		const mirror = presenterInkMirror(
			snapshotWith({ pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' } }),
		);
		expect(mirror.laser).toMatchObject({
			left: '25%',
			top: '75%',
			width: `${LASER_POINTER_DOT_SIZE_PX}px`,
			height: `${LASER_POINTER_DOT_SIZE_PX}px`,
		});
		expect(presenterInkMirror(snapshotWith({})).laser).toBeNull();
	});

	it('stacks above the blackout sheet and never takes input', () => {
		expect(PRESENTER_MIRROR_Z).toBe(PRESENT_BLACKOUT_Z + 1);
		expect(PRESENTER_MIRROR_LAYER_STYLE).toMatchObject({
			position: 'absolute',
			inset: '0',
			zIndex: String(PRESENTER_MIRROR_Z),
			pointerEvents: 'none',
		});
	});
});

describe('presenterInkPoint', () => {
	// A 16:9 slide letterboxed in a 4:3 pane: the slide box starts 75px down.
	const slideRect = { left: 0, top: 75, width: 800, height: 450 };

	it('measures against the slide box, not the pane around it', () => {
		expect(presenterInkPoint({ clientX: 400, clientY: 300 }, slideRect)).toEqual({
			x: 0.5,
			y: 0.5,
		});
		expect(presenterInkPoint({ clientX: 200, clientY: 75 }, slideRect)).toEqual({ x: 0.25, y: 0 });
	});

	it('clamps a point in the letterbox bars onto the slide edge', () => {
		expect(presenterInkPoint({ clientX: 900, clientY: 10 }, slideRect)).toEqual({ x: 1, y: 0 });
	});
});

describe('createPresenterInkInput', () => {
	function harness(initial: Partial<PresentationSnapshot>) {
		let snapshot = snapshotWith(initial);
		let ids = 0;
		const input = createPresenterInkInput({
			getSnapshot: () => snapshot,
			update: (patch) => {
				snapshot = { ...snapshot, ...patch };
			},
			createId: () => `stroke-${++ids}`,
		});
		return { input, get: () => snapshot };
	}

	it('draws a pen stroke on the current slide and captures the pointer', () => {
		const h = harness({
			slideIndex: 2,
			pointer: { tool: 'pen', x: 0.5, y: 0.5, color: '#00ff00' },
		});
		expect(h.input.pointerDown({ x: 0.1, y: 0.1 })).toBe(true);
		h.input.pointerMove({ x: 0.2, y: 0.3 }, 1);
		h.input.pointerUp();
		h.input.pointerMove({ x: 0.9, y: 0.9 }, 1);
		expect(h.get().inkStrokes).toEqual([
			{
				id: 'stroke-1',
				slideIndex: 2,
				tool: 'pen',
				color: '#00ff00',
				width: PRESENTATION_PEN_WIDTH,
				points: [
					{ x: 0.1, y: 0.1 },
					{ x: 0.2, y: 0.3 },
				],
			},
		]);
	});

	it('uses the shared highlighter width', () => {
		const h = harness({ pointer: { tool: 'highlighter', x: 0, y: 0, color: '#ffff00' } });
		h.input.pointerDown({ x: 0.5, y: 0.5 });
		expect(h.get().inkStrokes?.[0]?.width).toBe(PRESENTATION_HIGHLIGHTER_WIDTH);
	});

	it('moves the laser without drawing', () => {
		const h = harness({ pointer: { tool: 'laser', x: 0.5, y: 0.5, color: '#ef4444' } });
		expect(h.input.pointerDown({ x: 0.1, y: 0.2 })).toBe(false);
		h.input.pointerMove({ x: 0.3, y: 0.4 }, 0);
		expect(h.get().pointer).toMatchObject({ tool: 'laser', x: 0.3, y: 0.4 });
		expect(h.get().inkStrokes).toEqual([]);
	});

	it('erases strokes near the point on the current slide only', () => {
		const h = harness({
			slideIndex: 0,
			pointer: { tool: 'eraser', x: 0, y: 0, color: '#ef4444' },
			inkStrokes: [stroke({ id: 'here' }), stroke({ id: 'other', slideIndex: 1 })],
		});
		h.input.pointerDown({ x: 0.5, y: 0.5 });
		expect(h.get().inkStrokes?.map((s) => s.id)).toEqual(['other']);
	});

	it('keeps every point when the binding hands the merged snapshot back later', () => {
		// A framework re-renders after several pointer events: the snapshot the
		// input reads stays the old one until then.
		const external = snapshotWith({ pointer: { tool: 'pen', x: 0, y: 0, color: '#000' } });
		const patches: Partial<PresentationSnapshot>[] = [];
		const input = createPresenterInkInput({
			getSnapshot: () => external,
			update: (patch) => patches.push(patch),
			createId: () => 'deferred',
		});
		input.pointerDown({ x: 0.1, y: 0.1 });
		input.pointerMove({ x: 0.2, y: 0.2 }, 1);
		input.pointerMove({ x: 0.3, y: 0.3 }, 1);
		expect(patches.at(-1)?.inkStrokes?.[0]?.points).toHaveLength(3);
	});

	it('does nothing with no tool armed', () => {
		const h = harness({});
		expect(h.input.pointerDown({ x: 0.5, y: 0.5 })).toBe(false);
		h.input.pointerMove({ x: 0.6, y: 0.6 }, 1);
		expect(h.get().inkStrokes).toEqual([]);
	});
});
