/** The turns are those of the `dsp:txXfrm` PowerPoint caches for its own built-in layouts. */
import { describe, expect, it } from 'vitest';

import type { EngineNode } from './engine-node';
import { labelCounterTurn, labelFrame } from './label-frame';

function node(over: Partial<EngineNode>): EngineNode {
	return {
		name: 'text',
		point: { id: 'p', type: 'node', children: [] },
		alg: { type: 'tx', params: {} },
		presOf: [],
		hasPresOf: false,
		presOfAnchored: false,
		constraints: [],
		rules: [],
		vars: {},
		children: [],
		order: 0,
		values: new Map(),
		minValues: new Map(),
		maxValues: new Map(),
		deferred: [],
		groups: [],
		rotation: 0,
		box: { x: 0, y: 0, w: 72, h: 36 },
		...over,
	};
}
const shape = (rot: number): NonNullable<EngineNode['shape']> =>
	({ type: 'rect', rot, adj: {} }) as unknown as NonNullable<EngineNode['shape']>;

describe('words of a turned shape', () => {
	it.each([
		[90, -90],
		[120, -90],
		[180, -180],
		[240, -270],
		[320, 0],
		[356, 0],
	])('undoes the whole quarter turns of %i degrees by default', (rotation, counter) => {
		expect(labelCounterTurn(rotation) + 0).toBe(counter);
	});

	it.each([
		[40, 0],
		[90, 0],
		[150, 180],
		[270, 0],
		[320, 0],
	])(
		'follows a turn of %i degrees with autoTxRot="grav" unless upside down',
		(rotation, counter) => {
			expect(labelCounterTurn(rotation, 'grav')).toBe(counter);
		},
	);

	it('leaves an upright drawn shape without a frame, and gives words alone theirs', () => {
		expect(labelFrame(node({ shape: shape(0) }), false)).toBeUndefined();
		expect(labelFrame(node({ shape: shape(0) }), true)).toEqual({
			x: 0,
			y: 0,
			width: 96,
			height: 48,
		});
	});

	it('keeps the words of a shape on its side upright in its footprint', () => {
		const frame = labelFrame(node({ shape: shape(270) }), false)!;
		expect(frame.width).toBeCloseTo(96);
		expect(frame.height).toBeCloseTo(48);
		expect(frame.x).toBeCloseTo(0);
		expect(frame.rotation).toBeUndefined();
	});

	it('runs them along the side with autoTxRot="grav"', () => {
		const alg = { type: 'tx', params: { autoTxRot: 'grav' } };
		const frame = labelFrame(node({ shape: shape(270), alg }), false)!;
		expect(frame).toMatchObject({ rotation: 270 });
		expect(frame.width).toBeCloseTo(48);
		expect(frame.height).toBeCloseTo(96);
	});
});
