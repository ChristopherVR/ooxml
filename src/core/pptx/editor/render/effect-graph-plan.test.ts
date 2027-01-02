import { describe, expect, it } from 'vitest';

import type { EffectPaintGraph } from '../../core/types/effect-dag';
import { planEffectGraph } from './effect-graph-plan';

const box = { width: 200, height: 100 };
const source = { kind: 'source' };
const plan = (steps: unknown[], size: { width: number; height: number } = box) =>
	planEffectGraph({ steps, output: steps.length - 1 } as unknown as EffectPaintGraph, size);
/** `count` steps, each of the one before it. */
const chain = (count: number, step: Record<string, unknown>) => [
	source,
	...Array.from({ length: count }, (_, input) => ({ ...step, input })),
];

describe('planEffectGraph', () => {
	it('reaches as far as the effects go on each side', () => {
		const steps = [
			source,
			{ kind: 'offset', input: 0, x: 30, y: -20 },
			{ kind: 'blur', input: 1, deviation: 10 },
			{ kind: 'grow', input: 0, radius: 5 },
			{ kind: 'composite', layers: [{ image: 2 }, { image: 3 }, { image: 0 }] },
		];
		expect(plan(steps)?.region).toEqual({ x: -105, y: -150, width: 465, height: 360 });
	});

	it('accepts few blurs and grown silhouettes, not many', () => {
		for (const step of [
			{ kind: 'blur', deviation: 1 },
			{ kind: 'grow', radius: -1 },
		]) {
			expect(plan(chain(8, step))).toBeDefined();
			expect(plan(chain(9, step))).toBeUndefined();
		}
	});

	it('counts the area and the size of a blur', () => {
		expect(plan(chain(3, { kind: 'blur', deviation: 60 }))).toBeUndefined();
		expect(plan(chain(2, { kind: 'blur', deviation: 20 }))).toBeDefined();
		const large = { width: 4000, height: 3000 };
		expect(plan(chain(2, { kind: 'blur', deviation: 20 }), large)).toBeUndefined();
	});

	it('counts an image again for every step that reads it', () => {
		const glow = { kind: 'grow', radius: 5 };
		const beside = Array.from({ length: 3 }, () => ({ ...glow, input: 0 }));
		const layers = [1, 2, 3, 0].map((image) => ({ image }));
		expect(plan([source, ...beside, { kind: 'composite', layers }])).toBeDefined();
		expect(plan(chain(3, glow))).toBeUndefined();
	});

	it('limits how many images are read', () => {
		const wide = (count: number, blend?: string) => [
			source,
			{ kind: 'composite', layers: Array.from({ length: count }, () => ({ image: 0, blend })) },
		];
		expect(plan(wide(200))).toBeDefined();
		expect(plan(wide(201))).toBeUndefined();
		expect(plan(wide(150, 'mult'), { width: 1280, height: 720 })).toBeUndefined();
	});

	it('needs a size, and takes an empty or a negative one as a pixel', () => {
		const steps = chain(1, { kind: 'blur', deviation: 1 });
		expect(plan(steps, { width: Number.NaN, height: 5 })).toBeUndefined();
		expect(plan(steps, { width: 5, height: Number.POSITIVE_INFINITY })).toBeUndefined();
		expect(plan(steps, { width: 0, height: -5 })?.region).toMatchObject({
			width: 207,
			height: 207,
		});
	});
});
