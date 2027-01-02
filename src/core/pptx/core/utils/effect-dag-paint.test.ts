import { describe, expect, it } from 'vitest';

import type { EffectPaintGraph, ShapeStyle } from '../types';
import { effectDagAsLoaded, effectFieldsOf, effectPaintGraphOf } from './effect-dag-paint';

const graph: EffectPaintGraph = { steps: [{ kind: 'source' }], output: 0 };
function loaded(): ShapeStyle {
	const style: ShapeStyle = {
		fillColor: '#3366CC',
		shadowColor: '#FF0000',
		shadowBlur: 4,
		dagDuotone: { color1: '#000000', color2: '#FFFFFF' },
		outerShadowXml: {},
	};
	return { ...style, effectDagPaint: { loaded: effectFieldsOf(style), graph } };
}

describe('the effect graph of a style', () => {
	it('compares the effects, not their source nodes or other formatting', () => {
		expect(Object.keys(effectFieldsOf(loaded()))).toEqual([
			'shadowColor',
			'shadowBlur',
			'dagDuotone',
		]);
		expect(effectPaintGraphOf({ ...loaded(), fillColor: '#000000', strokeWidth: 3 })).toBe(graph);
		expect(effectPaintGraphOf(structuredClone(loaded()))).toEqual(graph);
	});

	it('is retired by an edited, added or removed effect, and back after undo', () => {
		const style = loaded();
		const edits: Partial<ShapeStyle>[] = [
			{ shadowColor: '#00FF00' },
			{ glowColor: '#00FF00', glowRadius: 5 },
			{ softEdgeRadius: 3 },
			{ shadowColor: undefined },
			{ effectListXml: {} },
			{ dagDuotone: { color1: '#111111', color2: '#FFFFFF' } },
		];
		for (const edit of edits) {
			expect(effectPaintGraphOf({ ...style, ...edit })).toBeUndefined();
			expect(effectDagAsLoaded({ ...style, ...edit })).toBe(false);
		}
		expect(effectPaintGraphOf({ ...style, glowColor: undefined })).toBe(graph);
	});

	it('is absent without a DAG', () => {
		expect(effectPaintGraphOf(undefined)).toBeUndefined();
		expect(effectPaintGraphOf({ shadowColor: '#FF0000' })).toBeUndefined();
		expect(effectDagAsLoaded({})).toBe(false);
	});
});
