import type { EffectPaintGraph, PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { buildEffectGraphFilterMarkup } from './effect-graph-filter';
import { registerSilhouetteDissolve } from './morph-effect-silhouette';
import { getPictureFrameLayers } from './picture-frame';
import { getSilhouetteEffects, usesSilhouetteEffects } from './silhouette-effects';
import { getComputedEffectStyle, getShapeEffectFilterDefs } from './visual-effects';

const box = { width: 200, height: 100 };
const build = (steps: unknown, output: unknown = (steps as unknown[]).length - 1, size = box) =>
	buildEffectGraphFilterMarkup('fx', { steps, output } as EffectPaintGraph, size);
const source = { kind: 'source' };
const primitives = (markup: string | undefined) =>
	[...(markup ?? '').matchAll(/<(fe\w+)/gu)].map(([, name]) => name);

describe('buildEffectGraphFilterMarkup', () => {
	it('merges the plain layers and blends the others over them', () => {
		const markup = build([
			source,
			{ kind: 'offset', input: 0, x: 4, y: 0 },
			{
				kind: 'composite',
				layers: [{ image: 1 }, { image: 0 }, { image: 1, blend: 'mult' }, { image: 0 }],
			},
		]);
		expect(primitives(markup)).toEqual([
			'feOffset',
			'feMerge',
			'feMergeNode',
			'feMergeNode',
			'feBlend',
			'feMerge',
			'feMergeNode',
			'feMergeNode',
		]);
		expect(markup).toContain('<feBlend in="g1" in2="g2m2" mode="multiply" result="g2b2"/>');
	});

	it('moves by fractions of the box, and keeps a slide direction on a turned element', () => {
		const relative = { kind: 'offset', input: 0, x: 1, y: 0, relativeX: 0.25, relativeY: -0.5 };
		expect(build([source, relative])).toContain('dx="51" dy="-50"');
		const onSlide = { kind: 'offset', input: 0, x: 10, y: 0, onSlide: true };
		expect(build([source, onSlide], 1, { ...box, rotation: 90 } as never)).toContain(
			'dx="0" dy="-10"',
		);
	});

	it('paints the output step when it is not the last one', () => {
		const steps = [source, { kind: 'blur', input: 0, deviation: 2 }];
		expect(build(steps, 0)).toContain(
			'<feMerge><feMergeNode in="SourceGraphic"/></feMerge></filter>',
		);
		expect(build(steps, 1)).not.toContain('feMerge');
	});

	it('keeps the filter region bounded for huge values', () => {
		const steps = [
			source,
			{ kind: 'offset', input: 0, x: 1e12, y: -1e12 },
			{ kind: 'grow', input: 1, radius: Number.POSITIVE_INFINITY },
			{ kind: 'offset', input: 2, x: Number.NaN, y: 1e300, relativeX: -1e300 },
		];
		const markup = build(steps);
		expect(markup).toContain('x="-100" y="-1280" width="1580" height="1480"');
		expect(markup).not.toMatch(/NaN|Infinity|undefined/u);
		// The blur alone would take the painter longer than one shape may.
		expect(build([...steps, { kind: 'blur', input: 3, deviation: 1e12 }])).toBeUndefined();
		expect(build(steps, 3, { width: Number.NaN, height: 100 })).toBeUndefined();
	});

	it('refuses malformed graphs and lets no text of one into the markup', () => {
		const hostile = '"/><script>x</script>';
		const matrix = { kind: 'matrix', input: 0, values: Array.from({ length: 20 }, () => 0) };
		for (const steps of [
			[],
			'source',
			[matrix],
			[source, { ...matrix, input: hostile }],
			[source, { ...matrix, input: 1 }],
			[source, { ...matrix, input: -1 }],
			[source, { ...matrix, values: [1] }],
			[source, { kind: hostile, input: 0 }],
			[source, { kind: 'composite', layers: [] }],
			[source, { kind: 'composite', layers: [null] }],
			[source, null],
			[source, source],
			[source, ...Array.from({ length: 500 }, () => matrix)],
			// Each grown silhouette is dozens of primitives.
			[source, ...Array.from({ length: 50 }, () => ({ kind: 'grow', input: 0, radius: 5 }))],
		]) {
			expect(build(steps)).toBeUndefined();
		}
		expect(build([source, matrix], hostile)).toBeUndefined();
		const painted = buildEffectGraphFilterMarkup(
			hostile,
			{
				steps: [
					source,
					{ ...matrix, values: matrix.values.map(() => hostile) },
					{ kind: 'composite', layers: [{ image: 1 }, { image: 0, blend: hostile }] },
				],
				output: 2,
			} as unknown as EffectPaintGraph,
			box,
		);
		expect(painted).toBeDefined();
		expect(painted).not.toContain('<script');
	});
});

describe('an element with an effect graph', () => {
	const effects: ShapeStyle = {
		shadowColor: '#FF0000',
		shadowOpacity: 0.5,
		shadowBlur: 6,
		shadowOffsetX: 4,
		shadowOffsetY: 4,
		glowColor: '#00FF00',
		glowRadius: 8,
		softEdgeRadius: 5,
		dagGrayscale: true,
		dagAlphaModFix: 40,
		dagFillOverlayBlend: 'mult',
		dagFillOverlayColor: '#0000FF',
	};
	const graph = {
		steps: [source, { kind: 'offset', input: 0, x: 4, y: 4 }],
		output: 1,
	} as EffectPaintGraph;
	const element = (style: ShapeStyle = {}, extra: Record<string, unknown> = {}) =>
		({
			type: 'shape',
			id: 'sp1',
			x: 0,
			y: 0,
			...box,
			shapeType: 'rect',
			shapeStyle: {
				fillColor: '#336699',
				fillMode: 'solid',
				...effects,
				effectDagPaint: { loaded: { ...effects }, graph },
				...style,
			},
			...extra,
		}) as unknown as PptxElement;

	it('paints the graph and none of the listed effects', () => {
		for (const shapeType of ['rect', 'roundRect', 'triangle']) {
			const shape = element({}, { shapeType });
			expect(getComputedEffectStyle(shape)).toEqual({ filter: 'url(#shape-fx-sp1)' });
			const markup = getShapeEffectFilterDefs(shape)?.filterMarkup ?? '';
			expect(markup.match(/<filter /gu)).toHaveLength(1);
			expect(primitives(markup)).toEqual(['feOffset']);
		}
		expect(usesSilhouetteEffects(element({}, { shapeType: 'triangle' }))).toBe(true);
	});

	it('paints the listed effects again once one of them is edited', () => {
		const edited = element({ glowColor: '#FF00FF' });
		expect(getSilhouetteEffects(edited)?.paintsAll).toBeUndefined();
		const fx = getComputedEffectStyle(edited);
		expect(fx.boxShadow).toContain('rgba(255, 0, 255');
		expect(fx.filter).toContain('grayscale(1)');
		expect(getShapeEffectFilterDefs(edited)?.filterMarkup).toContain('soft-edge-sp1');
	});

	it('is a filter of the unclipped box of a picture', () => {
		const picture = element({}, { type: 'picture' });
		const clip = { overflow: 'hidden', borderRadius: '8px' } as const;
		const layers = getPictureFrameLayers(picture, clip);
		expect(layers.box).toEqual({ overflow: 'visible', filter: 'url(#shape-fx-sp1)' });
		expect(layers.surface).toMatchObject(clip);
		expect(getShapeEffectFilterDefs(picture)?.filterMarkup).toContain('<filter id="shape-fx-sp1"');
		const edited = element({ shadowColor: '#0000FF' }, { type: 'picture' });
		expect(getPictureFrameLayers(edited, clip).box['filter']).toContain('drop-shadow(');
	});

	it('is a filter of a group', () => {
		const effectsOfGroup = { ...effects, effectDagPaint: { loaded: { ...effects }, graph } };
		const group = element({}, { type: 'group', children: [], groupEffectStyle: effectsOfGroup });
		expect(getComputedEffectStyle(group)).toEqual({ filter: 'url(#shape-fx-sp1)' });
		expect(getShapeEffectFilterDefs(group)?.filterMarkup).toContain('<filter id="shape-fx-sp1"');
	});

	it('is not replaced by the listed effects in a morph', () => {
		const from = element({ effectDagPaint: undefined }, { id: 'sp0', shapeType: 'triangle' });
		const to = element({}, { shapeType: 'triangle' });
		expect(registerSilhouetteDissolve(from, to)).toBe(false);
		expect(getSilhouetteEffects(to)?.paintsAll).toBe(true);
	});

	it('leaves 3-D shapes and lines with effects of their own to the list', () => {
		const solid = element({ shape3d: { bevelTopType: 'circle', bevelTopWidth: 76200 } });
		const line = element({ lineGlowColor: '#00FF00', lineGlowRadius: 4 });
		for (const shape of [solid, line]) {
			expect(getSilhouetteEffects(shape)?.paintsAll).toBeUndefined();
		}
	});
});
