import { describe, expect, it } from 'vitest';

import { parseXml } from '../xml/index';
import { interpretDrawingEffectDag, readDrawingEffectContainer } from './effect-dag';
import { DOM_DRAWING_VIEW } from './node-view';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const dag = (body: string, attributes = '') =>
	readDrawingEffectContainer(
		DOM_DRAWING_VIEW,
		parseXml(`<a:effectDag xmlns:a="${A}" ${attributes}>${body}</a:effectDag>`).documentElement,
	)!;

describe('readDrawingEffectContainer', () => {
	it('types containers, list effects and colour operations with schema defaults', () => {
		const graph = dag(
			`<a:cont type="tree" name="inner"><a:grayscl/><a:outerShdw blurRad="38100"><a:srgbClr val="000000"/></a:outerShdw></a:cont>
			<a:alphaModFix/><a:lum bright="20000"/><a:hsl hue="5400000" sat="-50000"/><a:xfrm sx="50000" tx="12700"/>
			<a:clrChange useA="0"><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom><a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>
			<a:duotone><a:prstClr val="black"/><a:srgbClr val="D9C3A5"/></a:duotone><a:effect ref="fillLine"/><a:foo/>`,
			'type="sib"',
		);
		expect(graph.type).toBe('sib');
		const [inner, alpha, lum, hsl, xfrm, change, duotone, reference, unknown] = graph.children;
		expect(inner).toMatchObject({ kind: 'container', type: 'tree', name: 'inner' });
		expect(inner?.kind === 'container' && inner.children.map((child) => child.kind)).toEqual([
			'colorOp',
			'effect',
		]);
		expect(alpha).toEqual({ kind: 'alphaModFix', amount: 1 });
		expect(lum).toMatchObject({ op: { kind: 'luminance', brightness: 0.2, contrast: 0 } });
		expect(hsl).toMatchObject({ op: { kind: 'hsl', hue: 90, saturation: -0.5, luminance: 0 } });
		expect(xfrm).toMatchObject({ kind: 'transform', scaleX: 0.5, scaleY: 1, offsetXEmu: 12700 });
		expect(change).toMatchObject({
			op: { kind: 'colorChange', useAlpha: false, from: { value: 'FFFFFF' } },
		});
		expect(
			duotone?.kind === 'colorOp' && duotone.op.kind === 'duotone' && duotone.op.colors,
		).toHaveLength(2);
		expect(reference).toEqual({ kind: 'reference', ref: 'fillLine' });
		expect(unknown).toEqual({ kind: 'unsupported', name: 'foo' });
	});
});

describe('interpretDrawingEffectDag', () => {
	it('collects effects and colour operations along nested containers in order', () => {
		const paint = interpretDrawingEffectDag(
			dag(
				`<a:cont type="tree"><a:glow rad="63500"><a:schemeClr val="accent1"/></a:glow>
					<a:cont><a:softEdge rad="12700"/></a:cont></a:cont><a:tint hue="1200000" amt="40000"/>`,
				'type="tree"',
			),
		);
		expect(paint.effects.map(({ effect }) => effect.kind)).toEqual(['glow', 'softEdge']);
		expect(paint.colorOps).toMatchObject([{ kind: 'tint', hue: 20, amount: 0.4 }]);
		expect(paint.opacity).toBe(1);
		expect(paint.approximations).toEqual([]);
	});

	it('multiplies alpha, reduces alphaMod to its container alpha and paints blend containers', () => {
		const paint = interpretDrawingEffectDag(
			dag(
				`<a:alphaModFix amt="50000"/><a:alphaMod><a:cont><a:alphaModFix amt="50000"/><a:glow rad="1"/></a:cont></a:alphaMod>
				<a:blend blend="mult"><a:cont><a:blur rad="25400"/></a:cont></a:blend>`,
				'type="tree"',
			),
		);
		expect(paint.opacity).toBeCloseTo(0.25);
		expect(paint.effects.map(({ effect }) => effect.kind)).toEqual(['blur']);
		expect(paint.blend).toBe('mult');
		expect(paint.approximations).toEqual([
			'alphaMod reduced to its container alpha',
			'blend mult painted as over',
		]);
	});

	it('names a bounded number of unknown members', () => {
		const members = Array.from({ length: 500 }, (_, i) => `<a:z${i}/>`).join('');
		expect(interpretDrawingEffectDag(dag(members)).approximations).toHaveLength(32);
	});

	it('lets alphaRepl replace the alpha and names each approximation once', () => {
		const paint = interpretDrawingEffectDag(
			dag(
				`<a:alphaModFix amt="20000"/><a:alphaRepl a="70000"/><a:relOff tx="10000" ty="-5000"/>
				<a:relOff tx="1"/><a:fill><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:fill><a:effect ref="x"/><a:bar/>`,
			),
		);
		expect(paint.opacity).toBeCloseTo(0.7);
		expect(paint.offset).toEqual({ tx: 0.1, ty: -0.05 });
		expect(paint.fill).toMatchObject({
			color: { kind: 'srgb', value: 'FF0000', transforms: [] },
		});
		expect(paint.approximations).toEqual([
			'sibling outputs composited as one paint',
			'relOff reported, not applied',
			'effect references not applied',
			'unsupported bar',
		]);
	});

	it('collects clrChange from clrFrom to clrTo without approximations', () => {
		const paint = interpretDrawingEffectDag(
			dag(
				`<a:clrChange useA="0"><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom><a:clrTo><a:srgbClr val="000000"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>
				<a:cont type="tree"><a:clrChange><a:clrFrom><a:schemeClr val="accent1"/></a:clrFrom><a:clrTo><a:prstClr val="red"/></a:clrTo></a:clrChange></a:cont>`,
				'type="tree"',
			),
		);
		expect(paint.colorOps).toHaveLength(2);
		expect(paint.colorOps[0]).toMatchObject({
			kind: 'colorChange',
			useAlpha: false,
			from: { kind: 'srgb', value: 'FFFFFF', transforms: [] },
			to: { kind: 'srgb', value: '000000', transforms: [{ name: 'alpha', value: '0' }] },
		});
		expect(paint.colorOps[0]?.source).toBeDefined();
		expect(paint.colorOps[1]).toMatchObject({
			kind: 'colorChange',
			useAlpha: true,
			from: { kind: 'scheme', value: 'accent1', transforms: [] },
			to: { kind: 'preset', value: 'red', transforms: [] },
		});
		expect(paint.approximations).toEqual([]);
	});

	it('collects alphaBiLevel, alphaCeiling, alphaFloor and alphaInv in order without approximations', () => {
		const paint = interpretDrawingEffectDag(
			dag(
				`<a:alphaBiLevel thresh="25000"/><a:alphaBiLevel thresh="75%"/><a:alphaBiLevel/><a:alphaCeiling/><a:alphaFloor/>
				<a:alphaInv/><a:alphaInv><a:schemeClr val="accent2"/></a:alphaInv>`,
				'type="tree"',
			),
		);
		expect(paint.colorOps).toMatchObject([
			{ kind: 'alphaBiLevel', threshold: 0.25 },
			{ kind: 'alphaBiLevel', threshold: 0.75 },
			{ kind: 'alphaBiLevel', threshold: 0.5 },
			{ kind: 'alphaCeiling' },
			{ kind: 'alphaFloor' },
			{ kind: 'alphaInverse' },
			{ kind: 'alphaInverse', color: { kind: 'scheme', value: 'accent2', transforms: [] } },
		]);
		const emptyAlphaInv = paint.colorOps[5];
		expect(
			emptyAlphaInv?.kind === 'alphaInverse' ? emptyAlphaInv.color : 'unexpected',
		).toBeUndefined();
		for (const op of paint.colorOps) {
			expect(op.source).toBeDefined();
		}
		expect(paint.approximations).toEqual([]);
	});

	it('extracts solid colour from a:fill and reports non-solid fills as approximations', () => {
		const solid = interpretDrawingEffectDag(
			dag(
				`<a:fill><a:solidFill><a:srgbClr val="112233"/></a:solidFill></a:fill>
				<a:cont type="tree"><a:fill><a:solidFill><a:schemeClr val="accent1"><a:alpha val="50000"/></a:schemeClr></a:solidFill></a:fill></a:cont>`,
				'type="tree"',
			),
		);
		expect(solid.fill).toMatchObject({
			color: {
				kind: 'scheme',
				value: 'accent1',
				transforms: [{ name: 'alpha', value: '50000' }],
			},
		});
		expect(solid.fill?.source).toBeDefined();
		expect(solid.approximations).toEqual([]);

		for (const body of [
			'<a:fill/>',
			'<a:fill><a:noFill/></a:fill>',
			'<a:fill><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs></a:gsLst></a:gradFill></a:fill>',
		]) {
			const nonSolid = interpretDrawingEffectDag(dag(body, 'type="tree"'));
			expect(nonSolid.fill).toBeUndefined();
			expect(nonSolid.approximations).toEqual(['fill effect not applied']);
		}
	});
});
