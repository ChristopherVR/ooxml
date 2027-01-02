import { describe, expect, it } from 'vitest';

import { parseXml } from '../xml/index';
import { readDrawingEffectContainer } from './effect-dag';
import { drawingEffectDagGraph } from './effect-dag-graph';
import { drawingEffectDagNeedsGraph } from './effect-dag-needs-graph';
import { DOM_DRAWING_VIEW } from './node-view';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const TREE = 'type="tree"';
const dag = (body: string, attributes = '') =>
	readDrawingEffectContainer(
		DOM_DRAWING_VIEW,
		parseXml(`<a:effectDag xmlns:a="${A}" ${attributes}>${body}</a:effectDag>`).documentElement,
	)!;
const graph = (body: string, attributes = '') => drawingEffectDagGraph(dag(body, attributes));
const kinds = (body: string, attributes = '') =>
	graph(body, attributes)?.nodes.map(({ kind }) => kind);
/** The layers of the finished picture as `image` or `image blend`. */
const layers = (body: string, attributes = '') => {
	const result = graph(body, attributes);
	const last = result?.nodes[result.output];
	return last?.kind === 'composite'
		? last.layers.map(({ image, blend }) => (blend === 'over' ? `${image}` : `${image} ${blend}`))
		: undefined;
};

const shadow = '<a:outerShdw dist="9525"><a:srgbClr val="FF0000"/></a:outerShdw>';
const glow = '<a:glow rad="9525"><a:srgbClr val="00FF00"/></a:glow>';
const inner = '<a:innerShdw dist="9525"><a:srgbClr val="0000FF"/></a:innerShdw>';
const shape = '<a:effect ref="fillLine"/>';
const blend = (mode: string, body: string) =>
	`<a:blend blend="${mode}"><a:cont>${body}</a:cont></a:blend>`;

describe('drawingEffectDagGraph', () => {
	it('gives siblings the same input and paints the shape once between them', () => {
		const result = graph(inner + shadow + glow);
		expect(result?.nodes.slice(1, 4)).toMatchObject([
			{ kind: 'effect', input: 0, effect: { kind: 'innerShadow' } },
			{ kind: 'effect', input: 0, effect: { kind: 'outerShadow' } },
			{ kind: 'effect', input: 0, effect: { kind: 'glow' } },
		]);
		expect(layers(inner + shadow + glow)).toEqual(['2', '3', '0', '1']);
		expect(result?.approximations).toEqual([]);
	});

	it('gives each effect of a chain the result of the one before it', () => {
		const result = graph(shadow + glow, TREE);
		expect(result?.nodes).toMatchObject([
			{ kind: 'source' },
			{ kind: 'effect', input: 0 },
			{ kind: 'composite', layers: [{ image: 1 }, { image: 0 }] },
			{ kind: 'effect', input: 2 },
			{ kind: 'composite', layers: [{ image: 3 }, { image: 2 }] },
		]);
		expect(result?.output).toBe(4);
	});

	it('blends one effect of an a:blend with what lies below it', () => {
		expect(layers(shadow + blend('mult', glow))).toEqual(['1', '2 mult', '0']);
		expect(layers(blend('screen', '<a:grayscl/>'), TREE)).toEqual(['0', '1 screen']);
		expect(layers(shadow + blend('over', glow))).toEqual(['1', '2', '0']);
		expect(layers(shadow + blend('dodge', glow))).toEqual(['1', '2', '0']);
	});

	it('blends the effects of an a:blend with each other, and lays the result over the rest', () => {
		// The shadow lies at the bottom of the container, so it has nothing to multiply with.
		const two = graph(shadow + blend('mult', glow + inner));
		expect(layers(shadow + blend('mult', glow + inner))?.filter((l) => l.includes('mult'))).toEqual(
			['3 mult'],
		);
		expect(two?.approximations).toEqual([]);
		const chain = graph(
			`<a:blend blend="mult"><a:cont ${TREE}>${shadow}<a:grayscl/></a:cont></a:blend>`,
		);
		expect(
			chain?.nodes.some(
				(node) => node.kind === 'composite' && node.layers.some((l) => l.blend === 'mult'),
			),
		).toBe(true);
	});

	it('replaces a faded alpha, and says where it only multiplies', () => {
		const amounts = (body: string) =>
			graph(body, TREE)?.nodes.flatMap((node) => (node.kind === 'alpha' ? [node.amount] : []));
		const faded = '<a:alphaModFix amt="40000"/><a:grayscl/><a:alphaRepl a="50000"/>';
		expect(amounts(faded)).toEqual([0.4, 1.25]);
		expect(graph(faded, TREE)?.approximations).toEqual([]);
		for (const body of [
			'<a:softEdge rad="9525"/><a:alphaRepl a="50000"/>',
			'<a:alphaModFix amt="0"/><a:alphaRepl a="50000"/>',
		]) {
			expect(amounts(body)?.at(-1)).toBe(0.5);
			expect(graph(body, TREE)?.approximations).toEqual(['alphaRepl multiplies the alpha']);
		}
	});

	it('moves by lengths and by fractions of the box', () => {
		const moved = graph(
			`<a:xfrm tx="12700" ty="-9525"/><a:relOff tx="25000" ty="-50000"/>${shape}`,
		);
		expect(moved?.nodes.slice(1, 3)).toEqual([
			{ kind: 'offset', input: 0, xEmu: 12700, yEmu: -9525, relativeX: 0, relativeY: 0 },
			{ kind: 'offset', input: 0, xEmu: 0, yEmu: 0, relativeX: 0.25, relativeY: -0.5 },
		]);
		expect(graph('<a:xfrm sx="50000" kx="60000" tx="9525"/>')?.approximations).toEqual([
			'xfrm scale not applied',
			'xfrm skew not applied',
		]);
	});

	it('masks with the alpha of an a:alphaMod container', () => {
		expect(kinds('<a:alphaMod><a:cont><a:softEdge rad="9525"/></a:cont></a:alphaMod>')).toEqual([
			'source',
			'effect',
			'alphaMask',
		]);
	});

	it('resolves references to containers that are complete, so none is circular', () => {
		const named = graph(
			`<a:cont name="a">${shadow}</a:cont><a:cont ${TREE}><a:effect ref="a"/></a:cont>`,
		);
		expect(named?.approximations).toEqual([]);
		for (const body of [
			`<a:cont name="a"><a:effect ref="a"/>${shadow}</a:cont>`,
			`<a:effect ref="b"/><a:cont name="b">${shadow}</a:cont>`,
			'<a:effect ref="__proto__"/>',
		]) {
			expect(graph(body)?.approximations).toEqual(['effect reference not resolved']);
		}
		expect(graph('<a:effect ref="line"/>')?.approximations).toEqual([
			'reference to line painted as the whole shape',
		]);
	});

	it('gives up on more work or depth than a painter should run', () => {
		expect(graph(shadow.repeat(5000))).toBeUndefined();
		expect(graph(`${'<a:cont>'.repeat(60)}${shadow}${'</a:cont>'.repeat(60)}`)).toBeUndefined();
		// Each container holds the one before it twice.
		const doubled = Array.from(
			{ length: 40 },
			(_, i) => `<a:cont name="n${i + 1}">${`<a:effect ref="n${i}"/>`.repeat(2)}</a:cont>`,
		);
		expect(graph(`<a:cont name="n0">${shadow}</a:cont>${doubled.join('')}`)).toBeUndefined();
	});
});

describe('drawingEffectDagNeedsGraph', () => {
	it.each([
		['one effect', shadow, ''],
		['one effect, recoloured and faded after it', `${shadow}<a:grayscl/><a:alphaModFix/>`, TREE],
		['one effect of a reference to the shape', shape + shadow, TREE],
		[
			'colour operations in containers',
			'<a:cont><a:grayscl/></a:cont><a:cont><a:lum/></a:cont>',
			'',
		],
		['an over blend of one effect', blend('over', glow), ''],
		['a constant alpha mask', '<a:alphaMod><a:cont><a:alphaModFix/></a:cont></a:alphaMod>', ''],
		['an offset of nothing', '<a:relOff/>', ''],
		['a scale, which the graph cannot paint', '<a:xfrm sx="5"/>', ''],
	])('leaves %s to the one list of effects', (_name, body, attributes) => {
		expect(drawingEffectDagNeedsGraph(dag(body, attributes))).toBe(false);
	});

	it.each([
		['sibling effects', shadow + glow, ''],
		['an effect of an effect', shadow + glow, TREE],
		['an effect of a recoloured shape', `<a:grayscl/>${shadow}`, TREE],
		['a blend', blend('mult', glow), ''],
		['an offset', '<a:xfrm tx="5"/>', ''],
		['a relative offset', '<a:relOff ty="5"/>', ''],
		['a solid fill', '<a:fill><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:fill>', ''],
	])('takes %s', (_name, body, attributes) => {
		expect(drawingEffectDagNeedsGraph(dag(body, attributes))).toBe(true);
	});
});
