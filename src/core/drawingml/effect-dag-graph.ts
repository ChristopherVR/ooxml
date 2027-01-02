// The effect DAG (`a:effectDag`, ECMA-376 Part 1, 20.1.8.25) as an ordered list of image steps a
// painter runs one after the other: each step names the earlier steps it reads, so there are no
// cycles. The work is bounded whatever the file holds (`drawingEffectDagGraph` gives up instead).
//
// An effect applies to its input and the input stays part of the result: in `sib` "each effect is
// separately applied to the parent object", in `tree` "to the result of the previous effect"
// (20.1.10.24). Siblings that keep the same input as their middle share one copy of it, with the
// shadows and glows of all of them below and the inner shadows and overlays above: painted
// literally, a translucent shape would be drawn once per sibling, and the last sibling's copy would
// hide the inner shadow of the first.
import type { DrawingDagColorOp, DrawingDagNode, DrawingEffectContainer } from './effect-dag-model';
import type { DrawingEffectFields } from './effect-read';
import type { DrawingColor } from './types';

/** `ST_BlendMode` (20.1.10.11). */
export type DrawingEffectBlend = 'over' | 'mult' | 'screen' | 'darken' | 'lighten';

/** One image of a composite, and how it is laid over the ones before it. */
export interface DrawingEffectGraphLayer {
	image: number;
	blend: DrawingEffectBlend;
}

/** One step. `input`, `mask` and `image` are the indexes of earlier steps. */
export type DrawingEffectGraphNode<N = unknown> =
	/** The shape as painted: fill, line and text. Always step 0. */
	| { kind: 'source' }
	/** A list effect: only its own layer for a shadow, glow or overlay, else the changed image. */
	| { kind: 'effect'; input: number; effect: DrawingEffectFields; source?: N }
	| { kind: 'colorOp'; input: number; op: DrawingDagColorOp<N> }
	| { kind: 'alpha'; input: number; amount: number }
	/** The input, its alpha multiplied by the alpha of `mask`. */
	| { kind: 'alphaMask'; input: number; mask: number }
	/** One colour in the input's alpha. */
	| { kind: 'fill'; input: number; color: DrawingColor; source?: N }
	/** A move by a length plus fractions of the shape's box. */
	| {
			kind: 'offset';
			input: number;
			xEmu: number;
			yEmu: number;
			relativeX: number;
			relativeY: number;
	  }
	/** Layers from the bottom up. */
	| { kind: 'composite'; layers: DrawingEffectGraphLayer[] };

export interface DrawingEffectGraph<N = unknown> {
	nodes: DrawingEffectGraphNode<N>[];
	/** The step that is the finished picture. */
	output: number;
	/** What the steps leave out or simplify, once each. */
	approximations: string[];
}

/** Containers inside each other, and steps plus composited layers, that one graph may have. */
const MAX_DEPTH = 16;
const MAX_WORK = 128;

const BLENDS: ReadonlySet<string> = new Set(['over', 'mult', 'screen', 'darken', 'lighten']);
/** An unknown mode is `over`, as in the one-paint interpretation. */
export const drawingEffectBlend = (value: string | undefined): DrawingEffectBlend =>
	value !== undefined && BLENDS.has(value) ? (value as DrawingEffectBlend) : 'over';

/** Colour operations without a step: they need per-pixel tests or paint outside the shape. */
const UNPAINTED_OPS: ReadonlySet<string> = new Set(['colorChange', 'alphaInverse', 'alphaOutset']);

class EffectGraphLimit extends Error {}

/** A result: the image an effect applied to, with what lies below and above it. */
interface Output {
	under: DrawingEffectGraphLayer[];
	base: DrawingEffectGraphLayer;
	over: DrawingEffectGraphLayer[];
}

const plain = (image: number): Output => ({
	under: [],
	base: { image, blend: 'over' },
	over: [],
});

const isConstantAlpha = (node: DrawingDagNode) =>
	node.kind === 'alphaModFix' || node.kind === 'alphaReplace';

/** Whether a node only recolours or fades the picture, or is the shape itself. */
const isPlainStep = (node: DrawingDagNode, depth: number): boolean =>
	node.kind === 'colorOp' ||
	node.kind === 'unsupported' ||
	isConstantAlpha(node) ||
	(node.kind === 'reference' && node.ref === 'fillLine') ||
	(node.kind === 'container' &&
		depth < MAX_DEPTH &&
		node.children.every((child) => isPlainStep(child, depth + 1)));

/**
 * Whether one effect list cannot paint the DAG as written but the graph can: several effects, each
 * of its own (`sib`) or of the one before it (`tree`), a blend, an offset, a solid `a:fill`, a
 * reference to a container or an alpha mask. One effect, and containers that only hold colour and
 * alpha operations, stay with the one-paint interpretation.
 */
export function drawingEffectDagNeedsGraph<N>(dag: DrawingEffectContainer<N>, depth = 0): boolean {
	// Deeper than the graph goes: the caller learns that from `drawingEffectDagGraph`.
	if (depth > MAX_DEPTH) return true;
	const nested = (container: DrawingEffectContainer<N>) =>
		drawingEffectDagNeedsGraph(container, depth + 1);
	return dag.children.some((node, index) => {
		// A list paints an effect of the shape itself, recoloured with it afterwards.
		const alone = dag.type === 'tree' ? index === 0 : dag.children.length === 1;
		const first = index === 1 && dag.type === 'tree' && dag.children[0]?.kind === 'reference';
		if (!alone && !first && !isPlainStep(node, depth)) return true;
		switch (node.kind) {
			case 'container':
				return nested(node);
			case 'blend':
				return (
					node.container !== undefined &&
					(drawingEffectBlend(node.blend) !== 'over' || nested(node.container))
				);
			case 'alphaMod':
				return node.container?.children.some((child) => !isConstantAlpha(child)) ?? false;
			case 'relativeOffset':
				return node.tx !== 0 || node.ty !== 0;
			case 'transform':
				return node.offsetXEmu !== 0 || node.offsetYEmu !== 0;
			case 'fill':
				return node.color !== undefined;
			case 'reference':
				return node.ref !== '' && node.ref !== 'fillLine';
			default:
				return false;
		}
	});
}

/** The steps that paint `dag`, or `undefined` when they would be more than a painter should run. */
export function drawingEffectDagGraph<N>(
	dag: DrawingEffectContainer<N>,
): DrawingEffectGraph<N> | undefined {
	try {
		return buildGraph(dag);
	} catch (error) {
		if (error instanceof EffectGraphLimit) return undefined;
		throw error;
	}
}

function buildGraph<N>(dag: DrawingEffectContainer<N>): DrawingEffectGraph<N> {
	const nodes: DrawingEffectGraphNode<N>[] = [{ kind: 'source' }];
	const approximations = new Set<string>();
	/** The results of the named containers that are complete, for `a:effect`. */
	const named = new Map<string, Output>();
	let work = 0;
	const spend = (amount: number) => {
		work += amount;
		if (work > MAX_WORK) throw new EffectGraphLimit();
	};
	const add = (node: DrawingEffectGraphNode<N>): number => {
		spend(1);
		return nodes.push(node) - 1;
	};
	const composite = (layers: DrawingEffectGraphLayer[]): number => {
		const [only] = layers;
		if (only && layers.length === 1) return only.image;
		spend(layers.length);
		return add({ kind: 'composite', layers });
	};
	const layersOf = ({ under, base, over }: Output) => [...under, base, ...over];
	const grouped = (layers: DrawingEffectGraphLayer[], blend: DrawingEffectBlend) =>
		blend === 'over' || layers.length === 0 ? layers : [{ image: composite(layers), blend }];
	const blends = (layers: DrawingEffectGraphLayer[]) =>
		layers.some((layer) => layer.blend !== 'over');
	/** `top` laid over `below` with `blend`. A blend inside `top` does not reach `below`. */
	const stack = (below: Output | undefined, top: Output, blend: DrawingEffectBlend): Output => {
		spend(1 + top.under.length + top.over.length + (below ? below.under.length : 0));
		if (!below) return { ...top, over: grouped(top.over, blend) };
		if (below.base.image === top.base.image) {
			const under = blends(top.under)
				? [{ image: composite(top.under), blend: 'over' as const }]
				: top.under;
			return {
				under: [...below.under, ...grouped(under, blend)],
				base: below.base,
				over: [...below.over, ...grouped(top.over, blend)],
			};
		}
		if (blend !== 'over')
			return {
				under: layersOf(below),
				base: { image: composite(layersOf(top)), blend },
				over: [],
			};
		const own = [...top.under, top.base];
		return blends(own)
			? {
					under: layersOf(below),
					base: { image: composite(own), blend: 'over' },
					over: top.over,
				}
			: { ...top, under: [...layersOf(below), ...top.under] };
	};

	const container = (own: DrawingEffectContainer<N>, input: number, depth: number): Output => {
		if (depth > MAX_DEPTH) throw new EffectGraphLimit();
		spend(1);
		let result: Output | undefined;
		for (const child of own.children) {
			const image = own.type === 'tree' && result ? composite(layersOf(result)) : input;
			const output = apply(child, image, depth);
			if (!output) continue;
			const blend = child.kind === 'blend' ? drawingEffectBlend(child.blend) : 'over';
			if (own.type === 'sib') result = stack(result, output, blend);
			// A blend in a chain is laid over what the chain has so far.
			else result = child.kind === 'blend' ? stack(plain(image), output, blend) : output;
		}
		result ??= plain(input);
		if (own.name) named.set(own.name, result);
		return result;
	};

	/** What `node` makes of `input`; `undefined` when it adds nothing. */
	const apply = (node: DrawingDagNode<N>, input: number, depth: number): Output | undefined => {
		spend(1);
		const source: { source?: N } =
			'source' in node && node.source !== undefined ? { source: node.source } : {};
		switch (node.kind) {
			case 'container':
				return container(node, input, depth + 1);
			case 'blend':
				return node.container && container(node.container, input, depth + 1);
			case 'effect': {
				const { effect } = node;
				if (effect.kind === 'reflection' || effect.kind === 'presetShadow') {
					approximations.add(
						effect.kind === 'reflection'
							? 'reflection painted outside the graph'
							: 'presetShadow not applied',
					);
					return plain(input);
				}
				if (
					effect.kind === 'outerShadow' &&
					[effect.scaleX ?? 1e5, effect.scaleY ?? 1e5].some((scale) => scale !== 1e5)
				)
					approximations.add('outerShadow scale not applied');
				if (effect.kind === 'outerShadow' && (effect.skewXAngle || effect.skewYAngle))
					approximations.add('outerShadow skew not applied');
				const image = add({ kind: 'effect', input, effect, ...source });
				if (effect.kind === 'softEdge' || effect.kind === 'blur') return plain(image);
				if (effect.kind === 'outerShadow' || effect.kind === 'glow')
					return { ...plain(input), under: [{ image, blend: 'over' }] };
				const blend = effect.kind === 'fillOverlay' ? drawingEffectBlend(effect.blend) : 'over';
				return { ...plain(input), over: [{ image, blend }] };
			}
			case 'colorOp':
				if (UNPAINTED_OPS.has(node.op.kind)) {
					approximations.add(`${node.op.kind} not applied`);
					return undefined;
				}
				return plain(add({ kind: 'colorOp', input, op: node.op }));
			case 'alphaModFix':
				return plain(add({ kind: 'alpha', input, amount: node.amount }));
			case 'alphaReplace':
				// As in the one-paint interpretation: the alpha of an opaque shape.
				return plain(add({ kind: 'alpha', input, amount: node.alpha }));
			case 'alphaMod': {
				if (!node.container) return plain(input);
				const mask = composite(layersOf(container(node.container, input, depth + 1)));
				return plain(add({ kind: 'alphaMask', input, mask }));
			}
			case 'fill':
				if (node.color) return plain(add({ kind: 'fill', input, color: node.color, ...source }));
				approximations.add('fill effect not applied');
				return undefined;
			case 'relativeOffset':
				return plain(
					add({ kind: 'offset', input, xEmu: 0, yEmu: 0, relativeX: node.tx, relativeY: node.ty }),
				);
			case 'transform': {
				if (node.scaleX !== 1 || node.scaleY !== 1) approximations.add('xfrm scale not applied');
				if (node.skewX !== 0 || node.skewY !== 0) approximations.add('xfrm skew not applied');
				const [xEmu, yEmu] = [node.offsetXEmu, node.offsetYEmu];
				return plain(add({ kind: 'offset', input, xEmu, yEmu, relativeX: 0, relativeY: 0 }));
			}
			case 'reference':
				// The picture of a shape is one image, so its parts cannot be told apart.
				if (['fill', 'line', 'children'].includes(node.ref))
					approximations.add(`reference to ${node.ref} painted as the whole shape`);
				else if (node.ref !== 'fillLine') {
					const output = named.get(node.ref);
					// Later and enclosing containers have no result yet, so no reference is circular.
					if (!output) approximations.add('effect reference not resolved');
					return output;
				}
				return plain(0);
			case 'unsupported':
				approximations.add(`unsupported ${node.name}`);
				return undefined;
		}
	};

	const output = composite(layersOf(container(dag, 0, 0)));
	return { nodes, output, approximations: [...approximations] };
}
