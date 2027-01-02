// Which effect DAGs one list of effects paints as written, and which need the graph of
// `effect-dag-graph.ts`.
import { drawingEffectBlend } from './effect-dag-graph';
import type { DrawingDagNode, DrawingEffectContainer } from './effect-dag-model';

/** Containers inside each other that are looked at; the graph goes no deeper either. */
const MAX_DEPTH = 16;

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
