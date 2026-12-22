/**
 * One item, one text. Many definitions present an item twice: once on the shape that is drawn
 * and once on an undrawn (`hideGeom`) node that only places the words ("Basic Pyramid"'s `level`
 * and `levelTx`, "Grouped List"'s `aNode` and `textNode`). The drawings Office saves for them hold
 * a single shape whose `dsp:txXfrm` is the undrawn node's box, so the same fold happens here.
 * `move-with-merge.ts` does it for the nodes that name their shape through `moveWith`; this covers
 * the nodes that do not, and gives both the text box.
 */
import type { RenderedRectNode } from '../layout/smartart-layout-types';
import type { RenderedEngineNode } from './engine-fonts';
import type { EngineNode } from './engine-node';
import { sourceIdsOf } from './move-with-merge';

const PX_PER_PT = 96 / 72;

/** Every point `entry` shows text for, folded ones included. */
const idsOf = (entry: RenderedEngineNode): string[] => [
	...new Set([...sourceIdsOf(entry.node), ...(entry.mergedIds ?? [])]),
];

/** The box `node`'s words keep upright in: not its shape's when that is stood on its side. */
function uprightFrame(node: EngineNode): RenderedRectNode['textFrame'] {
	const { box } = node;
	const quarter = (node.shape?.rot ?? 0) / 90;
	if (!box || (node.alg.params.autoTxRot ?? 'upr') !== 'upr') return undefined;
	if (!Number.isInteger(quarter) || Math.abs(quarter) % 2 !== 1) return undefined;
	return frameOf(node);
}

function frameOf({ box }: EngineNode): RenderedRectNode['textFrame'] {
	return (
		box && {
			x: box.x * PX_PER_PT,
			y: box.y * PX_PER_PT,
			width: box.w * PX_PER_PT,
			height: box.h * PX_PER_PT,
		}
	);
}

/** Fold every undrawn text node into the drawn shape of the same item, and set the text boxes. */
export function foldTextCarriers(collected: readonly RenderedEngineNode[]): RenderedEngineNode[] {
	const carriers = collected.filter(
		({ node, rendered }) => node.shape?.hideGeom && rendered.literalText === undefined,
	);
	const folded = new Set<RenderedEngineNode>();
	for (const carrier of carriers) {
		const ids = idsOf(carrier);
		if (ids.length === 0) continue;
		const target = collected.find((entry) => {
			if (entry.node.shape?.hideGeom || entry.rendered.picturePlaceholder) return false;
			const own = idsOf(entry);
			return own[0] === ids[0] && own.every((id) => ids.includes(id));
		});
		if (!target) continue;
		folded.add(carrier);
		// A shape that lays out its own words keeps them; so does one that already has a text node.
		if (target.textNode || target.node.alg.type === 'tx' || carrier.node.alg.type !== 'tx')
			continue;
		const extra = ids.filter((id) => !idsOf(target).includes(id));
		target.textNode = carrier.node;
		target.textSource = carrier.node;
		if (extra.length > 0) {
			target.mergedIds = [...(target.mergedIds ?? []), ...extra];
			target.rendered.foldedNodeIds = [...(target.rendered.foldedNodeIds ?? []), ...extra];
		}
	}
	const kept = collected.filter((entry) => !folded.has(entry));
	for (const { node, rendered, textNode } of kept) {
		if (rendered.rotation && textNode) continue;
		const frame = textNode ? frameOf(textNode) : uprightFrame(node);
		if (frame) rendered.textFrame = frame;
		if (textNode) {
			const { txAnchorVert } = textNode.alg.params;
			if (txAnchorVert === 't' || txAnchorVert === 'b') rendered.textVerticalAnchor = txAnchorVert;
		}
	}
	return kept;
}
