/**
 * One item, one text. Many definitions present an item twice: once on the shape that is drawn
 * and once on an undrawn (`hideGeom`) node that only places the words ("Basic Pyramid"'s `level`
 * and `levelTx`, "Grouped List"'s `aNode` and `textNode`). The drawings Office saves for them hold
 * a single shape whose `dsp:txXfrm` is the undrawn node's box, so the same fold happens here.
 * `move-with-merge.ts` does it for the nodes that name their shape through `moveWith`; this covers
 * the nodes that do not, and gives both the text box.
 */
import type { RenderedEngineNode } from './engine-fonts';
import { labelFrame } from './label-frame';
import { sourceIdsOf } from './move-with-merge';

/** Every point `entry` shows text for, folded ones included. */
const idsOf = (entry: RenderedEngineNode): string[] => [
	...new Set([...sourceIdsOf(entry.node), ...(entry.mergedIds ?? [])]),
];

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
	// A spacer shape (`sp`) behind another shape of its point is a backdrop: PowerPoint writes the
	// words once ("Vertical Action List").
	const written = new Set(
		kept.map(
			({ node, rendered }) =>
				node.alg.type === 'tx' && !node.shape?.hideGeom && rendered.text && sourceIdsOf(node)[0],
		),
	);
	for (const { node, rendered, textNode } of kept) {
		if (node.alg.type === 'sp' && written.has(sourceIdsOf(node)[0]!)) {
			rendered.text = '';
			rendered.nodeId = undefined;
		}
		const frame = labelFrame(textNode ?? node, textNode !== undefined);
		if (frame) rendered.textFrame = frame;
		if (textNode) {
			const { txAnchorVert } = textNode.alg.params;
			if (txAnchorVert === 't' || txAnchorVert === 'b') rendered.textVerticalAnchor = txAnchorVert;
		}
	}
	return kept;
}
