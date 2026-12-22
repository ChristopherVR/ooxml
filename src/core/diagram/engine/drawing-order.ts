/** The stacking order of a laid-out diagram's shapes. */
import type { RenderedRectNode } from '../layout/smartart-layout-types';

export interface DrawnNode {
	rendered: RenderedRectNode;
	/** `dgm:shape/@zOrderOff`: how many shapes further up (or down) the stack it goes. */
	offset: number;
}

/**
 * The shapes from back to front: document order, each moved by its `zOrderOff`. The arrows of
 * "Vertical Bending Process" (-2) go behind both items they join, as in Office's saved drawing.
 */
export function inDrawingOrder(nodes: readonly DrawnNode[]): RenderedRectNode[] {
	return nodes
		.map(({ rendered, offset }, index) => ({
			rendered,
			at: index + offset + Math.sign(offset) / 2,
		}))
		.sort((a, b) => a.at - b.at)
		.map(({ rendered }) => rendered);
}
