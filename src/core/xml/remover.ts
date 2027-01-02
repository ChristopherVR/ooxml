import type { XmlNode } from './xml';

/** Nodes that are looked at to take others out from among them. */
const MAX_LOOKED_AT = 2_000_000;

/**
 * Takes nodes out of untrusted markup. The DOM library counts all the nodes beside one again for each
 * that goes, so many of them take the square of their number: this throws before that takes long. One
 * is for all of a part.
 */
export class Remover {
	private left = MAX_LOOKED_AT;

	/** Removes `node`, or puts `instead` in its place. */
	remove(node: XmlNode, instead?: XmlNode): void {
		const { parentNode } = node;
		if (!parentNode) return;
		this.left -= parentNode.childNodes.length;
		if (this.left < 0) throw new Error('Too much to take out of the markup.');
		if (instead) parentNode.replaceChild(instead, node);
		else parentNode.removeChild(node);
	}
}
