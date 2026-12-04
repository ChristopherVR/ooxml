import type { Node } from 'prosemirror-model';

/**
 * Whether `test` holds for a node or anything inside it, remembered per node. An edit shares the
 * nodes it left alone with the document before it, so a check that runs on every transaction (a
 * guard's filter, a ribbon refresh) visits only the blocks the edit replaced, not the whole
 * document. Leaves are tested without being remembered.
 */
export function subtreeSome(test: (node: Node) => boolean): (node: Node) => boolean {
	const known = new WeakMap<Node, boolean>();
	const some = (node: Node): boolean => {
		if (node.isLeaf) return test(node);
		let found = known.get(node);
		if (found === undefined) {
			found = test(node);
			for (let index = 0; !found && index < node.childCount; index++)
				found = some(node.child(index));
			known.set(node, found);
		}
		return found;
	};
	return some;
}
