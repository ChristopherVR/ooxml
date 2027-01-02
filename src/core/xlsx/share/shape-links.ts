// Someone inserts rows, and the link of a text box to a cell follows: only the link of the shape is
// then another one in the room. It is put into the markup this peer has, also into that of a group,
// whose members keep the macros and links they have here.
import { changeLinksInOrder } from '../edit/text-links';
import type { UnsupportedDrawingObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { sameJson } from './checks';
import { withoutLinks } from './group-links';
import type { SharedNode } from './shape-node';

/** The link of each shape, level by level. An equation has none, and is not found in the markup. */
function linksOf(root: SharedNode): (string | undefined)[] {
	const nodes = [root];
	for (const node of nodes) nodes.push(...(node.g ?? []));
	return nodes.flatMap(({ t, b }) =>
		t?.[0] === 'sp' && !b ? [(t[1] || undefined)?.textlink] : [],
	);
}

/** `local` with the links of `next`; undefined when more than links differs from `before`. */
export function withLinks<T extends UnsupportedDrawingObject & { shape: ShapeNode }>(
	local: T,
	before: SharedNode,
	next: SharedNode,
): T | undefined {
	if (!sameJson(withoutLinks({ node: before }), withoutLinks({ node: next }))) return undefined;
	const old = linksOf(before);
	const links = linksOf(next);
	const out = { ...local, shape: structuredClone(local.shape) };
	const count = changeLinksInOrder(out, (link, n) =>
		old[n] === links[n] ? link : (links[n] ?? ''),
	);
	// A shape the markup here has no place for, or has twice.
	return count === old.length ? out : undefined;
}
