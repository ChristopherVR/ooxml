// Someone inserts rows, and the link of a text box to a cell follows: only the link of the shape is
// then another one in the room. It is put into the markup this peer has, also into that of a group,
// whose members keep the macros and links they have here.
import { changeTextLinks } from '../edit/text-links';
import type { UnsupportedDrawingObject } from '../model';
import type { ShapeNode } from '../model-shapes';
import { isRecord } from './checks';
import type { SharedNode } from './shape-node';

/** The link of each shape, in the order of the markup. */
const linksOf = ({ t, g }: SharedNode): (string | undefined)[] =>
	t?.[0] === 'sp' ? [(t[1] || undefined)?.textlink] : (g ?? []).flatMap(linksOf);

const withoutLinks = (node: SharedNode): string =>
	JSON.stringify(node, (_key, value: unknown) => {
		if (!isRecord(value) || !('textlink' in value)) return value;
		const { textlink: _link, ...rest } = value;
		return Object.keys(rest).length ? rest : 0;
	});

/** `local` with the links of `next`; undefined when more than links differs from `before`. */
export function withLinks<T extends UnsupportedDrawingObject & { shape: ShapeNode }>(
	local: T,
	before: SharedNode,
	next: SharedNode,
): T | undefined {
	if (withoutLinks(before) !== withoutLinks(next)) return undefined;
	const old = linksOf(before);
	const links = linksOf(next);
	const out = { ...local, shape: structuredClone(local.shape) };
	let n = 0;
	changeTextLinks(
		out,
		(link) => {
			const at = n++;
			return old[at] === links[at] ? link : (links[at] ?? '');
		},
		true,
	);
	// A shape the markup here has no place for, or has twice.
	return n === old.length ? out : undefined;
}
