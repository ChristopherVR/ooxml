// Links between saved drawings (drawing-link.ts) from the snapshots that a merge reads.
import { masterScope } from './baseline';
import { type DrawingLink, tidyLink } from './drawing-link';
import type { DrawingSnapshot } from './snapshot';

/** Calls `visit` with the merge node of every page, master and shape, and its name in this file. */
export function eachRef(
	{ pages, masters }: Pick<DrawingSnapshot, 'pages' | 'masters'>,
	visit: (node: string, ref: string) => void,
): void {
	for (const [kind, list] of [
		['p', pages],
		['m', masters],
	] as const)
		for (const { key, id, shapes } of list) {
			const scope = kind === 'm' ? masterScope(key) : key;
			visit(scope, `${kind}/${id}`);
			for (const shape of shapes) visit(`${scope}/${shape.key}`, `${kind}/${id}/${shape.id}`);
		}
}

/** The link from a drawing to where `now` finds each of its nodes. */
export function linkFrom(
	from: DrawingSnapshot,
	now: (node: string) => string | undefined,
): DrawingLink | undefined {
	const out = new Map<string, string>();
	let count = 0;
	eachRef(from, (node, ref) => {
		count++;
		const to = now(node);
		if (to !== undefined) out.set(ref, to);
	});
	return tidyLink(out, count);
}

/** The link between two drawings that were read with the same keys. */
export function linkBetween(from: DrawingSnapshot, to: DrawingSnapshot): DrawingLink | undefined {
	const refs = new Map<string, string>();
	eachRef(to, (node, ref) => void refs.set(node, ref));
	return linkFrom(from, (node) => refs.get(node));
}
