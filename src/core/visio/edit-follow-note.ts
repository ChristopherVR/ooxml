import { recalculateFollowers } from './edit-follow';
import { closestShape, referenceNames } from './edit-cell-names';
import { addChanged, type ChangedCells } from './edit-follow-page';
import type { MasterTemplate } from './edit-text-instance';
import { attribute } from './sheet';

/** Every cell of the page with the value it holds. */
function cellValues(root: Element): Map<Element, string> {
	const values = new Map<Element, string>();
	for (const node of Array.from(root.getElementsByTagName('*')))
		if (node.localName === 'Cell')
			values.set(node, `${attribute(node, 'V') ?? ''}\0${attribute(node, 'E') ?? ''}`);
	return values;
}

/**
 * Remembers the page before a shape on it is moved, resized, turned or flipped. The result, called
 * after the edit, works out the stencil shapes that a formula on the page ties to what changed.
 */
export function noteFollowed(root: Element) {
	const before = cellValues(root);
	return async (
		roots: ReadonlyMap<string, Element>,
		edit: { pageId: string; shapeId: string },
		template: MasterTemplate,
		check: () => void,
	): Promise<ReadonlySet<string>> => {
		const changed: ChangedCells = new Map();
		for (const [node, value] of cellValues(root)) {
			check();
			if (before.get(node) === value) continue;
			const id = attribute(closestShape(node), 'ID');
			if (id !== undefined) addChanged(changed, id, referenceNames(node));
		}
		if (!changed.size) return new Set();
		return recalculateFollowers(roots, edit.pageId, changed, template, check, {
			settledShape: edit.shapeId,
			keepTextSize: true,
		});
	};
}
