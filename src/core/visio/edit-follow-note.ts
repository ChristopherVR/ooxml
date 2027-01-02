import { recalculateFollowers } from './edit-follow';
import { addChanged, closestShape, type ChangedCells } from './edit-follow-page';
import type { MasterTemplate } from './edit-text-instance';
import { rowReferenceNames } from './row-reference-names';
import { attribute } from './sheet';

/** Every cell of the page with the value it holds. */
function cellValues(root: Element): Map<Element, string> {
	const values = new Map<Element, string>();
	for (const node of Array.from(root.getElementsByTagName('*')))
		if (node.localName === 'Cell')
			values.set(node, `${attribute(node, 'V') ?? ''}\0${attribute(node, 'E') ?? ''}`);
	return values;
}

/** The names formulas know a cell by. */
function referenceNames(node: Element): string[] {
	const name = attribute(node, 'N') ?? '';
	const parent = node.parentNode as Element;
	if (parent.localName === 'Shape') return [name];
	const section = (parent.localName === 'Row' ? parent.parentNode : parent) as Element;
	const kind = attribute(section, 'N') ?? '';
	const index = attribute(section, 'IX') ?? '0';
	return parent.localName === 'Row'
		? rowReferenceNames(kind, index, attribute(parent, 'IX'), attribute(parent, 'N'), name)
		: [`${kind === 'Geometry' ? `Geometry${Number(index) + 1}` : kind}.${name}`];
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
