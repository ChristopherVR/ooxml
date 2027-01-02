import { rowReferenceNames } from './row-reference-names';
import { attribute } from './sheet';

/** The shape a cell of a page belongs to. */
export const closestShape = (node: Element): Element | undefined => {
	let parent = node.parentNode as Element | null;
	while (parent && parent.localName !== 'Shape') parent = parent.parentNode as Element | null;
	return parent ?? undefined;
};

/** The names formulas know a cell by. */
export function referenceNames(node: Element): string[] {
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
