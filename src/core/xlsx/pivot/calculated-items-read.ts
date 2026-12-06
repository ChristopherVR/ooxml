import { NS, elements, first, type XmlElement } from '../../xml/index';
import type { PivotCalculatedItem } from '../model';
import { att, decodeEscapes } from '../read/xml-util';

const flagged = (node: XmlElement) => node.localName === 's' && att(node, 'f') === '1';

/**
 * The calculated items of a cache (`calculatedItems`): each names its own item, a text shared
 * item flagged `f="1"` that follows the field's source items, through a pivot area with one
 * reference. Excel writes no other shape for a worksheet cache; anything else stays preserved.
 * Returns the items and, per field, how many shared items are source items.
 */
export function readCalculatedItems(
	cache: XmlElement,
	fields: readonly XmlElement[],
	names: readonly string[],
): { items: PivotCalculatedItem[]; sourceCounts: number[] } {
	const sharedNodes = fields.map((field) =>
		first(field, 'sharedItems', NS.x) ? elements(first(field, 'sharedItems', NS.x)!) : [],
	);
	const sourceCounts = sharedNodes.map(
		(nodes) => nodes.length - nodes.filter((node) => flagged(node)).length,
	);
	let flags = 0;
	const count = (node: XmlElement): void => {
		if (node.hasAttribute('f')) flags++;
		for (const child of elements(node)) count(child);
	};
	count(cache);
	const list = first(cache, 'calculatedItems', NS.x);
	if (!list) {
		if (flags) throw new Error('Calculated item flags without calculated items');
		return { items: [], sourceCounts };
	}
	const entries = elements(list);
	if (
		att(list, 'count') !== String(entries.length) ||
		!entries.length ||
		entries.length !== flags ||
		entries.some((entry) => entry.localName !== 'calculatedItem')
	)
		throw new Error('Unsupported calculated items');
	// Flagged items close their field's shared items.
	sharedNodes.forEach((nodes, field) => {
		if (nodes.slice(sourceCounts[field]).some((node) => !flagged(node)))
			throw new Error('Calculated items must follow the source items');
	});
	const seen = new Set<string>();
	const items = entries.map((entry): PivotCalculatedItem => {
		const [area, extra] = elements(entry);
		const [references, more] = area ? elements(area) : [];
		const list = references ? elements(references) : [];
		const reference = list.length === 1 ? list[0] : undefined;
		const xs = reference ? elements(reference) : [];
		const field = Number(att(reference, 'field'));
		const index = Number(att(xs[0], 'v'));
		const node = sharedNodes[field]?.[index];
		const formula = decodeEscapes(att(entry, 'formula') ?? '');
		if (
			!area ||
			extra ||
			area.localName !== 'pivotArea' ||
			att(area, 'cacheIndex') !== '1' ||
			(att(area, 'outline') ?? '0') !== '0' ||
			(att(area, 'fieldPosition') ?? '0') !== '0' ||
			!references ||
			more ||
			references.localName !== 'references' ||
			att(references, 'count') !== '1' ||
			!reference ||
			reference.localName !== 'reference' ||
			xs.length !== 1 ||
			xs[0]!.localName !== 'x' ||
			(att(reference, 'count') ?? '1') !== '1' ||
			!Number.isInteger(field) ||
			!Number.isInteger(index) ||
			!node ||
			!flagged(node) ||
			seen.has(`${field} ${index}`) ||
			!formula
		)
			throw new Error('Unsupported calculated item');
		seen.add(`${field} ${index}`);
		return { field: names[field]!, name: decodeEscapes(att(node, 'v') ?? ''), formula };
	});
	return { items, sourceCounts };
}
