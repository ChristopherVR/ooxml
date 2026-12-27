import {
	describeRelationship,
	type RelationshipAllocator,
	type RelationshipTarget,
} from './relationship-allocator';
import type { InlineImage } from './model';
import { clearNonProperties } from './write-drawing-patch';
import {
	importElement,
	isElement,
	named,
	REL_NS,
	parseXml,
	type XmlDocument,
	type XmlElement,
} from './xml';

const XMLNS = 'http://www.w3.org/2000/xmlns/';

const asWritten = ({
	type,
	partName,
	target = '',
}: NonNullable<InlineImage['sourceRelationships']>[string]): RelationshipTarget =>
	partName ? { type, target: partName.replace(/^word\//, '') } : { type, target, mode: 'External' };

/**
 * Writes a drawing a comparison carried over as written in the other document
 * (`InlineImage.sourceXml`), with new drawing ids so they stay unique in this package.
 */
export function writeSourceDrawing(
	doc: XmlDocument,
	node: XmlElement,
	image: InlineImage & { sourceXml: string },
	allocator: RelationshipAllocator | undefined,
): XmlElement {
	const source = parseXml(image.sourceXml).documentElement;
	if (!source) throw new Error('Cannot write a drawing whose source XML does not parse.');
	const relationships = image.sourceRelationships ?? {};
	if (Object.keys(relationships).length && !allocator)
		throw new Error('Cannot write a drawing with relationships without a relationship allocator.');
	const ids = new Map(
		Object.entries(relationships).map(([id, relationship]) => [
			id,
			// A part that already says the same under this id is the one the drawing was read from.
			allocator!.describe(id) === describeRelationship(asWritten(relationship))
				? id
				: allocator!.addRelationship(relationship.type, relationship),
		]),
	);
	clearNonProperties(node);
	for (const child of Array.from(source.childNodes)) {
		if (!isElement(child) || named(child, 'rPr')) continue;
		// Declarations the copied run carried, for prefixes used in values (mc:Choice Requires).
		for (const attribute of Array.from(source.attributes))
			if (attribute.name.startsWith('xmlns:') && !child.hasAttribute(attribute.name))
				child.setAttributeNS(XMLNS, attribute.name, attribute.value);
		const copy = importElement(doc, child);
		for (const element of [copy, ...Array.from(copy.getElementsByTagName('*'))]) {
			if (element.localName === 'docPr' && allocator)
				element.setAttribute('id', allocator.docPrIds.next());
			for (const attribute of Array.from(element.attributes))
				if (attribute.namespaceURI === REL_NS)
					attribute.value = ids.get(attribute.value) ?? attribute.value;
		}
		node.appendChild(copy);
	}
	return node;
}
