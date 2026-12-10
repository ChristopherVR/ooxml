import { openZip } from '../../opc/zip-limits';
import { readCommentParts } from '../comment-parts';
import type { OriginalParts, SourceRelationship } from './part-import';
import { buildXml, getW, parseXml, WORD_NS, type XmlElement } from '../xml';

const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XMLNS = 'http://www.w3.org/2000/xmlns/';
const W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml';

/** An original comment's body as written, so the result carries its formatting. */
export interface CommentContent {
	/** The `w:comment` element with the namespaces it needs, its paragraph ids removed. */
	xml: string;
	/**
	 * The relationships (links, pictures) of the original comments part it names, by id, their
	 * parts copied into the result.
	 */
	relationships?: Record<string, SourceRelationship>;
	/** It names a relationship that could not be carried over: only its text is shown. */
	related: boolean;
}

function relationshipIds(element: XmlElement): Set<string> {
	return new Set(
		[element, ...Array.from(element.getElementsByTagName('*'))].flatMap((node) =>
			Array.from(node.attributes)
				.filter((attribute) => attribute.namespaceURI === RELATIONSHIPS_NS)
				.map((attribute) => attribute.value),
		),
	);
}

/** The bodies of the comments of a package, by comment id (ids that repeat are left out). */
export async function readCommentContent(
	bytes: Uint8Array,
	parts: OriginalParts,
): Promise<Map<string, CommentContent>> {
	const content = new Map<string, CommentContent>();
	const { comments } = await readCommentParts(await openZip(bytes));
	if (!comments.xml) return content;
	const root = parseXml(comments.xml).documentElement;
	if (!root) return content;
	const repeated = new Set<string>();
	for (const element of Array.from(root.getElementsByTagNameNS(WORD_NS, 'comment'))) {
		const id = getW(element, 'id');
		if (!id) continue;
		if (content.has(id)) repeated.add(id);
		const copy = element.cloneNode(true) as XmlElement;
		for (const attribute of Array.from(root.attributes))
			if (attribute.name.startsWith('xmlns:') && attribute.localName !== copy.prefix)
				copy.setAttributeNS(XMLNS, attribute.name, attribute.value);
		// Paragraph ids are unique per document; the writer gives the copy new ones.
		for (const paragraph of Array.from(copy.getElementsByTagNameNS(WORD_NS, 'p'))) {
			paragraph.removeAttributeNS(W14_NS, 'paraId');
			paragraph.removeAttributeNS(W14_NS, 'textId');
		}
		const relationships: Record<string, SourceRelationship> = {};
		let related = false;
		for (const relationshipId of relationshipIds(element)) {
			const relationship = await parts.relationship(comments.path, relationshipId);
			if (relationship) relationships[relationshipId] = relationship;
			else related = true;
		}
		content.set(id, {
			xml: buildXml(copy),
			related,
			...(Object.keys(relationships).length && { relationships }),
		});
	}
	for (const id of repeated) content.delete(id);
	return content;
}
