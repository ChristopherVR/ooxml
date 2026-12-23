// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import type JSZip from 'jszip';
import type { Comment } from './model';
import {
	buildXml,
	getW,
	importElement,
	makeW,
	parseXml,
	type XmlDocument,
	type XmlElement,
	WORD_NS,
	WORD_DATE_UTC_NS,
	REL_NS,
} from './xml';
import {
	allocatorForPart,
	relationshipsPartFor,
	writeNewRelationships,
} from './part-relationships';
import type { RelationshipAllocator } from './relationship-allocator';
import type { DocPrIdAllocator } from './docpr-ids';
import type { StyleCatalogs } from './edit-styles';
import { ensureContentTypeOverride, ensureDocumentRelationship } from './zip-parts';
import { COMMENT_PARTS, readCommentParts, W14_NS, type CommentPartKind } from './comment-parts';
import { commentParagraphId, parseComments } from './comments';
import { commentHexIds, commentNumericIds, patchCommentAnchors } from './write-comment-identities';
import {
	existingDurableIds,
	patchCommentMetadata,
	type CommentIdentity,
} from './write-comment-metadata';
import { patchCommentFormat } from './write-comment-format';
import { CommentLinks } from './write-comment-links';
import { patchCommentText } from './write-comment-text';
import { storyRelationships } from './package-parts';
import { removeCommentParts } from './remove-comment-parts';
import { declareIgnorableExtension } from './ligatures';

function setAttribute(element: XmlElement, local: string, value: string): void {
	element.setAttributeNS(WORD_NS, `w:${local}`, value);
}

/**
 * Copies another package's comment paragraphs into a new comment element, giving the
 * relationships they name (`relationships`, by the source's ids) ids of this part.
 */
function copyCommentContent(
	doc: XmlDocument,
	element: XmlElement,
	xml: string,
	relationships: Comment['contentRelationships'],
	allocator: RelationshipAllocator | undefined,
): void {
	const source = parseXml(xml).documentElement;
	for (const child of Array.from(source?.childNodes ?? [])) {
		if (child.nodeType !== 1) continue;
		const copy = importElement(doc, child as XmlElement);
		if (relationships && allocator)
			for (const node of [copy, ...Array.from(copy.getElementsByTagName('*'))]) {
				if (node.localName === 'docPr') node.setAttribute('id', allocator.docPrIds.next());
				for (const attribute of Array.from(node.attributes)) {
					const relationship =
						attribute.namespaceURI === REL_NS ? relationships[attribute.value] : undefined;
					if (relationship)
						attribute.value = allocator.addRelationship(relationship.type, relationship);
				}
			}
		element.appendChild(copy);
	}
}

/**
 * Edit comment bodies and metadata in their source parts, retaining unchanged formatting and IDs.
 * Without comments the parts go, with everything only they used.
 * Returns the id of the style that new links have, which the document (`styles`) can lack.
 */
export async function applyComments(
	zip: JSZip,
	comments: Comment[],
	docPrIds?: DocPrIdAllocator,
	styles: StyleCatalogs = {},
): Promise<string | undefined> {
	const parts = await readCommentParts(zip);
	if (!comments.length) {
		await removeCommentParts(zip, parts);
		await patchCommentAnchors(zip, new Map(), comments);
		return undefined;
	}
	const previous = parts.comments.xml
		? parseComments(parts.comments.xml, parts.extended.xml, parts.ids.xml, parts.extensible.xml)
		: [];
	const byId = new Map(previous.map((comment) => [comment.id, comment]));
	const ids = commentNumericIds(comments, previous);
	const nextHexId = await commentHexIds(zip);
	const durableIds = existingDurableIds(parts);
	const doc = parseXml(
		parts.comments.xml ??
			`<w:comments xmlns:w="${WORD_NS}" xmlns:w14="${W14_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"/>`,
	);
	const before = buildXml(doc);
	const w14 = declareIgnorableExtension(doc, W14_NS, 'w14');
	const elements = Array.from(doc.getElementsByTagNameNS(WORD_NS, 'comment')) as XmlElement[];
	const sourceElements = new Map(elements.map((element) => [getW(element, 'id'), element]));
	const retained = new Set<XmlElement>();
	// Freeze the original bodies before patching any edited thread. A paste
	// and its source can have different text by the time the user saves.
	const copies = new Map<string, XmlElement>();
	for (const { copiedFromId } of comments) {
		if (!copiedFromId || copies.has(copiedFromId)) continue;
		const original = sourceElements.get(copiedFromId);
		if (original) copies.set(copiedFromId, original.cloneNode(true) as XmlElement);
	}
	const allocator =
		copies.size || comments.some((comment) => comment.contentRelationships || comment.linksEdited)
			? await allocatorForPart(zip, parts.comments.path, doc, docPrIds)
			: undefined;
	const links =
		allocator && comments.some((comment) => comment.linksEdited)
			? new CommentLinks(
					storyRelationships(
						await zip.file(relationshipsPartFor(parts.comments.path))?.async('string'),
						parts.comments.path,
					),
					(href) => allocator.addExternalHyperlink(href),
					styles,
				)
			: undefined;
	const identities: CommentIdentity[] = [];
	for (const comment of comments) {
		const old = byId.get(comment.id);
		const element = sourceElements.get(comment.id) ?? makeW(doc, 'comment');
		const paraId = commentParagraphId(element) ?? nextHexId();
		setAttribute(element, 'id', ids.get(comment.id)!);
		for (const key of ['author', 'initials', 'date'] as const) {
			if (old && comment[key] === old[key]) continue;
			const value = comment[key];
			if (value === undefined) element.removeAttributeNS(WORD_NS, key);
			else setAttribute(element, key, value);
			if (key === 'date') {
				const utc = element.getAttributeNodeNS(WORD_DATE_UTC_NS, 'dateUtc');
				if (utc && value === undefined) element.removeAttributeNode(utc);
				else if (utc) utc.value = value!;
			}
		}
		const copied = !old && comment.copiedFromId && copies.get(comment.copiedFromId);
		if (copied && allocator) {
			// The part is unchanged, so all relationship ids stay local. Only
			// the new drawing, paragraph and durable identities must differ.
			for (const child of Array.from(copied.childNodes)) element.appendChild(child.cloneNode(true));
			for (const node of Array.from(element.getElementsByTagName('*'))) {
				if (node.localName === 'docPr') node.setAttribute('id', allocator.docPrIds.next());
				if (node.localName === 'p' && node.namespaceURI === WORD_NS) {
					node.removeAttributeNS(W14_NS, 'paraId');
					node.removeAttributeNS(W14_NS, 'textId');
				}
			}
			if (byId.get(comment.copiedFromId!)?.text !== comment.text)
				patchCommentText(element, comment.text, comment.fixedParagraphs);
		} else if (!sourceElements.has(comment.id) && comment.contentXml)
			copyCommentContent(doc, element, comment.contentXml, comment.contentRelationships, allocator);
		else if (!old || old.text !== comment.text)
			patchCommentText(element, comment.text, comment.fixedParagraphs);
		if (comment.displayRuns && !comment.textReadOnly && !comment.contentXml)
			patchCommentFormat(element, comment.displayRuns, comment.linksEdited ? links : undefined);
		const paragraphs = Array.from(element.getElementsByTagNameNS(WORD_NS, 'p'));
		if (!paragraphs.length) {
			const paragraph = makeW(doc, 'p');
			element.appendChild(paragraph);
			paragraphs.push(paragraph);
		}
		for (const paragraph of paragraphs) {
			const oldId = paragraph.getAttributeNS(W14_NS, 'paraId');
			if (paragraph === paragraphs.at(-1))
				paragraph.setAttributeNS(W14_NS, `${w14}:paraId`, paraId);
			else if (!oldId || oldId.toUpperCase() === paraId.toUpperCase())
				paragraph.setAttributeNS(W14_NS, `${w14}:paraId`, nextHexId());
		}
		if (!element.parentNode) doc.documentElement!.appendChild(element);
		retained.add(element);
		identities.push({
			comment,
			previous: old,
			paraId,
			durableId: durableIds.get(paraId.toUpperCase()) ?? nextHexId(),
		});
	}
	for (const element of elements)
		if (!retained.has(element)) element.parentNode?.removeChild(element);
	const after = buildXml(doc);
	zip.file(
		parts.comments.path,
		parts.comments.xml && before === after ? parts.comments.xml : after,
	);
	if (allocator) await writeNewRelationships(zip, parts.comments.path, allocator.newRelationships);
	const metadata = patchCommentMetadata(parts, identities);
	for (const [path, xml] of metadata) zip.file(path, xml);
	for (const kind of Object.keys(COMMENT_PARTS) as CommentPartKind[]) {
		const part = parts[kind];
		if (kind !== 'comments' && !metadata.has(part.path)) continue;
		await ensureContentTypeOverride(
			zip,
			part.path,
			`application/vnd.openxmlformats-officedocument.wordprocessingml.${COMMENT_PARTS[kind].name}+xml`,
		);
		if (!part.related)
			await ensureDocumentRelationship(zip, COMMENT_PARTS[kind].relationship, `/${part.path}`);
	}
	await patchCommentAnchors(zip, ids, comments);
	return links?.usedStyle;
}

export function commentRangeStartNode(doc: XmlDocument, id: string): XmlElement {
	const element = makeW(doc, 'commentRangeStart');
	setAttribute(element, 'id', id);
	return element;
}
/** `commentRangeEnd` plus the anchoring `commentReference` run that follows it. */
export function commentRangeEndNodes(doc: XmlDocument, id: string): XmlElement[] {
	const end = makeW(doc, 'commentRangeEnd');
	setAttribute(end, 'id', id);
	const run = makeW(doc, 'r');
	const reference = makeW(doc, 'commentReference');
	setAttribute(reference, 'id', id);
	run.appendChild(reference);
	return [end, run];
}
