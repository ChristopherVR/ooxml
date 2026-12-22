/** Programmable tags (`p:tagLst` parts) of a presentation, a slide or a shape. */
import type JSZip from 'jszip';

import {
	buildRelationshipsXml,
	ensureContentTypeOverride,
	ensureRelationship,
	parseRelationships,
	relationshipSource,
	relationshipsPartFor,
	removeContentTypeOverride,
	resolvePartPath,
} from '../../../opc/index';
import { NS, buildXml, elements, first, parseXml, relAttr } from '../../../xml/index';
import type { PptxTag } from '../../index';
import { createPresentationElement, removeIfEmpty } from '../../core/utils/cust-data-list-dom';
import { OwnerDocument, type PartOwner } from './part-owner';

const TAGS_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags';
const TAGS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.tags+xml';

interface TagsLink {
	relationshipId: string;
	part: string;
}

/** The tags part the owner's `p:tags` names. */
async function linkOf(zip: JSZip, owner: OwnerDocument): Promise<TagsLink | undefined> {
	const relationshipId = relAttr(owner.entries('tags')[0], 'id');
	if (!relationshipId) return undefined;
	const rels = parseRelationships(
		await zip.file(relationshipsPartFor(owner.owner.part))?.async('string'),
	);
	const rel = rels.get(relationshipId);
	return rel?.mode === 'Internal'
		? { relationshipId, part: resolvePartPath(owner.owner.part, rel.target) }
		: undefined;
}

export async function readOwnerTags(zip: JSZip, target: PartOwner): Promise<PptxTag[]> {
	const owner = await OwnerDocument.find(zip, target);
	const link = owner && (await linkOf(zip, owner));
	const xml = link && (await zip.file(link.part)?.async('string'));
	if (!xml) return [];
	return elements(parseXml(xml, { label: link.part }).documentElement)
		.filter((element) => element.localName === 'tag')
		.map((element) => ({
			name: element.getAttribute('name') ?? '',
			value: element.getAttribute('val') ?? '',
		}));
}

/** Whether something besides this owner uses the tags part: a copied slide, or a copied shape. */
async function isShared(zip: JSZip, owner: OwnerDocument, link: TagsLink): Promise<boolean> {
	const users = (Array.from(owner.doc.getElementsByTagNameNS(NS.p, 'tags')) as Element[]).filter(
		(element) => relAttr(element, 'id') === link.relationshipId,
	);
	if (users.length > 1) return true;
	for (const entry of zip.file(/\.rels$/u)) {
		const source = relationshipSource(entry.name);
		if (source === undefined) continue;
		for (const [id, rel] of parseRelationships(await entry.async('string')))
			if (
				rel.mode === 'Internal' &&
				resolvePartPath(source, rel.target) === link.part &&
				(source !== owner.owner.part || id !== link.relationshipId)
			)
				return true;
	}
	return false;
}

function tagListXml(tags: readonly PptxTag[]): string {
	const doc = parseXml(
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:tagLst xmlns:p="${NS.p}"/>`,
	);
	for (const { name, value } of tags) {
		const tag = doc.createElementNS(NS.p, 'p:tag');
		tag.setAttribute('name', name);
		tag.setAttribute('val', value);
		doc.documentElement.appendChild(tag);
	}
	return buildXml(doc);
}

function nextTagsPart(zip: JSZip): string {
	let number = 1;
	while (zip.file(`ppt/tags/tag${number}.xml`)) number++;
	return `ppt/tags/tag${number}.xml`;
}

/** Makes `tags` the owner's tags. An empty list takes the tags part and its entry away. */
export async function writeOwnerTags(
	zip: JSZip,
	target: PartOwner,
	tags: readonly PptxTag[],
): Promise<void> {
	const owner = await OwnerDocument.open(zip, target);
	const link = await linkOf(zip, owner);
	const shared = link !== undefined && (await isShared(zip, owner, link));
	if (link && !shared && tags.length > 0) {
		zip.file(link.part, tagListXml(tags));
		return;
	}
	const stale = owner.entries('tags');
	if (stale.length === 0 && tags.length === 0) return;
	for (const element of stale) element.parentNode?.removeChild(element);
	if (link && !shared) await removeTagsPart(zip, target.part, link);
	if (tags.length > 0) {
		const part = nextTagsPart(zip);
		zip.file(part, tagListXml(tags));
		await ensureContentTypeOverride(zip, part, TAGS_CONTENT_TYPE);
		const depth = target.part.split('/').length - 2;
		const relationshipId = await ensureRelationship(
			zip,
			relationshipsPartFor(target.part),
			TAGS_TYPE,
			`${'../'.repeat(depth)}${part.slice('ppt/'.length)}`,
		);
		const element = createPresentationElement(owner.doc, owner.container, 'tags');
		element.setAttributeNS(NS.r, 'r:id', relationshipId);
		// CT_CustomerDataList is `custData*, tags?`, so the entry goes last.
		owner.list().appendChild(element);
	} else {
		const list = first(owner.container, 'custDataLst', NS.p);
		if (list) removeIfEmpty(list);
	}
	owner.save();
}

async function removeTagsPart(zip: JSZip, ownerPart: string, link: TagsLink): Promise<void> {
	const rels = relationshipsPartFor(ownerPart);
	const kept = parseRelationships(await zip.file(rels)?.async('string'));
	kept.delete(link.relationshipId);
	zip.file(rels, buildRelationshipsXml(kept));
	zip.remove(link.part);
	await removeContentTypeOverride(zip, link.part);
}
