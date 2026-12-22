import type JSZip from 'jszip';
import { createOfficeGuid } from '../crypto/uuid';
import { escapeXmlAttr } from './signature/xml-utils';
import { parseXml, type XmlElement } from '../xml/index';
import { CUSTOM_XML_PART_LIMIT } from './custom-xml-limit';
import {
	ensureContentTypeOverride,
	ensureRelationship,
	removeContentTypeOverride,
} from './package';
import {
	buildRelationshipsXml,
	parseRelationships,
	relationshipSource,
	relationshipsPartFor,
	resolvePartPath,
	type Relationship,
} from './relationships';
import { saveEnvironmentOf } from './reproducible';

/**
 * Custom XML parts (`customXml/itemN.xml` with an `itemPropsN.xml`): the data an application
 * stores in a document and reads back. Word documents and presentations hold them the same way,
 * as `customXml` relationships of a part (the main document, a slide), so both go through here.
 */

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const STRICT_REL = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const DATASTORE = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const PROPS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml';

export interface CustomXmlPart {
	part: string;
	/** The root element's namespace, empty when it has none. */
	namespace: string;
	root: string;
	/** `ds:itemID` of its properties part, which data bindings name; absent without one. */
	storeId?: string;
	/** `ds:schemaRef` URIs of its properties part. */
	schemas: string[];
}

/** A custom XML part as one owner part relates to it. */
export interface OwnedCustomXmlPart extends CustomXmlPart {
	/** Its relationships to the part; usually one. */
	relationshipIds: string[];
	propsPart?: string;
}

/** Names one part, by its root namespace or by its store id. */
export interface CustomXmlPartRef {
	namespace?: string | undefined;
	storeId?: string | undefined;
}

const text = (zip: JSZip, part: string) => zip.file(part)?.async('string');

const isInternal = (rel: Relationship, kind: string) =>
	rel.mode === 'Internal' &&
	(rel.type === `${REL}/${kind}` || rel.type === `${STRICT_REL}/${kind}`);

/** The root element of a part, or undefined when it cannot be parsed (it is listed without it). */
function rootOf(xml: string): XmlElement | undefined {
	try {
		return parseXml(xml).documentElement;
	} catch {
		return undefined;
	}
}

/** The custom XML parts `owner` has a relationship to, in relationship order. */
export async function readCustomXmlParts(zip: JSZip, owner: string): Promise<OwnedCustomXmlPart[]> {
	const items: OwnedCustomXmlPart[] = [];
	for (const rel of parseRelationships(await text(zip, relationshipsPartFor(owner))).values()) {
		if (!isInternal(rel, 'customXml')) continue;
		const part = resolvePartPath(owner, rel.target);
		const known = items.find((item) => item.part === part);
		if (known) {
			known.relationshipIds.push(rel.id);
			continue;
		}
		const xml = await text(zip, part);
		if (xml === undefined) continue;
		const root = rootOf(xml);
		const propsPart = [...parseRelationships(await text(zip, relationshipsPartFor(part))).values()]
			.filter((item) => isInternal(item, 'customXmlProps'))
			.map((item) => resolvePartPath(part, item.target))[0];
		const propsXml = propsPart && (await text(zip, propsPart));
		const store = propsXml ? rootOf(propsXml) : undefined;
		const storeId = store?.getAttributeNS(DATASTORE, 'itemID') || undefined;
		const schemas = store ? Array.from(store.getElementsByTagNameNS(DATASTORE, 'schemaRef')) : [];
		items.push({
			part,
			namespace: root?.namespaceURI ?? '',
			root: root?.localName ?? '',
			...(storeId && { storeId }),
			schemas: schemas.flatMap((ref) => ref.getAttributeNS(DATASTORE, 'uri') || []),
			relationshipIds: [rel.id],
			...(propsPart && { propsPart }),
		});
	}
	return items;
}

/** Whether a reference names `part`; store ids are compared without case. */
export const matchesCustomXmlPart = (part: CustomXmlPart, ref: CustomXmlPartRef): boolean =>
	ref.storeId !== undefined
		? part.storeId?.toUpperCase() === ref.storeId.toUpperCase()
		: part.namespace === ref.namespace;

/** The one part `match` selects, or undefined; several matches have to be told apart. */
export function singleCustomXmlPart<T extends CustomXmlPart>(
	items: readonly T[],
	ref: CustomXmlPartRef,
): T | undefined {
	const found = items.filter((item) => matchesCustomXmlPart(item, ref));
	if (found.length > 1) throw new Error('Several custom XML parts match: name one by its storeId');
	return found[0];
}

/** Throws unless a removal names its part in exactly one way. */
export function requireOneCustomXmlRef(ref: CustomXmlPartRef): void {
	if ((ref.namespace === undefined) === (ref.storeId === undefined))
		throw new Error('Name the part by its namespace or by its storeId, not both');
}

/**
 * The root element of XML that may be stored: well-formed, at most `CUSTOM_XML_PART_LIMIT` long,
 * UTF-8, without a DTD or entity declarations, and with a namespace on its root.
 */
export function parseCustomXml(xml: string): XmlElement {
	if (xml.length > CUSTOM_XML_PART_LIMIT)
		throw new Error(`A custom XML part is at most ${CUSTOM_XML_PART_LIMIT} characters`);
	const encoding = /^\s*<\?xml[^>]*\bencoding\s*=\s*["']([^"']*)["']/u.exec(xml)?.[1];
	if (encoding && !/^utf-?8$/iu.test(encoding))
		throw new Error('A custom XML part is written as UTF-8: drop or fix its encoding declaration');
	// Refuses a DTD and entity declarations, and markup past the element and depth limits.
	const root = parseXml(xml).documentElement;
	if (!root.namespaceURI) throw new Error('The root element needs a namespace: it names the part');
	return root;
}

type NewPart = Required<Omit<OwnedCustomXmlPart, 'relationshipIds'>>;

/** Writes `xml` as a new part with its properties and content types; nothing relates to it yet. */
async function createPart(
	zip: JSZip,
	xml: string,
	storeId: string,
	relationshipBase: string,
): Promise<NewPart> {
	const root = parseCustomXml(xml);
	const namespace = root.namespaceURI ?? '';
	let number = 1;
	while (
		zip.file(`customXml/item${number}.xml`) ||
		zip.file(`customXml/itemProps${number}.xml`) ||
		zip.file(`customXml/_rels/item${number}.xml.rels`)
	)
		number++;
	const part = `customXml/item${number}.xml`;
	const propsPart = `customXml/itemProps${number}.xml`;
	zip.file(part, xml);
	zip.file(
		propsPart,
		`<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem xmlns:ds="${DATASTORE}" ds:itemID="${escapeXmlAttr(storeId)}"><ds:schemaRefs><ds:schemaRef ds:uri="${escapeXmlAttr(namespace)}"/></ds:schemaRefs></ds:datastoreItem>`,
	);
	await ensureRelationship(
		zip,
		relationshipsPartFor(part),
		`${relationshipBase}/customXmlProps`,
		`itemProps${number}.xml`,
	);
	await ensureContentTypeOverride(zip, propsPart, PROPS_CONTENT_TYPE);
	// An `xml` part takes its type from the package's `Default`; Office always writes one.
	const types = (await text(zip, '[Content_Types].xml')) ?? '';
	if (!/<Default\b[^>]*\bExtension\s*=\s*["']xml["']/iu.test(types))
		await ensureContentTypeOverride(zip, part, 'application/xml');
	return { part, namespace, root: root.localName, storeId, schemas: [namespace], propsPart };
}

/** The relationship types a part's own relationships use: transitional, or those of a strict file. */
const relationshipBaseOf = (rels: ReadonlyMap<string, Relationship>) =>
	[...rels.values()].some((rel) => rel.type.startsWith(`${STRICT_REL}/`)) ? STRICT_REL : REL;

const newStoreId = (zip: JSZip) => createOfficeGuid(saveEnvironmentOf(zip).ids);

/** Adds `xml` (checked by `parseCustomXml`) as a new part related to `owner`, with a store id. */
export async function addCustomXmlPart(
	zip: JSZip,
	owner: string,
	xml: string,
	storeId: string = newStoreId(zip),
): Promise<OwnedCustomXmlPart> {
	const ownerRels = relationshipsPartFor(owner);
	const base = relationshipBaseOf(parseRelationships(await text(zip, ownerRels)));
	const created = await createPart(zip, xml, storeId, base);
	const relationshipId = await ensureRelationship(
		zip,
		ownerRels,
		`${base}/customXml`,
		relativeToOwner(owner, created.part),
	);
	return { ...created, relationshipIds: [relationshipId] };
}

/**
 * Gives `owner`'s part another content. A part that something else uses too stays as it is there:
 * the owner's relationships then lead to a copy with a store id of its own, `copyId`.
 */
export async function replaceCustomXmlPart(
	zip: JSZip,
	owner: string,
	item: OwnedCustomXmlPart,
	xml: string,
	copyId: string = newStoreId(zip),
): Promise<OwnedCustomXmlPart> {
	const root = parseCustomXml(xml);
	if (!(await hasOtherOwner(zip, owner, item.part))) {
		zip.file(item.part, xml);
		return { ...item, root: root.localName, namespace: root.namespaceURI ?? '' };
	}
	const ownerRels = relationshipsPartFor(owner);
	const rels = parseRelationships(await text(zip, ownerRels));
	const created = await createPart(zip, xml, copyId, relationshipBaseOf(rels));
	for (const id of item.relationshipIds) {
		const rel = rels.get(id);
		if (rel) rels.set(id, { ...rel, target: relativeToOwner(owner, created.part) });
	}
	zip.file(ownerRels, buildRelationshipsXml(rels));
	return { ...created, relationshipIds: item.relationshipIds };
}

/** `part` as a target relative to the folder of `from` (`customXml/item1.xml` from `word/`). */
function relativeToOwner(from: string, part: string): string {
	const depth = from.split('/').length - 1;
	return `${'../'.repeat(depth)}${part}`;
}

/** Whether a part other than `owner` relates to `part` too. */
export async function hasOtherOwner(zip: JSZip, owner: string, part: string): Promise<boolean> {
	for (const entry of zip.file(/\.rels$/u)) {
		const source = relationshipSource(entry.name);
		if (source === undefined || source === owner) continue;
		for (const rel of parseRelationships(await entry.async('string')).values())
			if (isInternal(rel, 'customXml') && resolvePartPath(source, rel.target) === part) return true;
	}
	return false;
}

/**
 * Drops `owner`'s relationships to the part. The part, its properties and their content types go
 * with it, unless another part (a copy of the slide) still uses it.
 */
export async function removeCustomXmlPart(
	zip: JSZip,
	owner: string,
	item: OwnedCustomXmlPart,
): Promise<void> {
	const rels = relationshipsPartFor(owner);
	const kept = parseRelationships(await text(zip, rels));
	for (const id of item.relationshipIds) kept.delete(id);
	zip.file(rels, buildRelationshipsXml(kept));
	if (await hasOtherOwner(zip, owner, item.part)) return;
	for (const part of [item.part, item.propsPart]) {
		if (!part) continue;
		zip.remove(part);
		await removeContentTypeOverride(zip, part);
	}
	zip.remove(relationshipsPartFor(item.part));
}
