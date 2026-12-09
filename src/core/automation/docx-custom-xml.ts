import type JSZip from 'jszip';
import { createOfficeGuid } from '../crypto/uuid';
import { BIBLIOGRAPHY_NS } from '../docx/bibliography-part';
import {
	bindMainDocumentPart,
	locateMainDocumentPart,
	mainDocumentPart,
	readDocumentRelationships,
	resolveInternalTarget,
} from '../docx/package-parts';
import { parseXml, type XmlElement } from '../docx/xml';
import {
	buildRelationshipsXml,
	ensureContentTypeOverride,
	ensureRelationship,
	parseRelationships,
	relationshipsPartFor,
	removeContentTypeOverride,
	resolvePartPath,
} from '../opc/index';
import { saveEnvironmentOf } from '../opc/reproducible';
import { openZip } from '../opc/zip-limits';

/**
 * Headless Word custom XML parts (`customXml/itemN.xml`), shared by MCP and others: the data an
 * application stores in a document and reads back, and that data-bound content controls show.
 * A part is named by its root element's namespace; its store id (`ds:itemID`) is what
 * `w:dataBinding` refers to.
 */

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CUSTOM_XML_TYPE = `${REL}/customXml`;
const PROPS_TYPE = `${REL}/customXmlProps`;
const DATASTORE = 'http://schemas.openxmlformats.org/officeDocument/2006/customXml';
const PROPS_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml';
/** The largest part `setDocxCustomXmlPart` writes, in UTF-16 code units. */
export const CUSTOM_XML_PART_LIMIT = 1_000_000;

export interface DocxCustomXmlPart {
	part: string;
	/** The root element's namespace, empty when it has none. */
	namespace: string;
	root: string;
	/** `ds:itemID` of its properties part, which data bindings name; absent without one. */
	storeId?: string;
	/** `ds:schemaRef` URIs of its properties part. */
	schemas: string[];
	/** Content controls of the main document bound to it (`w:dataBinding`). */
	boundControls: number;
}

interface Item extends DocxCustomXmlPart {
	relationshipId: string;
	propsPart?: string;
}

const text = (zip: JSZip, part: string) => zip.file(part)?.async('string');

/** The store ids of the main document's data bindings, upper case, one per binding. */
async function bindings(zip: JSZip): Promise<string[]> {
	const xml = (await text(zip, mainDocumentPart(zip))) ?? '';
	return Array.from(
		xml.matchAll(/<(?:\w+:)?dataBinding\b[^>]*?\b(?:\w+:)?storeItemID\s*=\s*["']([^"']*)["']/gu),
		(match) => match[1]!.toUpperCase(),
	);
}

/** The root element of a part, or undefined when it cannot be parsed (it is listed without it). */
function rootOf(xml: string): XmlElement | undefined {
	try {
		return parseXml(xml).documentElement;
	} catch {
		return undefined;
	}
}

async function readItems(zip: JSZip): Promise<Item[]> {
	bindMainDocumentPart(zip, await locateMainDocumentPart(zip));
	const bound = await bindings(zip);
	const items: Item[] = [];
	for (const rel of (await readDocumentRelationships(zip)).values()) {
		if (rel.type !== CUSTOM_XML_TYPE || rel.mode !== 'Internal') continue;
		const part = resolveInternalTarget(rel.target);
		const xml = await text(zip, part);
		if (xml === undefined) continue;
		const root = rootOf(xml);
		const props = [...parseRelationships(await text(zip, relationshipsPartFor(part))).values()]
			.filter((item) => item.type === PROPS_TYPE && item.mode === 'Internal')
			.map((item) => resolvePartPath(part, item.target))[0];
		const propsXml = props && (await text(zip, props));
		const store = propsXml ? rootOf(propsXml) : undefined;
		const storeId = store?.getAttributeNS(DATASTORE, 'itemID') || undefined;
		const schemas = store ? Array.from(store.getElementsByTagNameNS(DATASTORE, 'schemaRef')) : [];
		items.push({
			part,
			namespace: root?.namespaceURI ?? '',
			root: root?.localName ?? '',
			...(storeId && { storeId }),
			schemas: schemas.flatMap((ref) => ref.getAttributeNS(DATASTORE, 'uri') || []),
			boundControls: storeId ? bound.filter((id) => id === storeId.toUpperCase()).length : 0,
			relationshipId: rel.id,
			...(props && { propsPart: props }),
		});
	}
	return items;
}

const publicView = ({ relationshipId: _id, propsPart: _props, ...item }: Item) => item;

/** The custom XML parts of a Word document, with their namespace, store id and bound controls. */
export async function listDocxCustomXmlParts(bytes: Uint8Array): Promise<DocxCustomXmlPart[]> {
	return (await readItems(await openZip(bytes))).map(publicView);
}

const generate = (zip: JSZip) => zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

/** The one part `match` selects, or why there is none. */
function single(items: readonly Item[], match: (item: Item) => boolean): Item | undefined {
	const found = items.filter(match);
	if (found.length > 1) throw new Error('Several custom XML parts match: name one by its storeId');
	return found[0];
}

/**
 * Replaces the custom XML part whose root has the namespace of `xml`'s root (its store id, and so
 * its data bindings, kept), or adds one with a new store id. `xml` must be well-formed, at most
 * `CUSTOM_XML_PART_LIMIT` long, UTF-8, without a DTD or entity declarations, and its root must have
 * a namespace. The bibliography part belongs to the document's sources and is refused.
 */
export async function setDocxCustomXmlPart(bytes: Uint8Array, xml: string) {
	if (xml.length > CUSTOM_XML_PART_LIMIT)
		throw new Error(`A custom XML part is at most ${CUSTOM_XML_PART_LIMIT} characters`);
	const encoding = /^\s*<\?xml[^>]*\bencoding\s*=\s*["']([^"']*)["']/u.exec(xml)?.[1];
	if (encoding && !/^utf-?8$/iu.test(encoding))
		throw new Error('A custom XML part is written as UTF-8: drop or fix its encoding declaration');
	// Refuses a DTD and entity declarations, and markup past the element and depth limits.
	const root = parseXml(xml).documentElement;
	const namespace = root.namespaceURI ?? '';
	if (!namespace) throw new Error('The root element needs a namespace: it names the part');
	if (namespace === BIBLIOGRAPHY_NS)
		throw new Error('The bibliography part holds the document sources and is not set here');
	const zip = await openZip(bytes);
	const items = await readItems(zip);
	const existing = single(items, (item) => item.namespace === namespace);
	if (existing) {
		zip.file(existing.part, xml);
		return { bytes: await generate(zip), ...publicView({ ...existing, root: root.localName }) };
	}
	let number = 1;
	while (
		zip.file(`customXml/item${number}.xml`) ||
		zip.file(`customXml/itemProps${number}.xml`) ||
		zip.file(`customXml/_rels/item${number}.xml.rels`)
	)
		number++;
	const part = `customXml/item${number}.xml`;
	const props = `customXml/itemProps${number}.xml`;
	const storeId = createOfficeGuid(saveEnvironmentOf(zip).ids);
	const uri = namespace.replace(/&/gu, '&amp;').replace(/"/gu, '&quot;').replace(/</gu, '&lt;');
	zip.file(part, xml);
	zip.file(
		props,
		`<?xml version="1.0" encoding="UTF-8" standalone="no"?><ds:datastoreItem xmlns:ds="${DATASTORE}" ds:itemID="${storeId}"><ds:schemaRefs><ds:schemaRef ds:uri="${uri}"/></ds:schemaRefs></ds:datastoreItem>`,
	);
	const main = mainDocumentPart(zip);
	await ensureRelationship(
		zip,
		relationshipsPartFor(main),
		CUSTOM_XML_TYPE,
		relativeTarget(main, part),
	);
	await ensureRelationship(zip, relationshipsPartFor(part), PROPS_TYPE, `itemProps${number}.xml`);
	await ensureContentTypeOverride(zip, props, PROPS_CONTENT_TYPE);
	// An `xml` part takes its type from the package's `Default`; Word always writes one.
	const types = (await text(zip, '[Content_Types].xml')) ?? '';
	if (!/<Default\b[^>]*\bExtension\s*=\s*["']xml["']/iu.test(types))
		await ensureContentTypeOverride(zip, part, 'application/xml');
	return {
		bytes: await generate(zip),
		part,
		namespace,
		root: root.localName,
		storeId,
		schemas: [namespace],
		boundControls: 0,
	};
}

/** `part` as a target relative to the folder of `from` (`customXml/item1.xml` from `word/`). */
function relativeTarget(from: string, part: string): string {
	const depth = from.split('/').length - 1;
	return `${'../'.repeat(depth)}${part}`;
}

/**
 * Removes the custom XML part named by its root `namespace` or its `storeId`, with its properties
 * part and relationships. A part that content controls are bound to is refused: their bindings
 * would name a store the document no longer has.
 */
export async function removeDocxCustomXmlPart(
	bytes: Uint8Array,
	ref: { namespace?: string | undefined; storeId?: string | undefined },
) {
	if ((ref.namespace === undefined) === (ref.storeId === undefined))
		throw new Error('Name the part by its namespace or by its storeId, not both');
	const zip = await openZip(bytes);
	const item = single(await readItems(zip), (candidate) =>
		ref.storeId !== undefined
			? candidate.storeId?.toUpperCase() === ref.storeId.toUpperCase()
			: candidate.namespace === ref.namespace,
	);
	if (!item) throw new Error('No custom XML part matches');
	if (item.boundControls)
		throw new Error(
			`${item.boundControls} content control(s) are bound to this part: unwrap those controls first`,
		);
	const rels = relationshipsPartFor(mainDocumentPart(zip));
	const kept = parseRelationships(await text(zip, rels));
	kept.delete(item.relationshipId);
	zip.file(rels, buildRelationshipsXml(kept));
	for (const part of [item.part, item.propsPart]) {
		if (!part) continue;
		zip.remove(part);
		await removeContentTypeOverride(zip, part);
	}
	zip.remove(relationshipsPartFor(item.part));
	return { bytes: await generate(zip), ...publicView(item) };
}
