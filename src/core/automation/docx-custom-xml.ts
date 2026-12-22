import type JSZip from 'jszip';
import { BIBLIOGRAPHY_NS } from '../docx/bibliography-part';
import {
	bindMainDocumentPart,
	locateMainDocumentPart,
	mainDocumentPart,
} from '../docx/package-parts';
import {
	addCustomXmlPart,
	parseCustomXml,
	readCustomXmlParts,
	removeCustomXmlPart,
	requireOneCustomXmlRef,
	singleCustomXmlPart,
	type CustomXmlPart,
	type CustomXmlPartRef,
	type OwnedCustomXmlPart,
} from '../opc/custom-xml-parts';
import { openZip } from '../opc/zip-limits';

export { CUSTOM_XML_PART_LIMIT } from '../opc/custom-xml-limit';

/**
 * Headless Word custom XML parts (`customXml/itemN.xml`), shared by MCP and others: the data an
 * application stores in a document and reads back, and that data-bound content controls show.
 * A part is named by its root element's namespace; its store id (`ds:itemID`) is what
 * `w:dataBinding` refers to. The package work is `opc/custom-xml-parts`, which PowerPoint shares.
 */

export interface DocxCustomXmlPart extends CustomXmlPart {
	/** Content controls of the main document bound to it (`w:dataBinding`). */
	boundControls: number;
}

type Item = OwnedCustomXmlPart & DocxCustomXmlPart;

const text = (zip: JSZip, part: string) => zip.file(part)?.async('string');

/** The store ids of the main document's data bindings, upper case, one per binding. */
async function bindings(zip: JSZip): Promise<string[]> {
	const xml = (await text(zip, mainDocumentPart(zip))) ?? '';
	return Array.from(
		xml.matchAll(/<(?:\w+:)?dataBinding\b[^>]*?\b(?:\w+:)?storeItemID\s*=\s*["']([^"']*)["']/gu),
		(match) => match[1]!.toUpperCase(),
	);
}

async function readItems(zip: JSZip): Promise<Item[]> {
	bindMainDocumentPart(zip, await locateMainDocumentPart(zip));
	const bound = await bindings(zip);
	return (await readCustomXmlParts(zip, mainDocumentPart(zip))).map((item) => ({
		...item,
		boundControls: item.storeId
			? bound.filter((id) => id === item.storeId!.toUpperCase()).length
			: 0,
	}));
}

const publicView = ({ relationshipIds: _ids, propsPart: _props, ...item }: Item) => item;

/** The custom XML parts of a Word document, with their namespace, store id and bound controls. */
export async function listDocxCustomXmlParts(bytes: Uint8Array): Promise<DocxCustomXmlPart[]> {
	return (await readItems(await openZip(bytes))).map(publicView);
}

const generate = (zip: JSZip) => zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

/**
 * Replaces the custom XML part whose root has the namespace of `xml`'s root (its store id, and so
 * its data bindings, kept), or adds one with a new store id. `xml` must pass `parseCustomXml`. The
 * bibliography part belongs to the document's sources and is refused.
 */
export async function setDocxCustomXmlPart(bytes: Uint8Array, xml: string) {
	const root = parseCustomXml(xml);
	const namespace = root.namespaceURI ?? '';
	if (namespace === BIBLIOGRAPHY_NS)
		throw new Error('The bibliography part holds the document sources and is not set here');
	const zip = await openZip(bytes);
	const existing = singleCustomXmlPart(await readItems(zip), { namespace });
	if (existing) {
		zip.file(existing.part, xml);
		return { bytes: await generate(zip), ...publicView({ ...existing, root: root.localName }) };
	}
	const added = await addCustomXmlPart(zip, mainDocumentPart(zip), xml);
	return { bytes: await generate(zip), ...publicView({ ...added, boundControls: 0 }) };
}

/**
 * Removes the custom XML part named by its root `namespace` or its `storeId`, with its properties
 * part and relationships. A part that content controls are bound to is refused: their bindings
 * would name a store the document no longer has.
 */
export async function removeDocxCustomXmlPart(bytes: Uint8Array, ref: CustomXmlPartRef) {
	requireOneCustomXmlRef(ref);
	const zip = await openZip(bytes);
	const item = singleCustomXmlPart(await readItems(zip), ref);
	if (!item) throw new Error('No custom XML part matches');
	if (item.boundControls)
		throw new Error(
			`${item.boundControls} content control(s) are bound to this part: unwrap those controls first`,
		);
	await removeCustomXmlPart(zip, mainDocumentPart(zip), item);
	return { bytes: await generate(zip), ...publicView(item) };
}
