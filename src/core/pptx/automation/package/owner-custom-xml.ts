/**
 * Custom XML parts of a presentation, a slide, a layout or a master. The presentation relates to
 * its parts; every other part also names them in its customer data list (`p:custData`).
 */
import type JSZip from 'jszip';

import {
	addCustomXmlPart,
	matchesCustomXmlPart,
	parseCustomXml,
	readCustomXmlParts,
	removeCustomXmlPart,
	replaceCustomXmlPart,
	requireOneCustomXmlRef,
	singleCustomXmlPart,
	type CustomXmlPart,
	type CustomXmlPartRef,
	type OwnedCustomXmlPart,
} from '../../../opc/custom-xml-parts';
import { openZip } from '../../../opc/zip-limits';
import { NS, buildXml, first, parseXml, relAttr, type XmlElement } from '../../../xml/index';
import { normalizeNamespaceUri, toStrictNamespaceUri } from '../../../xml/strict-namespace-map';
import { createPresentationElement, removeIfEmpty } from '../../core/utils/cust-data-list-dom';
import { OwnerDocument, PRESENTATION_PART, readSlideParts } from './part-owner';

const generate = (zip: JSZip) => zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });

export async function addOwnerCustomXml(
	zip: JSZip,
	part: string,
	xml: string,
	storeId?: string,
): Promise<OwnedCustomXmlPart> {
	const owner = part === PRESENTATION_PART ? undefined : await OwnerDocument.open(zip, { part });
	const added = await addCustomXmlPart(zip, part, xml, storeId);
	if (owner) {
		const element = createPresentationElement(owner.doc, owner.container, 'custData');
		element.setAttributeNS(NS.r, 'r:id', added.relationshipIds[0] ?? '');
		const list = owner.list();
		list.insertBefore(element, first(list, 'tags', NS.p) ?? null);
		owner.save();
	}
	return added;
}

/** Strict files have namespaces of their own for the elements and for `r:id`. */
const isPresentationMl = ({ namespaceURI }: XmlElement) =>
	normalizeNamespaceUri(namespaceURI ?? '') === NS.p;
const relationOf = (element: XmlElement): string =>
	relAttr(element, 'id') ?? element.getAttributeNS(toStrictNamespaceUri(NS.r), 'id') ?? '';

/** Removes the part and every entry that names it, those of the owner's shapes included. */
export async function removeOwnerCustomXml(
	zip: JSZip,
	part: string,
	item: OwnedCustomXmlPart,
): Promise<void> {
	const xml = await zip.file(part)?.async('string');
	if (xml?.includes('custData')) {
		const doc = parseXml(xml, { label: part });
		const stale = (Array.from(doc.getElementsByTagNameNS('*', 'custData')) as XmlElement[]).filter(
			(element) => isPresentationMl(element) && item.relationshipIds.includes(relationOf(element)),
		);
		for (const element of stale) {
			const list = element.parentNode as XmlElement;
			list.removeChild(element);
			removeIfEmpty(list);
		}
		if (stale.length > 0) zip.file(part, buildXml(doc));
	}
	await removeCustomXmlPart(zip, part, item);
}

async function partOf(zip: JSZip, slideIndex: number | undefined): Promise<string> {
	if (slideIndex === undefined) return PRESENTATION_PART;
	const slides = await readSlideParts(zip);
	const slide = slides[slideIndex];
	if (!slide)
		throw new Error(`Slide index ${slideIndex} out of range (0 to ${slides.length - 1}).`);
	return slide.part;
}

const publicView = ({ relationshipIds: _ids, propsPart: _props, ...item }: OwnedCustomXmlPart) =>
	item;

export interface PptxCustomXmlPartView extends CustomXmlPart {
	/** The part's XML, when it was asked for. */
	xml?: string;
}

/** The custom XML parts of the presentation, or of one slide; with `ref`, that part and its XML. */
export async function listPptxCustomXmlParts(
	bytes: Uint8Array,
	options: CustomXmlPartRef & { slideIndex?: number | undefined } = {},
): Promise<PptxCustomXmlPartView[]> {
	const zip = await openZip(bytes);
	const items = await readCustomXmlParts(zip, await partOf(zip, options.slideIndex));
	if (options.namespace === undefined && options.storeId === undefined)
		return items.map(publicView);
	requireOneCustomXmlRef(options);
	return Promise.all(
		items
			.filter((item) => matchesCustomXmlPart(item, options))
			.map(async (item) => ({
				...publicView(item),
				xml: (await zip.file(item.part)?.async('string')) ?? '',
			})),
	);
}

/**
 * Replaces the part with the namespace of `xml`'s root, or adds one. The store id is kept, unless
 * another slide uses the part too: that slide keeps it, and this one gets a copy with its own id.
 */
export async function setPptxCustomXmlPart(
	bytes: Uint8Array,
	xml: string,
	slideIndex?: number,
): Promise<{ bytes: Uint8Array } & CustomXmlPart> {
	const root = parseCustomXml(xml);
	const zip = await openZip(bytes);
	const part = await partOf(zip, slideIndex);
	const existing = singleCustomXmlPart(await readCustomXmlParts(zip, part), {
		namespace: root.namespaceURI ?? '',
	});
	const item = existing
		? await replaceCustomXmlPart(zip, part, existing, xml)
		: await addOwnerCustomXml(zip, part, xml);
	return { bytes: await generate(zip), ...publicView(item) };
}

/** Removes the custom XML part named by its root namespace or its store id. */
export async function removePptxCustomXmlPart(
	bytes: Uint8Array,
	ref: CustomXmlPartRef,
	slideIndex?: number,
): Promise<{ bytes: Uint8Array } & CustomXmlPart> {
	requireOneCustomXmlRef(ref);
	const zip = await openZip(bytes);
	const part = await partOf(zip, slideIndex);
	const item = singleCustomXmlPart(await readCustomXmlParts(zip, part), ref);
	if (!item) throw new Error('No custom XML part matches');
	await removeOwnerCustomXml(zip, part, item);
	return { bytes: await generate(zip), ...publicView(item) };
}
