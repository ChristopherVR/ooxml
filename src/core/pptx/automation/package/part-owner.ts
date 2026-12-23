/**
 * Where a presentation keeps what is attached to one of its parts or shapes: the package part and,
 * inside it, the `p:custDataLst` that names tags and custom XML (ECMA-376 Part 1, 19.3.1.18). The
 * typed model does not hold these lists for shapes, so edits go through the shared XML DOM on the
 * saved package.
 */
import type JSZip from 'jszip';

import {
	parseRelationships,
	relationshipsPartFor,
	resolvePartPath,
} from '../../../opc/relationships';
import {
	NS,
	buildXml,
	elements,
	first,
	parseXml,
	relAttr,
	type XmlDocument,
	type XmlElement,
} from '../../../xml/index';
import {
	custDataContainer,
	ensureCustDataList,
	listChildren,
} from '../../core/utils/cust-data-list-dom';

export const PRESENTATION_PART = 'ppt/presentation.xml';

/** A package part, or one shape of it by its native `p:cNvPr/@id`. */
export interface PartOwner {
	part: string;
	shapeId?: string | undefined;
}

export interface SlidePart {
	/** `p:sldId/@id`. */
	id: string;
	part: string;
}

/** The slides of the package in presentation order. */
export async function readSlideParts(zip: JSZip): Promise<SlidePart[]> {
	const xml = await zip.file(PRESENTATION_PART)?.async('string');
	if (!xml) throw new Error('The package has no presentation part');
	const root = parseXml(xml, { label: PRESENTATION_PART }).documentElement;
	const rels = parseRelationships(
		await zip.file(relationshipsPartFor(PRESENTATION_PART))?.async('string'),
	);
	const list = elements(root).find((child) => child.localName === 'sldIdLst');
	return (list ? elements(list) : [])
		.filter((entry) => entry.localName === 'sldId')
		.flatMap((entry) => {
			const rel = rels.get(relAttr(entry, 'id') ?? '');
			if (!rel || rel.mode !== 'Internal') return [];
			const part = resolvePartPath(PRESENTATION_PART, rel.target);
			return zip.file(part) ? [{ id: entry.getAttribute('id') ?? '', part }] : [];
		});
}

/** The `p:nvPr` of the shape with that native id. */
function shapeProperties(doc: XmlDocument, shapeId: string): XmlElement | undefined {
	const cNvPr = (Array.from(doc.getElementsByTagNameNS(NS.p, 'cNvPr')) as XmlElement[]).find(
		(candidate) => candidate.getAttribute('id') === shapeId,
	);
	const parent = cNvPr?.parentNode as XmlElement | null | undefined;
	return parent ? first(parent, 'nvPr', NS.p) : undefined;
}

/** An owner's part opened for editing; `save` writes it back. */
export class OwnerDocument {
	private constructor(
		private readonly zip: JSZip,
		readonly owner: PartOwner,
		readonly doc: XmlDocument,
		/** The element whose `p:custDataLst` belongs to the owner. */
		readonly container: XmlElement,
	) {}

	static async open(zip: JSZip, owner: PartOwner): Promise<OwnerDocument> {
		const xml = await zip.file(owner.part)?.async('string');
		if (!xml) throw new Error(`The package has no part ${owner.part}`);
		const doc = parseXml(xml, { label: owner.part });
		const container =
			owner.shapeId === undefined ? custDataContainer(doc) : shapeProperties(doc, owner.shapeId);
		if (!container)
			throw new Error(
				owner.shapeId === undefined
					? `${owner.part} cannot hold tags or custom XML`
					: `${owner.part} has no shape ${owner.shapeId} that can hold tags`,
			);
		return new OwnerDocument(zip, owner, doc, container);
	}

	/** Like `open`, but undefined for a shape the part does not have yet. */
	static async find(zip: JSZip, owner: PartOwner): Promise<OwnerDocument | undefined> {
		if (owner.shapeId !== undefined) {
			const xml = await zip.file(owner.part)?.async('string');
			if (!xml || !shapeProperties(parseXml(xml, { label: owner.part }), owner.shapeId))
				return undefined;
		}
		return OwnerDocument.open(zip, owner);
	}

	/** The entries of one kind in the owner's list, without creating the list. */
	entries(kind: 'tags' | 'custData'): XmlElement[] {
		const list = first(this.container, 'custDataLst', NS.p);
		return list ? listChildren(list, kind) : [];
	}

	list(): XmlElement {
		return ensureCustDataList(this.doc, this.container);
	}

	save(): void {
		this.zip.file(this.owner.part, buildXml(this.doc));
	}
}
