/**
 * The objects of a notes page that another person of a shared deck has in their file and this one
 * does not: their markup, with the pictures put into this package.
 *
 * @module core/carried/notes-objects
 */
import type JSZip from 'jszip';

import { allocatePartName } from '../../../opc/clone-part-graph';
import { ensureContentTypeOverride } from '../../../opc/package';
import {
	elementRelationshipIds,
	renameElementRelationshipIds,
} from '../core/runtime/element-relationship-ids';
import { withAuthoredParagraphOrder } from '../core/runtime/paragraph-sibling-order';
import type { CompatibilityWarningInput } from '../services';
import type { PptxElement, PptxSlide, XmlObject } from '../types';
import { deepCloneData } from '../utils/clone-utils';
import { fetchUrlToBytes, parseDataUrlToBytes } from '../utils/data-url-utils';
import { newPicturePart } from '../utils/new-picture-parts';
import type { NotesObjects } from '../utils/shared-model';
import { SHARED_PART_LEFT_OUT } from './copy-source';
import { detach, type LeftOutReason } from './detach';
import { elementName } from './element-name';
import { readCarried } from './format';
import { extensionOf, mayLinkOut, partKind, relationshipKind } from './part-kinds';

const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

const blipOf = (node: XmlObject | undefined): XmlObject | undefined =>
	(node?.['p:blipFill'] as XmlObject | undefined)?.['a:blip'] as XmlObject | undefined;

/** The URL of the picture `id` leads to: what is shown of it, or what the room sent. */
function pictureUrl(element: PptxElement, id: string): string | undefined {
	const { imageData } = element as { imageData?: unknown };
	if (typeof imageData === 'string') return imageData;
	const read = readCarried(element.carriedParts);
	const root = read?.header.relations.find((relation) => relation.id === id);
	const part = root && read?.parts.get(root.part);
	if (!part?.data || relationshipKind(part.type) !== 'image') return undefined;
	const type = partKind(part.type, part.part)?.types[extensionOf(part.part)];
	return type && `data:${type};base64,${part.data}`;
}

async function putPicture(zip: JSZip, url: string | undefined): Promise<string | undefined> {
	if (url === undefined) return undefined;
	const found =
		parseDataUrlToBytes(url) ??
		(await fetchUrlToBytes(url, { allowedSchemes: new Set(['blob:']) }));
	const extension = found?.extension ?? '';
	const type = partKind(IMAGE, `image.${extension}`)?.types[extension];
	if (!found?.bytes.length || !type) return undefined;
	const part = newPicturePart(zip, found.bytes, extension, () =>
		allocatePartName(new Set(Object.keys(zip.files)), `ppt/media/image1.${extension}`),
	);
	await ensureContentTypeOverride(zip, part, type);
	return part;
}

const child = (node: XmlObject | undefined, tag: string): XmlObject | undefined =>
	node?.[tag] as XmlObject | undefined;

const properties = (node: XmlObject | undefined): XmlObject | undefined =>
	child(node, 'p:nvSpPr') ?? child(node, 'p:nvPicPr');

const nodeId = (node: XmlObject | undefined): string =>
	String(child(properties(node), 'p:cNvPr')?.['@_id'] ?? '');

/** The slide picture and the notes are on every page. */
function isPageHolder(node: XmlObject | undefined): boolean {
	const placeholder = child(child(node, 'p:nvSpPr'), 'p:nvPr')?.['p:ph'];
	if (placeholder === undefined || placeholder === null) return false;
	const type = String((placeholder as XmlObject)['@_type'] ?? '').toLowerCase();
	return type === '' || type === 'body' || type === 'sldimg';
}

/** The objects of the notes page of `slide`, the slide with this `number` in the deck. */
export function notesObjectsOf(slide: PptxSlide, number: number): NotesObjects | undefined {
	// One that was made in the editor has no markup.
	const shapes = (slide.notesShapes ?? []).filter(
		({ rawXml }) => nodeId(rawXml) !== '' && !isPageHolder(rawXml),
	);
	if (shapes.length === 0) return undefined;
	return (known, tree) => {
		const here = new Set(
			[tree?.['p:sp'], tree?.['p:pic']].flat().map((node) => nodeId(node as XmlObject)),
		);
		const elements = shapes.filter(
			({ id, rawXml }) => !known?.has(id) && !here.has(nodeId(rawXml)),
		);
		if (elements.length === 0) return undefined;
		return (zip, relationships, report) =>
			bring(slide, number, elements, zip, relationships, report);
	};
}

async function bring(
	slide: PptxSlide,
	number: number,
	elements: readonly PptxElement[],
	zip: JSZip,
	relationships: XmlObject[],
	report: (warning: CompatibilityWarningInput) => void,
): Promise<ReadonlyMap<PptxElement, XmlObject>> {
	const nodes = new Map<PptxElement, XmlObject>();
	const used = new Set(relationships.map((entry) => String(entry['@_Id'])));
	const add = (entry: XmlObject): string => {
		let n = 1;
		while (used.has(`rId${n}`)) n += 1;
		used.add(`rId${n}`);
		relationships.push({ '@_Id': `rId${n}`, ...entry });
		return `rId${n}`;
	};
	for (const element of elements) {
		const copy = deepCloneData(element);
		const picture = blipOf(copy.rawXml)?.['@_r:embed'];
		const links = readCarried(copy.carriedParts)?.header.links ?? [];
		const renames = new Map<string, string>();
		const gone = new Map<string, LeftOutReason>();
		for (const id of elementRelationshipIds(copy)) {
			const part = id === picture ? await putPicture(zip, pictureUrl(copy, id)) : undefined;
			const link = links.find((other) => other.from === undefined && other.id === id);
			if (part)
				renames.set(
					id,
					add({
						'@_Type': IMAGE,
						'@_Target': `../media/${part.slice(part.lastIndexOf('/') + 1)}`,
					}),
				);
			else if (link && mayLinkOut(link.type))
				renames.set(
					id,
					add({ '@_Type': link.type, '@_Target': link.target, '@_TargetMode': 'External' }),
				);
			else gone.set(id, 'part');
		}
		// Slides are not told apart here: a jump to one of them goes.
		const { element: kept, reasons } = detach(copy, gone, true);
		if (kept) renameElementRelationshipIds(kept, renames);
		const node = kept?.rawXml && (withAuthoredParagraphOrder(kept.rawXml) as XmlObject);
		if (reasons.size > 0 || !node)
			report({
				code: SHARED_PART_LEFT_OUT,
				message: `Element '${element.id}' of the notes page could not be saved whole.`,
				scope: 'save',
				slideId: slide.id,
				elementId: element.id,
				place: { slide: number, name: elementName(element) },
			});
		if (node && child(properties(node), 'p:cNvPr')) nodes.set(element, node);
	}
	return nodes;
}
