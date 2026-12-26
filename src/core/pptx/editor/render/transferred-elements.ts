/**
 * Elements that a viewer in another window put on the clipboard of the system (`packElements`).
 *
 * Any page and any program can write to that clipboard, so nothing in the text is trusted. Its size
 * and the number of elements are bounded, every element gets the checks of one from a shared room,
 * and stricter ones where a room may name what the deck has: nothing here names a part of the open
 * package, nothing is read from elsewhere, and only links to the web and to mail addresses stay.
 *
 * @module render/transferred-elements
 */
import JSZip from 'jszip';
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { encodeBase64 } from '../../../digest/base64';
import { resolvePartPath } from '../../../opc/relationships';
import { buildXml } from '../../../xml/index';
import { createCopySource, type ElementCopySource } from '../../core/carried/copy-source';
import { detachConnectors, LEFT_OUT_REASONS, type LeftOutReason } from '../../core/carried/detach';
import {
	isCarriedPath,
	readCarried,
	writeCarried,
	type CarriedPart,
} from '../../core/carried/format';
import { readXmlPart, removeNodes } from '../../core/carried/gather';
import { extensionOf, relationshipKind } from '../../core/carried/part-kinds';
import {
	allElements,
	isTransferLink,
	isTransferPart,
	MAX_TRANSFER_ELEMENTS,
	MAX_TRANSFER_LENGTH,
	packElements as pack,
	TRANSFER_TYPES,
} from '../../core/carried/transfer';
import { findActing, isShowAction } from '../../core/core/runtime/acting-content';
import { elementRelationshipIds } from '../../core/core/runtime/element-relationship-ids';
import { dropInvalidMarkupNames, isMarkupField } from '../../core/core/runtime/shared-markup-names';
import { parseDataUrlToBytes } from '../../core/utils/data-url-utils';
import { type RemoteValueRejection, sanitizeRemoteElements } from './collaboration-remote-values';
import { getBuiltinTableStyle } from './table-style-builtins';

/** `elements`, copied from `source`, as text for another window; `undefined` when they cannot go. */
export const packElements = (
	elements: readonly PptxElement[],
	source: ElementCopySource,
): Promise<string | undefined> =>
	pack(elements, source, (styleId) => getBuiltinTableStyle(styleId) !== undefined);

/** Elements from another window, checked, with what a paste needs to make them part of a deck. */
export interface TransferredElements {
	readonly elements: PptxElement[];
	/** What the copy or the checks left out. */
	readonly leftOut: readonly LeftOutReason[];
	/** Stands for the file they came from, of which nothing is known here. */
	readonly source: ElementCopySource;
}

type Fields = Record<string, unknown>;

const isFields = (value: unknown): value is Fields =>
	typeof value === 'object' && value !== null && !Array.isArray(value);

/** A source of which nothing is found, so that no id is looked up in the open deck. */
const NO_SOURCE = 'carried/none/source.xml';
const BOX = ['x', 'y', 'width', 'height'] as const;
/** Levels of groups, and of anything else in an element. */
const MAX_DEPTH = 200;

/** Whether `values` are elements of known kinds with a place, no more than `room` has left. */
function areElements(values: unknown, room: { left: number }, depth = 0): values is Fields[] {
	if (!Array.isArray(values) || depth > 32) return false;
	room.left -= values.length;
	if (room.left < 0) return false;
	return values.every(
		(value: unknown) =>
			isFields(value) &&
			typeof value.type === 'string' &&
			TRANSFER_TYPES.has(value.type) &&
			BOX.every((key) => Number.isFinite(value[key])) &&
			(value.type === 'group'
				? areElements(value.children, room, depth + 1)
				: value.children === undefined),
	);
}

/** Fields whose text can name a file, or be one. */
const RESOURCE_FIELD = /(?:path|data|url|image|src|target)$/iu;
/** The outline of a shape is none, though its field is named like one. */
const NO_RESOURCE: ReadonlySet<string> = new Set(['pathData', 'clipPath']);

const isOwnPart = (value: string): boolean =>
	isCarriedPath(value.replace(/^\//u, '')) && !/\.\.|\\/u.test(value);

/** Whether the workbook of a chart is among the parts of the element. */
function isOwnWorkbook({ chartPartPath: part }: Fields, workbook: unknown): boolean {
	if (!isFields(workbook) || typeof part !== 'string') return false;
	const { targetPath: target, isExternal } = workbook;
	return (
		typeof target === 'string' &&
		!isExternal &&
		!/[:\\]/u.test(target) &&
		isOwnPart(resolvePartPath(part, target))
	);
}

/** Take out every name of a file that the element does not bring, and every binary value. */
function dropForeignFiles(value: Fields | unknown[], drop: () => void, depth = 0): void {
	if (depth > MAX_DEPTH) throw new Error('Too deep');
	const record = value as Fields;
	const remove = (key: string): void => {
		delete record[key];
		drop();
	};
	for (const [key, child] of Object.entries(value)) {
		if (key === 'embeddedWorkbookData') remove(key);
		else if (key === 'externalData') {
			// Without its workbook a chart keeps the numbers that it shows.
			if (!isOwnWorkbook(record, child)) remove(key);
		} else if (typeof child === 'object' && child !== null) {
			if (!isMarkupField(key)) dropForeignFiles(child as Fields, drop, depth + 1);
		} else if (
			typeof child === 'string' &&
			// A single word is a choice, such as what a layout applies to, and no name of a file.
			/[./:\\]/u.test(child) &&
			key !== 'relationshipSourcePath' &&
			RESOURCE_FIELD.test(key) &&
			!NO_RESOURCE.has(key) &&
			!/^data:/iu.test(child) &&
			!isOwnPart(child) &&
			// The address that an action opens; `findActing` answers for it.
			!(key === 'url' && isTransferLink(child))
		)
			remove(key);
	}
}

/** The carried parts of an element that may be here, or `undefined` for a text that is none. */
function checkedParts(text: string, drop: () => void): string | undefined {
	const read = readCarried(text);
	if (!read) return undefined;
	const { header } = read;
	const mayStay = ({ type, part }: { type: string; part: string }): boolean => {
		const stays = isOwnPart(part) && isTransferPart(type, part);
		if (!stays) drop();
		return stays;
	};
	const parts: CarriedPart[] = [];
	for (const part of read.parts.values()) {
		if (!mayStay(part)) continue;
		const relations = part.relations?.filter(mayStay);
		if (part.field || extensionOf(part.part) !== 'xml') {
			parts.push({ ...part, relations });
			continue;
		}
		// A save looks at the rest of the XML; what starts something stays out from the beginning.
		const bytes = parseDataUrlToBytes(`data:text/xml;base64,${part.data}`)?.bytes;
		const xml = bytes && readXmlPart(bytes);
		const removed =
			xml &&
			removeNodes(
				xml.document,
				() => false,
				(action) => !isShowAction(action),
			);
		if (!removed) {
			drop();
			continue;
		}
		if (removed.count > 0) drop();
		const data =
			removed.count > 0
				? encodeBase64(new TextEncoder().encode(buildXml(xml.document)))
				: part.data;
		parts.push({ ...part, relations, data });
	}
	const links = header.links.filter(({ type, target }) => {
		const stays = relationshipKind(type) === 'hyperlink' && isTransferLink(target);
		if (!stays) drop();
		return stays;
	});
	return writeCarried({ ...header, relations: header.relations.filter(mayStay), links }, parts);
}

/** Bind the ids of `element` to what it carries, so that none is looked up in this deck. */
function bindToOwnParts(element: PptxElement, drop: () => void): void {
	const { carriedParts, relationshipSourcePath: source } = element as {
		carriedParts?: unknown;
		relationshipSourcePath?: unknown;
	};
	if (carriedParts !== undefined) {
		const parts = typeof carriedParts === 'string' ? checkedParts(carriedParts, drop) : undefined;
		if (parts === undefined) {
			drop();
			delete element.carriedParts;
		} else element.carriedParts = parts;
	}
	if (typeof source === 'string' && isOwnPart(source)) return;
	if (element.carriedParts !== undefined || elementRelationshipIds(element).size > 0)
		element.relationshipSourcePath = NO_SOURCE;
	else delete element.relationshipSourcePath;
}

/**
 * The elements in `text`, which came over the clipboard; `undefined` when it holds none that can be
 * taken. Never throws.
 */
export function readTransferredElements(text: string): TransferredElements | undefined {
	if (text.length === 0 || text.length > MAX_TRANSFER_LENGTH) return undefined;
	try {
		const value: unknown = JSON.parse(text);
		if (!isFields(value) || value.v !== 1) return undefined;
		const { elements: values, leftOut: said } = value;
		if (!areElements(values, { left: MAX_TRANSFER_ELEMENTS }) || values.length === 0)
			return undefined;
		const leftOut = new Set<LeftOutReason>(
			LEFT_OUT_REASONS.filter((reason) => Array.isArray(said) && said.includes(reason)),
		);
		const drop = (): void => void leftOut.add('part');
		const rejected: RemoteValueRejection[] = [];
		// The checks work on a slide; this one only holds the elements.
		const slide = {
			id: 'clipboard',
			elements: sanitizeRemoteElements(values, rejected),
		} as PptxSlide;
		if (rejected.length > 0 || dropInvalidMarkupNames([slide]).length > 0) drop();
		for (const finding of findActing(slide)) {
			finding.remove(() => false);
			drop();
		}
		for (const element of slide.elements) dropForeignFiles(element as unknown as Fields, drop);
		for (const element of allElements(slide.elements)) bindToOwnParts(element, drop);
		detachConnectors(slide.elements);
		if (slide.elements.length === 0) return undefined;
		const source = createCopySource({
			zip: new JSZip(),
			removed: new Map(),
			pictures: new Map(),
			charts: new Map(),
		});
		return { elements: slide.elements, leftOut: [...leftOut], source };
	} catch {
		// Not what it says it is; the paste takes the text or the picture.
		return undefined;
	}
}
