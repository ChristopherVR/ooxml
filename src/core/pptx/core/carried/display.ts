/**
 * Give a copied element what it shows as inline data.
 *
 * An open file shows its pictures and clips by URLs of the page, which end with that file, and by
 * part paths, which name other parts in the next one. A pasted element holds the bytes instead, as
 * one inserted from the device does.
 *
 * @module core/carried/display
 */
import { encodeBase64 } from '../../../digest/base64';
import { equalByteSlices } from '../../../opc/byte-equality';
import { decodeTiffToPngBlob } from '../core/runtime/tiff-to-png';
import type { ParsedTableStyleFill, PptxElement } from '../types';
import { fetchUrlToBytes, parseDataUrlToBytes } from '../utils/data-url-utils';
import { convertMetafilePreview } from '../utils/metafile-convert';
import { sharedFileSize } from '../utils/shared-file-size';
import { forceSvgStretchFill } from '../utils/svg-stretch-fill';
import { CARRIED_FIELDS, isMarkupField, type CarriedField } from './format';
import { extensionOf, partKind } from './part-kinds';

type Fields = Record<string, unknown>;

/** A larger clip is not taken along: a page cannot hold it as text a few times over. */
const MAX_INLINE_BYTES = 100 * 1024 * 1024;

const IMAGE = 'image';
/** The relationship that decides the content type of the bytes in a field. */
const FIELD_KINDS: Readonly<Record<string, string>> = { mediaData: 'media', modelData: 'model3d' };
/** Path fields with a data field next to them, on the element or on something nested in it. */
const SHOWN_PATHS: ReadonlySet<string> = new Set([
	'imagePath',
	'svgPath',
	'posterFramePath',
	'previewImagePath',
	'backgroundImageFillPath',
	'mediaPath',
	'modelPath',
]);

/** What may still come along; endless outside a shared session. */
export interface Allowance {
	/** Characters the session still takes of files and parts together. */
	left: number;
	/** The host keeps the files, so that only the parts count. */
	readonly hostStoresFiles?: boolean | undefined;
}

export interface ShownParts {
	bytes(part: string): Promise<Uint8Array | undefined>;
	readonly allowance: Allowance;
	/** The part behind a URL of the page. */
	partOf(url: string): string | undefined;
}

const inline = (type: string, bytes: Uint8Array): string =>
	`data:${type};base64,${encodeBase64(bytes)}`;

const buffer = (bytes: Uint8Array): ArrayBuffer => new Uint8Array(bytes).buffer;

/** A picture or clip as a `data:` URL that a page can show; undefined when it cannot. */
async function inlinePart(part: string, field: string, bytes: Uint8Array) {
	const extension = extensionOf(part);
	const kind = Object.hasOwn(FIELD_KINDS, field) ? FIELD_KINDS[field]! : IMAGE;
	const type = partKind(kind, part)?.types[extension];
	if (!type) return undefined;
	if (kind !== IMAGE) return inline(kind === 'model3d' ? 'model/gltf-binary' : type, bytes);
	if (extension === 'emf' || extension === 'wmf')
		return (await convertMetafilePreview(buffer(bytes))) ?? undefined;
	if (extension === 'svg')
		return inline(
			type,
			new TextEncoder().encode(forceSvgStretchFill(new TextDecoder().decode(bytes))),
		);
	if (type === 'image/tiff') {
		const png = await decodeTiffToPngBlob(buffer(bytes));
		if (png) return inline('image/png', new Uint8Array(await png.arrayBuffer()));
	}
	return inline(type, bytes);
}

/** The bytes behind a URL of this page, while the page still has it. */
export async function inlineUrl(url: string): Promise<string | undefined> {
	const found = await fetchUrlToBytes(url, { allowedSchemes: new Set(['blob:']) });
	if (!found || found.bytes.length > MAX_INLINE_BYTES) return undefined;
	const part = `file.${found.extension}`;
	const type = [IMAGE, 'media', 'model3d']
		.map((kind) => partKind(kind, part)?.types[found.extension])
		.find((candidate) => candidate !== undefined);
	return type && inline(type, found.bytes);
}

/**
 * Replace every page URL in `element` (a private copy) by inline data, and fill the data fields the
 * viewer has not read yet. Markup kept for the round trip holds no URLs of the page. False when a
 * file the element holds itself, one that was inserted and not saved yet, is too large to come along.
 */
export async function inlineShown(element: PptxElement, parts: ShownParts): Promise<boolean> {
	const seen = new WeakSet<object>();
	const { allowance } = parts;
	let whole = true;
	/** Show `url`, or nothing when it does not fit. */
	const keep = (owner: Fields, field: string, url: string | undefined): void => {
		const size = url && !allowance.hostStoresFiles ? sharedFileSize(url) : 0;
		if (url && size <= allowance.left) {
			owner[field] = url;
			allowance.left -= size;
		} else if (/^(?:blob|data):/u.test(String(owner[field]))) delete owner[field];
	};
	const fill = async (owner: Fields, field: string, part: string): Promise<void> => {
		const bytes = await parts.bytes(part);
		const most = allowance.hostStoresFiles ? Infinity : allowance.left;
		const fits = bytes && bytes.length <= Math.min(MAX_INLINE_BYTES, most);
		keep(owner, field, fits ? await inlinePart(part, field, bytes) : undefined);
	};
	const visit = async (value: unknown): Promise<void> => {
		if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return;
		if (seen.has(value)) return;
		seen.add(value);
		const owner = value as Fields;
		for (const [key, child] of Object.entries(owner)) {
			if (isMarkupField(key) || key === 'children') continue;
			// A table background picture names its part `path`, unlike every other picture.
			const image = key === 'tableFill' ? (child as ParsedTableStyleFill)?.image : undefined;
			if (image?.path && !image.data) await fill(image as Fields, 'data', image.path);
			if (typeof child !== 'string') {
				await visit(child);
				continue;
			}
			if (child.startsWith('blob:')) {
				const part = parts.partOf(child);
				if (part !== undefined) {
					await fill(owner, key, part);
					continue;
				}
				const url = await inlineUrl(child);
				const path = owner[key.replace(/(?:Data|Url)$/u, 'Path')];
				if (url) keep(owner, key, url);
				// The path of an edited picture still names the one before the edit.
				else if (typeof path === 'string' && !owner.imageDataEdited) await fill(owner, key, path);
				else delete owner[key];
			} else if (child.startsWith('data:')) {
				keep(owner, key, child);
				whole &&= owner[key] !== undefined;
			} else if (SHOWN_PATHS.has(key)) {
				const field = key.replace(/Path$/u, 'Data');
				if (!owner[field]) await fill(owner, field, child);
			} else if (/(?:url|^posterImage)$/iu.test(key) && child.startsWith('ppt/')) {
				// A picture the viewer could not show yet is named by its part.
				await fill(owner, key, child);
			}
		}
	};
	await visit(element);
	return whole;
}

/** The fields of `element` that hold exactly the bytes of the part named next to them. */
export async function heldParts(
	element: PptxElement,
	bytes: (part: string) => Promise<Uint8Array | undefined>,
	olePart: string | undefined,
): Promise<Map<string, CarriedField>> {
	const held = new Map<string, CarriedField>();
	const fields = element as unknown as Fields;
	for (const field of CARRIED_FIELDS) {
		const url = fields[field];
		const part = field === 'oleEmbeddedData' ? olePart : fields[field.replace(/Data$/u, 'Path')];
		if (typeof url !== 'string' || typeof part !== 'string' || held.has(part)) continue;
		const own = parseDataUrlToBytes(url)?.bytes;
		const source = own && (await bytes(part));
		if (source && equalByteSlices(own, source)) held.set(part, field);
	}
	return held;
}
