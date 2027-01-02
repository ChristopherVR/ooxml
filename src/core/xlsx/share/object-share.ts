// A worksheet object is a checked Office package with a checked raster preview. Their hashes
// travel together, separately from the anchor. Paths and drawing XML belong to each local file.
import {
	embeddableOfficePackageFormat,
	isShareableOfficePackage,
} from '../../opc/embeddable-office-package';
import { sharedWeakMap } from '../../opc/shared-state';
import type { PartSpec } from '../collab/keyed';
import type { PictureMedia } from '../collab/picture-spec';
import type { EmbeddedObjectUpdate } from '../edit/local-object';
import { newAssetPart, sharedPictureAccepted } from '../media-part';
import type { DrawingObject, EmbeddedDocumentObject, Workbook } from '../model';
import { matchesOfficePackage } from '../read/local-object';
import { hasOnly, isAnchor, isOneOf, isRecord, sameJson } from './checks';
import { isXmlText } from './shape-grammar';

/** Leave room for the preview and the rest of the edit under the transport's 32 MiB limit. */
const MAX_DOCUMENT_BYTES = 16 * 1024 * 1024;
const MAX_OBJECTS = 512;
/** Reusing one tiny reference must not expand into unbounded duplicate files on save. */
const MAX_SHEET_BYTES = 32 * 1024 * 1024;

/** Count package parts, including separate copies of the same file, as a save would. */
class SheetAllowance {
	private left = MAX_OBJECTS;
	private remaining = MAX_SHEET_BYTES;

	get limit(): number {
		return this.left > 0 ? Math.min(this.remaining, MAX_DOCUMENT_BYTES) : 0;
	}

	take(bytes: Uint8Array): boolean {
		if (bytes.length > this.limit) return false;
		this.remaining -= bytes.length;
		this.left--;
		return true;
	}
}

export interface ObjectMedia extends PictureMedia {
	workbook: Workbook;
	hashOfDocument: (bytes: Uint8Array) => string;
	documentOfHash: (hash: string, limit: number) => Uint8Array | 'limit' | undefined;
}

export const isObjectDrawing = (drawing: DrawingObject): drawing is EmbeddedDocumentObject =>
	drawing.kind === 'embeddedObject';

// An immutable package is inspected only on first use, including after an undo.
const checked = new WeakMap<Uint8Array, Map<string, boolean>>();
/** Restore the part of this particular copy on undo, even when several copies have the same bytes. */
const versions = new WeakMap<EmbeddedDocumentObject, Map<string, string>>();
/** The drawing still belongs to the room, even when we can only show an older copy. */
const pending = sharedWeakMap<EmbeddedDocumentObject, 'unavailable' | 'limit'>(
	'xlsx.pendingObjects.v1',
);

function hold(
	local: EmbeddedDocumentObject | undefined,
	reason: 'unavailable' | 'limit',
	entry?: SharedObject,
): EmbeddedDocumentObject | false {
	if (!local) return false;
	const item =
		entry && !sameJson(local.anchor, entry.anchor)
			? { ...local, anchor: structuredClone(entry.anchor) }
			: local;
	const files = versions.get(local);
	if (files && item !== local) versions.set(item, files);
	pending.set(item, reason);
	return item;
}

function accepts(bytes: Uint8Array | undefined, extension: string): bytes is Uint8Array {
	if (!bytes?.length || bytes.length > MAX_DOCUMENT_BYTES) return false;
	let results = checked.get(bytes);
	if (!results) checked.set(bytes, (results = new Map()));
	if (!results.has(extension)) results.set(extension, isShareableOfficePackage(bytes, extension));
	return results.get(extension) === true;
}

const flag = isOneOf('0', '1', 'true', 'false');
const PROPERTIES = {
	altText: (v: unknown) => isXmlText(v, 32_767),
	print: flag,
	locked: flag,
	disabled: flag,
	uiObject: flag,
	autoFill: flag,
	autoLine: flag,
	autoPict: flag,
};

/** A file may carry other attributes, even macros. They stay in that file. */
export function propertiesOf(
	object: Pick<EmbeddedDocumentObject, 'properties'>,
): Record<string, string> {
	const properties: Record<string, string> = {};
	for (const [key, check] of Object.entries(PROPERTIES)) {
		const value = object.properties?.[key];
		if (value !== undefined && check(value)) properties[key] = value;
	}
	return properties;
}

type ObjectInfo = Pick<
	EmbeddedDocumentObject,
	'name' | 'progId' | 'anchor' | 'showContent' | 'properties'
> & {
	extension: string;
};
interface SharedObject extends ObjectInfo {
	file: string;
	preview: string;
}

const isHash = (v: unknown): v is string => typeof v === 'string' && /^[a-f0-9]{64}$/u.test(v);
function isInfo(raw: unknown): raw is ObjectInfo {
	if (!isRecord(raw)) return false;
	const { anchor, name, properties, progId, extension } = raw;
	if (!isXmlText(name, 255) || !isXmlText(progId, 64) || !isXmlText(extension, 4)) return false;
	const format = embeddableOfficePackageFormat(extension);
	return (
		!!format &&
		format.extension === extension &&
		matchesOfficePackage(extension, format.mime, progId) &&
		(raw.showContent === undefined || raw.showContent === true) &&
		(properties === undefined || (isRecord(properties) && hasOnly(properties, PROPERTIES))) &&
		isAnchor(anchor) &&
		!!(anchor.ext || anchor.to) &&
		Object.keys(anchor.from).length === 4 &&
		(!anchor.to || Object.keys(anchor.to).length === 4) &&
		(!anchor.ext || Object.keys(anchor.ext).length === 2)
	);
}

function isSharedObject(raw: unknown): raw is SharedObject {
	if (!isRecord(raw)) return false;
	const { file, preview, ...info } = raw;
	return (
		isHash(file) &&
		isHash(preview) &&
		isInfo(info) &&
		Object.keys(info).every((key) =>
			['anchor', 'name', 'properties', 'progId', 'extension', 'showContent'].includes(key),
		)
	);
}

function details(
	workbook: Workbook,
	object: EmbeddedDocumentObject,
	update?: EmbeddedObjectUpdate,
) {
	if (object.localOnly) return undefined;
	const { name, progId, showContent, partName, contentType, previewPartName } = object;
	const anchor = update?.anchor ?? object.anchor;
	const previewContentType = update ? 'image/png' : object.previewContentType;
	const extension = partName.split('.').pop()?.toLowerCase() ?? '';
	const properties = propertiesOf(object);
	const info = {
		anchor,
		name,
		progId,
		extension,
		...(showContent && { showContent }),
		...(Object.keys(properties).length && { properties }),
	};
	const bytes = update?.bytes ?? workbook.source?.parts.get(partName);
	const preview = update?.preview ?? workbook.source?.parts.get(previewPartName);
	if (
		!isInfo(info) ||
		!matchesOfficePackage(partName, contentType, progId) ||
		!preview ||
		!sharedPictureAccepted(preview, previewContentType) ||
		!accepts(bytes, extension)
	)
		return undefined;
	return { info, bytes };
}

/** Reserve space for the other drawings first. Growing the first must not displace the last. */
export function sharedObjectAccepted(
	workbook: Workbook,
	object: EmbeddedDocumentObject,
	update?: EmbeddedObjectUpdate,
): boolean {
	const candidate = details(workbook, object, update);
	if (!candidate) return false;
	const sheet = workbook.sheets.find((s) => s.drawings.includes(object));
	const space = new SheetAllowance();
	for (const other of sheet?.drawings ?? []) {
		if (other === object || !isObjectDrawing(other) || pending.get(other) === 'limit') continue;
		const entry = details(workbook, other);
		if (entry && !space.take(entry.bytes)) return false;
	}
	return space.take(candidate.bytes);
}

export const OBJECT_UPDATE_REFUSED =
	'This change to the embedded file cannot be shared. Save a copy to keep your edits.';
export const OBJECT_UPDATE_PENDING =
	'The latest shared file is unavailable. Save a copy to keep your edits or try again later.';

/** Whether the room has a newer file for the object than the one this editor can show. */
export const sharedObjectPending = (object: EmbeddedDocumentObject): boolean => pending.has(object);

/** Turning a shared object into a local one would delete it for the other authors. */
export function checkSharedObjectUpdate(
	workbook: Workbook,
	object: EmbeddedDocumentObject,
	update: EmbeddedObjectUpdate,
): void {
	if (sharedObjectPending(object)) throw new RangeError(OBJECT_UPDATE_PENDING);
	if (details(workbook, object) && !sharedObjectAccepted(workbook, object, update))
		throw new RangeError(OBJECT_UPDATE_REFUSED);
}

export function objectSpec(media: ObjectMedia): PartSpec<EmbeddedDocumentObject> {
	const { workbook } = media;
	const incoming = new SheetAllowance();
	const outgoing = new SheetAllowance();
	const offered = new Set<EmbeddedDocumentObject>();
	const prepared = new Map<
		unknown,
		{
			entry: SharedObject;
			bytes: Uint8Array;
			picture: { partName: string; contentType: string };
		}
	>();
	const spec: PartSpec<EmbeddedDocumentObject> = {
		admit: (raw, local) => {
			if (!incoming.limit) spec.overLimit = true;
			if (!incoming.limit && !local) return false;
			if (!isSharedObject(raw)) return hold(local, 'unavailable');
			if (!incoming.limit) return hold(local, 'limit', raw);
			const bytes = media.documentOfHash(raw.file, incoming.limit);
			if (bytes === 'limit') {
				spec.overLimit ||= incoming.limit < MAX_DOCUMENT_BYTES;
				return hold(local, 'limit', raw);
			}
			if (!accepts(bytes, raw.extension)) return hold(local, 'unavailable', raw);
			const picture = media.partOfHash(raw.preview);
			if (!picture || !incoming.take(bytes)) return hold(local, 'unavailable', raw);
			if (local) {
				pending.delete(local);
				offered.add(local);
			}
			prepared.set(raw, { entry: raw, bytes, picture });
			return true;
		},
		encode: (object) => {
			if (object.localOnly) return undefined;
			// The binding skips pending items. A new binding can offer the file again.
			pending.delete(object);
			const entry = details(workbook, object);
			// A workbook opened from disk may already be full. The list filter and keyed
			// writer ask about the same drawing twice. Charge it once, before publishing bytes.
			if (!entry || (!offered.has(object) && !outgoing.take(entry.bytes))) {
				object.localOnly = true;
				return undefined;
			}
			offered.add(object);
			const preview = media.hashOfPart(object.previewPartName, object.previewContentType);
			if (!preview) return undefined;
			// PlacedStore appends the anchor on read. Match its field order so two copies of
			// the same file in an older room agree on the item's exact serialized identity.
			const { anchor, ...info } = structuredClone(entry.info);
			return { ...info, file: media.hashOfDocument(entry.bytes), preview, anchor };
		},
		decode: (raw, _refuse, local) => {
			const ready = prepared.get(raw);
			if (!ready) return undefined;
			const { bytes, picture, entry } = ready;
			const { file, preview, extension, ...info } = entry;
			const previous = local && details(workbook, local);
			const files = (local && versions.get(local)) ?? new Map<string, string>();
			if (previous && local) files.set(media.hashOfDocument(previous.bytes), local.partName);
			let partName = files.get(file);
			if (!partName || !workbook.source?.parts.has(partName)) {
				partName = newAssetPart(workbook, 'embeddings/oleObject', extension);
				workbook.source ??= { parts: new Map() };
				const copy = new Uint8Array(bytes);
				checked.set(copy, checked.get(bytes)!);
				workbook.source.parts.set(partName, copy);
				files.set(file, partName);
			}
			const samePreview =
				local && media.hashOfPart(local.previewPartName, local.previewContentType) === preview;
			const result: EmbeddedDocumentObject = {
				kind: 'embeddedObject',
				...structuredClone(info),
				partName,
				contentType: embeddableOfficePackageFormat(extension)!.mime,
				previewPartName: samePreview ? local.previewPartName : picture.partName,
				previewContentType: picture.contentType,
			};
			if (local?.properties) {
				const kept = Object.entries(local.properties).filter(
					([key]) => !Object.hasOwn(PROPERTIES, key),
				);
				if (kept.length) result.properties = { ...Object.fromEntries(kept), ...info.properties };
			}
			if (samePreview && local?.sourceXml && partName === local.partName)
				result.sourceXml = local.sourceXml;
			versions.set(result, files);
			return result;
		},
		natural: (raw) => (isRecord(raw) && isXmlText(raw.name, 255) ? raw.name : undefined),
		recall: true,
	};
	return spec;
}
