// Drawings that are a file with a picture of it (embedded Office documents, 3D models) as entries of
// a shared workbook. The file and its preview travel by hash, separately from the anchor; each peer
// stores them under part names of its own. What one kind has besides is an `AssetKind`.
import { sharedWeakMap } from '../../opc/shared-state';
import type { PartSpec } from '../collab/keyed';
import type { PictureMedia } from '../collab/picture-spec';
import { newAssetPart, sharedPictureAccepted } from '../media-part';
import type {
	DrawingAnchor,
	EmbeddedDocumentObject,
	Model3DObject,
	Workbook,
	Worksheet,
} from '../model';
import { isAnchor, isRecord, sameJson } from './checks';
import { isXmlText } from './shape-grammar';

/** Leave room for the preview and the rest of the edit under the transport's 32 MiB limit. */
export const MAX_FILE_BYTES = 16 * 1024 * 1024;
const MAX_OBJECTS = 512;
/** Reusing one tiny reference must not expand into unbounded duplicate files on save. */
const MAX_SHEET_BYTES = 32 * 1024 * 1024;

/** Count package parts, including separate copies of the same file, as a save would. */
export class SheetAllowance {
	private left = MAX_OBJECTS;
	private remaining = MAX_SHEET_BYTES;

	get limit(): number {
		return this.left > 0 ? Math.min(this.remaining, MAX_FILE_BYTES) : 0;
	}

	take(bytes: Uint8Array): boolean {
		if (bytes.length > this.limit) return false;
		this.remaining -= bytes.length;
		this.left--;
		return true;
	}
}

/** What one reading or writing of a sheet used so far: its lists of files have one limit. */
export interface SheetFiles {
	sheet: Worksheet;
	incoming?: SheetAllowance;
	outgoing?: SheetAllowance;
}

export interface ObjectMedia extends PictureMedia {
	workbook: Workbook;
	hashOfDocument: (bytes: Uint8Array) => string;
	documentOfHash: (hash: string, limit: number) => Uint8Array | 'limit' | undefined;
}

export type AssetCodecs = ObjectMedia & { files: SheetFiles };

export type AssetDrawing = EmbeddedDocumentObject | Model3DObject;

/** What a room has of an asset besides its file and its preview. */
export interface AssetInfo {
	name: string;
	anchor: DrawingAnchor;
}
type SharedAsset<I> = I & { file: string; preview: string };

interface StoredFiles {
	partName: string;
	previewPartName: string;
	previewContentType: string;
}

/** The fields and the file of a drawing that a room can carry. */
export type AssetDetails<I> = { info: I; bytes: Uint8Array };

export interface AssetKind<T extends AssetDrawing, I extends AssetInfo> {
	kind: T['kind'];
	details: (workbook: Workbook, drawing: T) => AssetDetails<I> | undefined;
	isInfo: (raw: unknown) => raw is I;
	accepts: (bytes: Uint8Array | undefined, info: I) => bytes is Uint8Array;
	part: (info: I) => [base: 'embeddings/oleObject' | 'media/model3d', extension: string];
	/** `same`: the file and the picture are those the local one has. */
	build: (info: I, files: StoredFiles, local: T | undefined, same: boolean) => T;
}

/** Restore the part of this particular copy on undo, even when several copies have the same bytes. */
const versions = new WeakMap<AssetDrawing, Map<string, string>>();
/** The drawing still belongs to the room, even when we can only show an older copy. */
const pending = sharedWeakMap<AssetDrawing, 'unavailable' | 'limit'>('xlsx.pendingObjects.v1');

export const pendingAsset = (drawing: AssetDrawing): 'unavailable' | 'limit' | undefined =>
	pending.get(drawing);

function hold<T extends AssetDrawing>(
	local: T | undefined,
	reason: 'unavailable' | 'limit',
	entry?: AssetInfo,
): T | false {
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

// An immutable file is inspected only on first use, including after an undo.
const checked = new WeakMap<Uint8Array, Map<string, boolean>>();

/** Whether a file has a size that can travel and `check` takes it as a file of type `as`. */
export function acceptsFile(
	bytes: Uint8Array | undefined,
	as: string,
	check: (bytes: Uint8Array, as: string) => boolean,
): bytes is Uint8Array {
	if (!bytes?.length || bytes.length > MAX_FILE_BYTES) return false;
	let results = checked.get(bytes);
	if (!results) checked.set(bytes, (results = new Map()));
	if (!results.has(as)) results.set(as, check(bytes, as));
	return results.get(as) === true;
}

/** The file of an asset, or of the edit `update` of it, when its preview can travel. */
export function filesOf(
	workbook: Workbook,
	{ partName, previewPartName, previewContentType }: StoredFiles,
	update?: { bytes: Uint8Array; preview: Uint8Array },
): Uint8Array | undefined {
	const parts = workbook.source?.parts;
	const preview = update?.preview ?? parts?.get(previewPartName);
	return preview && sharedPictureAccepted(preview, update ? 'image/png' : previewContentType)
		? (update?.bytes ?? parts?.get(partName))
		: undefined;
}

/** An anchor with a size, every marker and extent of it whole. */
export const isPlacedAnchor = (anchor: unknown): anchor is DrawingAnchor =>
	isAnchor(anchor) &&
	!!(anchor.ext || anchor.to) &&
	Object.keys(anchor.from).length === 4 &&
	(!anchor.to || Object.keys(anchor.to).length === 4) &&
	(!anchor.ext || Object.keys(anchor.ext).length === 2);

const isHash = (v: unknown): v is string => typeof v === 'string' && /^[a-f0-9]{64}$/u.test(v);

export function assetSpec<T extends AssetDrawing, I extends AssetInfo>(
	media: AssetCodecs,
	kind: AssetKind<T, I>,
): PartSpec<T> {
	const { workbook, files: used } = media;
	const incoming = (used.incoming ??= new SheetAllowance());
	const outgoing = (used.outgoing ??= new SheetAllowance());
	const offered = new Set<T>();
	const prepared = new Map<
		unknown,
		{
			entry: SharedAsset<I>;
			bytes: Uint8Array;
			picture: { partName: string; contentType: string };
		}
	>();
	const isShared = (raw: unknown): raw is SharedAsset<I> => {
		if (!isRecord(raw)) return false;
		const { file, preview, ...info } = raw;
		return isHash(file) && isHash(preview) && kind.isInfo(info);
	};
	/** What a room has of a drawing with these details. */
	const entryOf = (drawing: T, { info, bytes }: AssetDetails<I>) => {
		const preview = media.hashOfPart(drawing.previewPartName, drawing.previewContentType);
		if (!preview) return undefined;
		// PlacedStore appends the anchor on read. Match its field order so two copies of
		// the same file in an older room agree on the item's exact serialized identity.
		const { anchor, ...rest } = structuredClone(info);
		return { ...rest, file: media.hashOfDocument(bytes), preview, anchor };
	};
	const spec: PartSpec<T> = {
		admit: (raw, local) => {
			if (!incoming.limit) spec.overLimit = true;
			if (!incoming.limit && !local) return false;
			if (!isShared(raw)) return hold(local, 'unavailable');
			if (!incoming.limit) return hold(local, 'limit', raw);
			const bytes = media.documentOfHash(raw.file, incoming.limit);
			if (bytes === 'limit') {
				spec.overLimit ||= incoming.limit < MAX_FILE_BYTES;
				return hold(local, 'limit', raw);
			}
			if (!kind.accepts(bytes, raw)) return hold(local, 'unavailable', raw);
			const picture = media.partOfHash(raw.preview);
			if (!picture || !incoming.take(bytes)) return hold(local, 'unavailable', raw);
			if (local) {
				pending.delete(local);
				offered.add(local);
			}
			prepared.set(raw, { entry: raw, bytes, picture });
			return true;
		},
		encode: (drawing) => {
			if (drawing.localOnly) return undefined;
			// The binding skips pending items. A new binding can offer the file again.
			pending.delete(drawing);
			const entry = kind.details(workbook, drawing);
			// A workbook opened from disk may already be full. The list filter and keyed
			// writer ask about the same drawing twice. Charge it once, before publishing bytes.
			if (!entry || (!offered.has(drawing) && !outgoing.take(entry.bytes))) {
				drawing.localOnly = true;
				return undefined;
			}
			offered.add(drawing);
			return entryOf(drawing, entry);
		},
		twin: (raw) => {
			const ready = prepared.get(raw);
			if (!ready) return undefined;
			const { anchor } = ready.entry;
			const copies = (used.sheet.drawings as T[]).filter((item) => {
				if (item.kind !== kind.kind || !item.localOnly) return false;
				const { localOnly: _, ...free } = item;
				const details = kind.details(workbook, free as T);
				const mine = details && entryOf(item, details);
				return mine && sameJson({ ...mine, anchor }, ready.entry);
			});
			const found = copies.find((item) => sameJson(item.anchor, anchor)) ?? copies[0];
			if (!found) return undefined;
			delete found.localOnly;
			found.anchor = structuredClone(anchor);
			offered.add(found);
			return found;
		},
		decode: (raw, _refuse, local) => {
			const ready = prepared.get(raw);
			if (!ready) return undefined;
			const { bytes, picture, entry } = ready;
			const { file, preview, ...info } = entry;
			const previous = local && kind.details(workbook, local);
			const files = (local && versions.get(local)) ?? new Map<string, string>();
			if (previous && local) files.set(media.hashOfDocument(previous.bytes), local.partName);
			let partName = files.get(file);
			if (!partName || !workbook.source?.parts.has(partName)) {
				partName = newAssetPart(workbook, ...kind.part(entry));
				workbook.source ??= { parts: new Map() };
				const copy = new Uint8Array(bytes);
				checked.set(copy, checked.get(bytes)!);
				workbook.source.parts.set(partName, copy);
				files.set(file, partName);
			}
			const samePreview =
				local && media.hashOfPart(local.previewPartName, local.previewContentType) === preview;
			const result = kind.build(
				structuredClone(info) as unknown as I,
				{
					partName,
					previewPartName: samePreview ? local.previewPartName : picture.partName,
					previewContentType: picture.contentType,
				},
				local,
				samePreview === true && partName === local?.partName,
			);
			versions.set(result, files);
			return result;
		},
		natural: (raw) => (isRecord(raw) && isXmlText(raw.name, 255) ? raw.name : undefined),
		recall: true,
	};
	return spec;
}
