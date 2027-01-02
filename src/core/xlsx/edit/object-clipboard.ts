// Embedded Office files on the clipboard. A clip holds the files themselves and never a workbook,
// so it can outlive the one it came from and be pasted in another.
import {
	embeddableOfficePackageFormat,
	isShareableOfficePackage,
	MAX_LOCAL_OBJECT_BYTES,
} from '../../opc/embeddable-office-package';
import type { CellAddress } from '../address';
import {
	anchorKind,
	anchorToPixelBox,
	pixelBoxToAnchor,
	type AnchorKind,
	type PixelBox,
} from '../layout/anchors';
import { objectGridMetrics, type GridMetrics } from '../layout/metrics';
import { pointsToPixels } from '../layout/units';
import { IMAGE_EXTENSIONS, PICTURE_TYPES } from '../media-part';
import type { DrawingAnchor, EmbeddedDocumentObject, Workbook } from '../model';
import { matchesOfficePackage } from '../read/local-object';
import { OBJECT_UPDATE_PENDING } from '../share/asset-limit';
import { pendingAsset } from '../share/asset-share';
import { propertiesOf } from '../share/object-share';
import { isXmlText } from '../share/shape-grammar';
import { checkPictureCell, sheetAt, sheetDrawingAt, type EditContext } from './context';
import { checkAnchor } from './drawings';
import { storeImage } from './images';
import { storeParts } from './local-object';

const MAX_OBJECTS = 512;
/** One file and its preview always fit. The page keeps a clip even after its workbook closes. */
const MAX_CLIP_BYTES = 2 * MAX_LOCAL_OBJECT_BYTES;
/** Wider and taller than any sheet, in pixels. */
const MAX_PIXELS = 1e9;

const REFUSED = 'This object cannot be copied.';
const TOO_LARGE = 'The selected objects are too large to copy.';
const NOT_ALLOWED = 'This object cannot be pasted in this workbook.';

export type EmbeddedObjectPaste = 'object' | 'picture';

interface ClipItem {
	readonly object: Readonly<Omit<EmbeddedDocumentObject, 'anchor' | 'sourceXml' | 'localOnly'>>;
	/** In pixels at 100%, from the first corner of all the objects together. */
	readonly box: Readonly<PixelBox>;
	readonly anchor: AnchorKind;
	readonly bytes: Uint8Array;
	readonly preview: Uint8Array;
}

/** Copied files, in stacking order. */
export type EmbeddedObjectClip = readonly ClipItem[];

/** What each workbook copied itself. Anything else is checked when it arrives. */
const captured = new WeakMap<Workbook, WeakSet<EmbeddedObjectClip>>();

/** A part can be a view of the whole file it was read from, which a clip must not keep alive. */
const compact = (part: Uint8Array): Uint8Array =>
	part.byteLength === part.buffer.byteLength ? part : part.slice();

function requireSize(items: EmbeddedObjectClip): void {
	let total = 0;
	for (const { bytes, preview } of items) {
		if (Math.max(bytes.length, preview.length) > MAX_LOCAL_OBJECT_BYTES)
			throw new RangeError(TOO_LARGE);
		total += bytes.length + preview.length;
	}
	if (items.length > MAX_OBJECTS || total > MAX_CLIP_BYTES) throw new RangeError(TOO_LARGE);
}

/**
 * Replacing an object writes fresh parts, so even after an edit or deletion the captured bytes
 * still belong to the version that was copied.
 */
export function copyEmbeddedObjects(
	{ workbook }: EditContext,
	s: number,
	indices: readonly number[],
): EmbeddedObjectClip {
	const sheet = sheetAt(workbook, s);
	const metrics = objectGridMetrics(sheet);
	const parts = workbook.source?.parts;
	const found = [...new Set(indices)]
		.sort((a, b) => a - b)
		.map((index): ClipItem => {
			const drawing = sheetDrawingAt(workbook, s, index);
			if (drawing?.kind !== 'embeddedObject') throw new RangeError('The drawing is not an object.');
			// Whether a room has space for it is for the paste to find out.
			const { sourceXml: _source, localOnly: _local, anchor, ...object } = drawing;
			const bytes = parts?.get(object.partName);
			const preview = parts?.get(object.previewPartName);
			if (
				!bytes?.length ||
				!preview?.length ||
				!matchesOfficePackage(object.partName, object.contentType, object.progId) ||
				!/^image\/[a-z0-9+-]+$/i.test(object.previewContentType)
			)
				throw new RangeError(REFUSED);
			const box = anchorToPixelBox(sheet, anchor, metrics, 0);
			return { object: structuredClone(object), box, anchor: anchorKind(anchor), bytes, preview };
		});
	if (!found.length) throw new RangeError(REFUSED);
	requireSize(found);
	const x = Math.min(...found.map(({ box }) => box.x));
	const y = Math.min(...found.map(({ box }) => box.y));
	const clip = found.map((item) => ({
		...item,
		box: { ...item.box, x: item.box.x - x, y: item.box.y - y },
		bytes: compact(item.bytes),
		preview: compact(item.preview),
	}));
	const own = captured.get(workbook) ?? new WeakSet<EmbeddedObjectClip>();
	captured.set(workbook, own.add(clip));
	return clip;
}

export function cutEmbeddedObjects(
	ctx: EditContext,
	s: number,
	indices: readonly number[],
): EmbeddedObjectClip {
	const clip = copyEmbeddedObjects(ctx, s, indices);
	// The clip would have an older file than the one this takes away from everyone.
	for (const index of indices) {
		const drawing = sheetDrawingAt(ctx.workbook, s, index);
		if (drawing?.kind === 'embeddedObject' && pendingAsset(drawing))
			throw new RangeError(OBJECT_UPDATE_PENDING);
	}
	const gone = [...new Set(indices)].sort((a, b) => b - a);
	ctx.run(
		'Cut',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() => {
			const { drawings } = sheetAt(ctx.workbook, s);
			for (const index of gone) drawings.splice(index, 1);
		},
		{ sheet: s },
	);
	return clip;
}

/**
 * Whether the grid can draw a preview as a picture of its own: the types of Insert > Pictures, and
 * TIFF, which it converts. Previews in EMF and WMF are drawn only as part of their object.
 */
export const previewIsPicture = (type: string): boolean =>
	PICTURE_TYPES.includes(type) || type === 'image/tiff';

/**
 * Files from elsewhere pass the checks of a new object: a package of the kind it claims to be,
 * without macros. Attributes that mean something only in the other workbook, such as the name of
 * a macro there, are left behind.
 */
function admit(clip: EmbeddedObjectClip): EmbeddedObjectClip {
	requireSize(clip);
	return clip.map(({ object, box, anchor, bytes, preview }): ClipItem => {
		const { name, progId, contentType, partName, previewPartName, previewContentType } = object;
		const extension = partName.split('.').pop() ?? '';
		if (
			!isXmlText(name, 255) ||
			!preview.length ||
			!Object.hasOwn(IMAGE_EXTENSIONS, previewContentType) ||
			previewContentType === 'image/svg+xml' ||
			!matchesOfficePackage(partName, contentType, progId) ||
			!isShareableOfficePackage(bytes, extension) ||
			![box.x, box.y, box.w, box.h].every((n) => n >= 0 && n <= MAX_PIXELS)
		)
			throw new RangeError(NOT_ALLOWED);
		const properties = propertiesOf(object);
		return {
			object: {
				kind: 'embeddedObject',
				name,
				progId,
				contentType,
				partName,
				previewPartName,
				previewContentType,
				...(object.showContent ? { showContent: true as const } : {}),
				...(Object.keys(properties).length ? { properties } : {}),
			},
			box,
			anchor,
			bytes,
			preview,
		};
	});
}

/** Where the first corner goes: a cell, or Excel 16's 12 points beside and below a duplicate. */
function originAt(
	workbook: Workbook,
	s: number,
	grid: GridMetrics,
	at: CellAddress | { drawings: readonly number[] },
): { x: number; y: number } {
	if (!('drawings' in at)) {
		checkPictureCell(at);
		return { x: grid.colLeft(at.col), y: grid.rowTop(at.row) };
	}
	const boxes = at.drawings.map((index) => {
		const drawing = sheetDrawingAt(workbook, s, index);
		if (!drawing) throw new RangeError(`No drawing at index ${index}`);
		return anchorToPixelBox(sheetAt(workbook, s), drawing.anchor, grid);
	});
	if (!boxes.length) throw new RangeError('Select a place to paste the object.');
	return {
		x: Math.min(...boxes.map((box) => box.x)) + pointsToPixels(12),
		y: Math.min(...boxes.map((box) => box.y)) + pointsToPixels(12),
	};
}

export function pasteEmbeddedObjects(
	ctx: EditContext,
	s: number,
	at: CellAddress | { drawings: readonly number[] },
	clip: EmbeddedObjectClip,
	as: EmbeddedObjectPaste = 'object',
): number[] {
	const sheet = sheetAt(ctx.workbook, s);
	// Stored anchors on either kind of sheet count from the leading edge of column A.
	const grid = objectGridMetrics(sheet);
	const origin = originAt(ctx.workbook, s, grid, at);
	const items = captured.get(ctx.workbook)?.has(clip) ? clip : admit(clip);
	if (as === 'picture' && !items.every((item) => previewIsPicture(item.object.previewContentType)))
		throw new RangeError('The preview of this object cannot be pasted as a picture.');
	const anchors = items.map(({ box, anchor }): DrawingAnchor => {
		const place = { x: origin.x + box.x, y: origin.y + box.y, w: box.w, h: box.h };
		// A new picture states its own size, which a two-cell anchor does not have.
		const placed = pixelBoxToAnchor(sheet, place, grid, as === 'picture' ? 'oneCell' : anchor);
		// The chosen cell can be hidden, and then has no pixel of its own.
		if (!('drawings' in at)) {
			if (!box.x) Object.assign(placed.from, { col: at.col, colOffset: 0 });
			if (!box.y) Object.assign(placed.from, { row: at.row, rowOffset: 0 });
		}
		checkAnchor(placed);
		return placed;
	});
	return ctx.run(
		'Paste',
		'annotations',
		[{ kind: 'parts', sheet: s, parts: ['drawings'] }],
		() =>
			items.map(({ object, bytes, preview }, i) => {
				const anchor = anchors[i]!;
				if (as === 'picture') {
					const picture = storeImage(
						ctx,
						s,
						preview,
						object.previewContentType,
						anchor,
						object.name,
					);
					const altText = object.properties?.['altText'];
					if (altText) picture.description = altText;
					return sheet.drawings.length - 1;
				}
				const { extension } = embeddableOfficePackageFormat(object.partName.split('.').pop()!)!;
				return storeParts(
					ctx,
					s,
					'embeddings/oleObject',
					extension,
					{ bytes, preview, anchor },
					({ drawings }, parts) =>
						drawings.push({ ...structuredClone(object), anchor, ...parts }) - 1,
					object.previewContentType,
				);
			}),
		{ sheet: s },
	);
}
