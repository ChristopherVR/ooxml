import { decodeInspectedJpeg } from '../drawingml/jpeg-raster';
import { decodeInspectedPng, type DecodedRaster } from '../drawingml/raster-decode';
import { encodePng } from '../drawingml/raster-encode';
import { hasTiffSignature } from '../drawingml/tiff-picture';
import { inspectPicture } from './picture-inspection';
import { inspectRasterImageStructure, RASTER_IMAGE_LIMITS } from '../drawingml/raster-image';
import { encodeJpeg, resampleRaster } from '../drawingml/raster-resample';
import { RELATIONSHIP_TYPES } from '../opc/relationship-types';
import { relationshipsPartFor, relationshipSource, resolvePartPath } from '../opc/relationships';
import { NS, elements, forEachDescendantNS, relAttr } from '../xml/index';
import { editableCell } from './edit-geometry-admission';
import { cells, numeric } from './edit-geometry-cells';
import {
	pictureShape,
	type VisioPictureAdjustEdit,
	type VisioPictureBalanceEdit,
	type VisioPictureCompressEdit,
} from './edit-picture-adjust';
import { visioRecalculationContext } from './edit-recalculate-context';
import { fail, type VisioPackageLimits } from './package-common';
import { cloneRoot, stagePicturePart } from './edit-picture';
import type { VisioPackage } from './package';
import { visioPageGeometryScale } from './page-scale';
import { children, readSheet } from './sheet';

const UNSUPPORTED = 'Select an embedded PNG, JPEG, GIF or TIFF picture.';

interface Decoded {
	raster: DecodedRaster;
	format: 'jpeg' | 'png' | 'gif' | 'tiff';
	/** Set when compressing would lose images: what would be lost. */
	frames?: string;
}

async function decodeGif(bytes: Uint8Array): Promise<Decoded | undefined> {
	const { decodeGifFirstFrame, isAnimatedGif } = await import('../drawingml/gif-decode');
	const gif = decodeGifFirstFrame(bytes);
	if (!gif) return undefined;
	const { width, height, rgba } = gif;
	const rgb = new Uint8Array(width * height * 3);
	const alpha = new Uint8Array(width * height);
	for (let i = 0; i < alpha.length; i++) {
		rgb.set(rgba.subarray(i * 4, i * 4 + 3), i * 3);
		alpha[i] = rgba[i * 4 + 3]!;
	}
	return {
		raster: { width, height, rgb, ...(alpha.includes(0) ? { alpha } : {}) },
		format: 'gif',
		...(isAnimatedGif(bytes) && { frames: 'An animated GIF would lose its frames' }),
	};
}

async function decode(bytes: Uint8Array): Promise<Decoded> {
	try {
		if (hasTiffSignature(new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength))) {
			const info = inspectPicture(bytes, RASTER_IMAGE_LIMITS, false);
			if (info.mimeType !== 'image/tiff') return fail('INVALID_PICTURE', UNSUPPORTED);
			const { decodeTiffPicture } = await import('../drawingml/tiff-decode');
			return {
				raster: await decodeTiffPicture(info.tiff),
				format: 'tiff',
				...(info.decode && { frames: 'A TIFF with several images would lose all but the first' }),
			};
		}
		const info = inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS);
		if (info.mimeType === 'image/gif') {
			const gif = await decodeGif(bytes);
			if (gif) return gif;
		} else {
			const jpeg = info.mimeType === 'image/jpeg';
			const raster = jpeg
				? await decodeInspectedJpeg(bytes, info)
				: decodeInspectedPng(bytes, info);
			if (raster) return { raster, format: jpeg ? 'jpeg' : 'png' };
		}
	} catch {
		// The bounded decoders can reject malformed images or unsupported encodings.
	}
	return fail('INVALID_PICTURE', UNSUPPORTED);
}

/** Replacing a media part affects every use, including a second shape with the same r:id. */
async function isShared(
	pkg: VisioPackage,
	root: Element,
	id: string,
	media: string,
	check: () => void,
): Promise<boolean> {
	let uses = 0;
	forEachDescendantNS(
		root,
		() => true,
		(node) => {
			check();
			for (const attr of ['id', 'embed', 'link']) if (relAttr(node, attr) === id) uses++;
		},
	);
	if (uses !== 1) return true;
	if (!pkg.has(media)) return false; // A staged part has no pre-existing references.
	let links = 0;
	for (const path of pkg.paths()) {
		const source = relationshipSource(path);
		if (source === undefined) continue;
		check();
		for (const rel of (await pkg.relationships(source)).values())
			if (rel.mode === 'Internal' && rel.target === media && ++links > 1) return true;
	}
	return links !== 1;
}

/**
 * Create a private picture without changing the relationships of other shapes or pages. With
 * `replaced`, a part nothing else uses, the picture takes its place: a new format needs a part of
 * another name and type.
 */
async function rebindCompressedPicture(
	pkg: VisioPackage,
	parts: Map<string, Uint8Array>,
	dirty: Map<string, Element>,
	page: string,
	root: Element,
	ref: Element,
	bytes: Uint8Array,
	jpeg: boolean,
	replaced: { id: string; media: string } | undefined,
	limits: VisioPackageLimits,
	check: () => void,
): Promise<string> {
	if (!replaced && parts.size >= limits.maxEntries)
		fail('LIMIT_ENTRIES', 'Compression exceeds the package entry limit.');
	const typesPath = '[Content_Types].xml';
	const relsPath = relationshipsPartFor(page);
	const types = dirty.get(typesPath) ?? cloneRoot(await pkg.readXml(typesPath, 'Types'));
	const rels = dirty.get(relsPath) ?? cloneRoot(await pkg.readXml(relsPath, 'Relationships'));
	const { media, relId } = stagePicturePart(
		parts,
		page,
		rels,
		types,
		jpeg ? 'image/jpeg' : 'image/png',
		check,
	);
	if (replaced) {
		for (const rel of elements(rels))
			if (rel.getAttribute('Id') === replaced.id) rel.parentNode!.removeChild(rel);
		for (const type of elements(types))
			if (type.getAttribute('PartName')?.toLowerCase() === `/${replaced.media}`.toLowerCase())
				type.parentNode!.removeChild(type);
		parts.delete(replaced.media);
	}
	ref.setAttributeNS(NS.r, 'r:id', relId);
	(ref.parentNode as Element).setAttribute('CompressionType', jpeg ? 'JPEG' : 'PNG');
	dirty.set(page, root);
	dirty.set(relsPath, rels);
	dirty.set(typesPath, types);
	parts.set(media, bytes);
	return media;
}

function imageFrame(shape: Element) {
	const local = cells(shape);
	const width = numeric(local.get('Width'));
	const height = numeric(local.get('Height'));
	const imageWidth = numeric(local.get('ImgWidth'), width);
	const imageHeight = numeric(local.get('ImgHeight'), height);
	if (Math.min(width, height, imageWidth, imageHeight) <= 0)
		fail('INVALID_PICTURE', 'The picture needs a positive size.');
	return {
		width,
		height,
		imageWidth,
		imageHeight,
		x: numeric(local.get('ImgOffsetX'), 0),
		y: numeric(local.get('ImgOffsetY'), 0),
	};
}

/** Fit the visible luminance range to the linear transfer of Visio's Brightness and Contrast.
 * The outer 1% at each end is ignored so a few outliers don't dominate the result.
 */
function balance(raster: DecodedRaster, frame: ReturnType<typeof imageFrame>, check: () => void) {
	const { width, height, rgb, alpha } = raster;
	const left = Math.max(0, Math.floor((-frame.x * width) / frame.imageWidth));
	const right = Math.min(width, Math.ceil(((frame.width - frame.x) * width) / frame.imageWidth));
	// Image scan lines start at the top. ShapeSheet offsets start at the bottom.
	const top = Math.max(0, Math.floor(height * (1 - (frame.height - frame.y) / frame.imageHeight)));
	const bottom = Math.min(height, Math.ceil(height * (1 + frame.y / frame.imageHeight)));
	const histogram = new Float64Array(256);
	let total = 0;
	for (let y = top; y < bottom; y++) {
		check();
		for (let x = left; x < right; x++) {
			const i = y * width + x;
			const weight = alpha?.[i] ?? 255;
			const value = Math.round(
				0.2126 * rgb[i * 3]! + 0.7152 * rgb[i * 3 + 1]! + 0.0722 * rgb[i * 3 + 2]!,
			);
			histogram[value] = histogram[value]! + weight;
			total += weight;
		}
	}
	const percentile = (fraction: number) => {
		let cumulative = 0;
		for (let i = 0; i < histogram.length; i++) {
			cumulative += histogram[i]!;
			if (cumulative >= fraction * total) return i;
		}
		return 255;
	};
	const low = percentile(0.01),
		high = percentile(0.99);
	if (low === high || (low === 0 && high === 255))
		fail('PICTURE_BALANCED', 'No automatic adjustment is needed for this picture.');
	// The inverse of `visioPictureTone`: the slope is 0.5 / (1 - contrast), and the brightness b
	// moves the middle of the range by (b - 0.5) * (slope + 1). Keep both cells in [0, 1].
	const slope = Math.min(2, 255 / (high - low));
	const shift = (slope * (0.5 - (low + high) / 510)) / (slope + 1);
	return { brightness: Math.max(0, Math.min(1, 0.5 + shift)), contrast: 1 - 0.5 / slope };
}

/** Compression returns the changed media part. Auto Balance leaves the image intact and returns
 * an ordinary shape adjustment so both commands go through the normal transaction and undo path.
 */
export async function editPictureRaster(
	pkg: VisioPackage,
	parts: Map<string, Uint8Array>,
	pages: ReadonlyMap<string, string>,
	roots: ReadonlyMap<string, Element>,
	edit: VisioPictureBalanceEdit | VisioPictureCompressEdit,
	dirty: Map<string, Element>,
	limits: VisioPackageLimits,
	check: () => void,
): Promise<string | VisioPictureAdjustEdit> {
	const page = pages.get(edit.pageId);
	const root = roots.get(edit.pageId);
	if (!page || !root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	const shape = pictureShape(root, edit.shapeId);
	const data = children(shape, 'ForeignData');
	const refs = children(data[0], 'Rel');
	const ref = refs[0];
	const id = relAttr(ref, 'id');
	if (data.length !== 1 || refs.length !== 1 || !ref || !id) fail('INVALID_PICTURE', UNSUPPORTED);
	const link = (await pkg.relationships(page)).get(id);
	const rels = dirty.get(relationshipsPartFor(page));
	const staged =
		!link && rels ? elements(rels).find((rel) => rel.getAttribute('Id') === id) : undefined;
	const stagedTarget = staged?.getAttribute('Target');
	const media =
		link?.mode === 'Internal' && link.type === RELATIONSHIP_TYPES.image
			? link.target
			: stagedTarget && staged?.getAttribute('Type') === RELATIONSHIP_TYPES.image
				? resolvePartPath(page, stagedTarget)
				: undefined;
	const bytes = media ? parts.get(media) : undefined;
	if (!media || !bytes || bytes.length > RASTER_IMAGE_LIMITS.maxImageBytes)
		fail('INVALID_PICTURE', UNSUPPORTED);
	const frame = imageFrame(shape);
	check();
	const { raster, format, frames } = await decode(bytes);
	check();
	if (edit.type === 'auto-balance-picture') {
		const local = cells(shape);
		editableCell(local.get('Brightness'));
		editableCell(local.get('Contrast'));
		return { ...edit, type: 'set-picture-adjust', ...balance(raster, frame, check) };
	}
	if (frames) fail('INVALID_PICTURE', `${frames}, so it is not compressed.`);

	const sheet = visioRecalculationContext(roots)?.pageSheets.get(edit.pageId);
	const ratio = visioPageGeometryScale(readSheet(sheet).cells, () =>
		fail('INVALID_PICTURE', 'Page drawing ratio is unresolved.'),
	);
	// Use the uncropped extent so Reset Crop still has the full picture at the chosen resolution.
	const { width, height, rgb, alpha } = resampleRaster(
		raster,
		frame.imageWidth * ratio * edit.targetPpi,
		frame.imageHeight * ratio * edit.targetPpi,
	).raster;
	check();
	const jpeg = format === 'jpeg';
	const replacement = jpeg
		? await encodeJpeg(width, height, rgb)
		: encodePng(width, height, rgb, alpha);
	check();
	if (replacement.byteLength >= bytes.byteLength)
		fail('PICTURE_NOT_SMALLER', 'The picture is already compressed at this resolution.');
	// A GIF or TIFF picture becomes a PNG, which no other use of the part may see either.
	const shared = await isShared(pkg, root, id, media, check);
	if (shared || format === 'gif' || format === 'tiff')
		return rebindCompressedPicture(
			pkg,
			parts,
			dirty,
			page,
			root,
			ref,
			replacement,
			jpeg,
			shared ? undefined : { id, media },
			limits,
			check,
		);
	parts.set(media, replacement);
	return media;
}
