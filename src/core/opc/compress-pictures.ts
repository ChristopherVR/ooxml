/**
 * Headless "Compress Pictures" for OOXML packages (DOCX, XLSX, PPTX).
 * Downsamples pictures to a target ppi at their drawn size (never upscaling), optionally deletes
 * cropped areas, re-encodes opaque rasters as JPEG and keeps transparent pictures as PNG,
 * skips vector pictures and animated GIFs, and enforces zip and pixel limits. DOM-free.
 */
import { canDeleteCrop, type RasterCrop } from '../drawingml/raster-crop';
import type { RasterPictureCodec } from '../drawingml/raster-resample';
import type { ImageLimits } from '../drawingml/raster-image';
import { buildContentTypesXml, parseContentTypes } from './content-types';
import { parseRelationships, resolvePartPath } from './relationships';
import {
	indexZipArchive,
	inflateZipEntry,
	writeZipIncrementalSync,
	type ZipArchiveLimits,
} from './zip-archive';
import { DEFAULT_ZIP_LIMITS } from './zip-limits';

const EMU_PER_INCH = 914_400;
const MEDIA_PART_RE = /^(word|xl|ppt)\/media\/.+$/i;

function isRelsPart(path: string): boolean {
	const lower = path.toLowerCase();
	if (!lower.endsWith('.rels')) return false;
	const slash = lower.indexOf('/');
	if (slash < 0) return false;
	const root = lower.slice(0, slash);
	if (root !== 'word' && root !== 'xl' && root !== 'ppt') return false;
	const relsIdx = lower.lastIndexOf('/_rels/');
	if (relsIdx < slash) return false;
	const fileName = lower.slice(relsIdx + '/_rels/'.length, -'.rels'.length);
	return fileName.length > 0 && !fileName.includes('/');
}

export type PictureCompressionTargetPpi = 330 | 220 | 150 | 96 | number;

export interface CompressPackagePicturesOptions {
	/** Target resolution in pixels per inch (Word presets: 330, 220, 150, 96). Defaults to 150. */
	targetPpi?: PictureCompressionTargetPpi;
	/** Delete cropped areas when every reference to a picture shares the same positive crop. */
	deleteCroppedAreas?: boolean;
	/** JPEG quality in `0.1..1` (default `0.85`). */
	jpegQuality?: number;
	/** Optional host decoder/encoder; falls back to the core's pure-JS codec. */
	codec?: RasterPictureCodec;
	/** ZIP archive limits (defaults to `DEFAULT_ZIP_LIMITS`). */
	zipLimits?: ZipArchiveLimits;
	/** Raster image pixel/byte limits (defaults to `RASTER_IMAGE_LIMITS`). */
	imageLimits?: ImageLimits;
}

/** Fractional crop edges `[left, top, right, bottom]` of a picture. */
export type PictureCropEdges = RasterCrop;

/**
 * The most pixels a picture drawn `widthInches` x `heightInches` needs at `targetPpi`: the visible
 * part of the stored image gets that resolution, so a picture whose crop is kept keeps the pixels
 * behind the crop in proportion, and one whose crop is deleted is measured on what is left.
 * Infinity on an axis means the drawn size is not known (nothing is downsampled there).
 */
export function pictureTargetPixels(
	drawn: { widthInches: number; heightInches: number } | undefined,
	crop: PictureCropEdges | undefined,
	targetPpi: number,
	deleteCrop: boolean,
): { maxWidthPx: number; maxHeightPx: number } {
	if (!drawn || !(drawn.widthInches > 0 && drawn.heightInches > 0))
		return { maxWidthPx: Infinity, maxHeightPx: Infinity };
	const visibleX = crop ? Math.max(0.01, 1 - crop[0] - crop[2]) : 1;
	const visibleY = crop ? Math.max(0.01, 1 - crop[1] - crop[3]) : 1;
	const deleted = deleteCrop && canDeleteCrop(crop);
	return {
		maxWidthPx: Math.max(1, Math.round((drawn.widthInches * targetPpi) / (deleted ? 1 : visibleX))),
		maxHeightPx: Math.max(
			1,
			Math.round((drawn.heightInches * targetPpi) / (deleted ? 1 : visibleY)),
		),
	};
}

/** What to do with one picture's bytes (see {@link compressPictureBytes}). */
export interface PictureBytesRequest {
	drawn?: { widthInches: number; heightInches: number };
	/**
	 * The pixel limits themselves, for a picture used several times with different crops (the
	 * most any use needs, from {@link pictureTargetPixels}); replaces `drawn`.
	 */
	target?: { maxWidthPx: number; maxHeightPx: number };
	crop?: PictureCropEdges;
	targetPpi: number;
	/** Cut the cropped areas out of the stored image (only when `crop` is positive). */
	deleteCrop?: boolean;
	/** Keep PNG as PNG and JPEG as JPEG (the editors do: no lossy change without need). */
	keepFormat?: boolean;
	jpegQuality?: number;
	codec?: RasterPictureCodec;
	imageLimits?: ImageLimits;
}

/**
 * Downsamples (never upscales) and, on request, crops one picture's bytes, with the same codec
 * and limits as {@link compressPackagePictures}. Vector pictures and animated GIFs are skipped, an
 * image that would not get smaller is skipped, and so is anything over the pixel or byte limits.
 */
export async function compressPictureBytes(
	bytes: Uint8Array,
	mimeType: string,
	request: PictureBytesRequest,
): Promise<import('../drawingml/raster-resample').CompressRasterOutcome> {
	const { compressRasterImage } = await import('../drawingml/raster-resample');
	const { maxWidthPx, maxHeightPx } =
		request.target ??
		pictureTargetPixels(
			request.drawn,
			request.crop,
			request.targetPpi,
			request.deleteCrop === true,
		);
	return compressRasterImage(bytes, mimeType, {
		maxWidthPx,
		maxHeightPx,
		...(request.crop ? { crop: request.crop } : {}),
		deleteCrop: request.deleteCrop === true && request.crop !== undefined,
		jpegQuality: request.jpegQuality ?? 0.85,
		...(request.imageLimits ? { limits: request.imageLimits } : {}),
		...(request.codec ? { codec: request.codec } : {}),
		...(request.keepFormat ? { keepFormat: true } : {}),
	});
}

export interface RewrittenPackagePicture {
	partName: string;
	newPartName: string;
	bytesBefore: number;
	bytesAfter: number;
	widthBefore: number;
	heightBefore: number;
	widthAfter: number;
	heightAfter: number;
	deletedCrop: boolean;
}

export interface SkippedPackagePicture {
	partName: string;
	reason:
		| 'vector'
		| 'animated-gif'
		| 'unsupported'
		| 'over-limit'
		| 'not-smaller'
		| 'color-profile'
		| 'unreferenced';
}

export interface CompressPackagePicturesReport {
	bytesBefore: number;
	bytesAfter: number;
	rewritten: RewrittenPackagePicture[];
	skipped: SkippedPackagePicture[];
}

export interface CompressPackagePicturesResult {
	bytes: Uint8Array;
	report: CompressPackagePicturesReport;
}

interface MediaUsage {
	maxWidthInches: number;
	maxHeightInches: number;
	crops: (readonly [number, number, number, number] | undefined)[];
	xmlParts: Set<string>;
}

function ownerPartOfRels(relsPath: string): string {
	const idx = relsPath.lastIndexOf('/_rels/');
	if (idx < 0) return '';
	const dir = relsPath.slice(0, idx);
	const file = relsPath.slice(idx + '/_rels/'.length).replace(/\.rels$/i, '');
	return dir ? `${dir}/${file}` : file;
}

function parseSrcRect(block: string): readonly [number, number, number, number] | undefined {
	const m = /<a:srcRect\b([^>]*)\/?>/.exec(block);
	if (!m) return undefined;
	const attrs = m[1]!;
	const num = (name: string) => {
		const hit = new RegExp(`\\b${name}="(-?\\d+)"`).exec(attrs);
		return hit ? Number(hit[1]) / 100_000 : 0;
	};
	const crop: readonly [number, number, number, number] = [num('l'), num('t'), num('r'), num('b')];
	return crop.some((v) => v !== 0) ? crop : undefined;
}

function parseExtentInches(block: string): { w: number; h: number } | undefined {
	// Match wp:extent, xdr:ext, or a:ext cx="..." cy="..."
	const m = /<(?:wp:extent|xdr:ext|a:ext)\b([^>]*)>/.exec(block);
	if (!m) return undefined;
	const attrs = m[1]!;
	const cxMatch = /\bcx="(\d+)"/.exec(attrs);
	const cyMatch = /\bcy="(\d+)"/.exec(attrs);
	if (!cxMatch || !cyMatch) return undefined;
	const cx = Number(cxMatch[1]);
	const cy = Number(cyMatch[1]);
	if (!(cx > 0 && cy > 0)) return undefined;
	return { w: cx / EMU_PER_INCH, h: cy / EMU_PER_INCH };
}

function scanXmlUsages(
	xmlPart: string,
	xml: string,
	relMap: Map<string, string>,
	usages: Map<string, MediaUsage>,
): void {
	// Scan pic:pic / p:pic / xdr:pic / wp:inline / wp:anchor blocks containing r:embed
	const blockRe = /<(wp:inline|wp:anchor|p:pic|xdr:pic|pic:pic)\b[\s\S]*?<\/\1>/g;
	const seenIds = new Set<string>();
	let match: RegExpExecArray | null;
	while ((match = blockRe.exec(xml)) !== null) {
		const block = match[0];
		const embed = /\br:embed="([^"]+)"/.exec(block);
		if (!embed) continue;
		const rId = embed[1]!;
		const target = relMap.get(rId);
		if (!target) continue;
		seenIds.add(rId);
		const extent = parseExtentInches(block);
		const crop = parseSrcRect(block);
		let usage = usages.get(target);
		if (!usage) {
			usage = { maxWidthInches: 0, maxHeightInches: 0, crops: [], xmlParts: new Set() };
			usages.set(target, usage);
		}
		if (extent) {
			if (extent.w > usage.maxWidthInches) usage.maxWidthInches = extent.w;
			if (extent.h > usage.maxHeightInches) usage.maxHeightInches = extent.h;
		}
		usage.crops.push(crop);
		usage.xmlParts.add(xmlPart);
	}
	// Fallback: any r:embed or r:id pointing to a media part outside standard pic containers
	const anyRefRe = /\br:(?:embed|id)="([^"]+)"/g;
	while ((match = anyRefRe.exec(xml)) !== null) {
		const rId = match[1]!;
		if (seenIds.has(rId)) continue;
		const target = relMap.get(rId);
		if (!target) continue;
		let usage = usages.get(target);
		if (!usage) {
			usage = { maxWidthInches: 0, maxHeightInches: 0, crops: [], xmlParts: new Set() };
			usages.set(target, usage);
		}
		usage.crops.push(undefined);
		usage.xmlParts.add(xmlPart);
	}
}

function sharedCrop(
	crops: (readonly [number, number, number, number] | undefined)[],
): readonly [number, number, number, number] | undefined {
	if (crops.length === 0) return undefined;
	const first = crops[0];
	if (!first) return undefined;
	for (let i = 1; i < crops.length; i++) {
		const c = crops[i];
		if (!c || c[0] !== first[0] || c[1] !== first[1] || c[2] !== first[2] || c[3] !== first[3])
			return undefined;
	}
	return first;
}

function mimeFromExtension(partName: string): string {
	const ext = partName.slice(partName.lastIndexOf('.') + 1).toLowerCase();
	switch (ext) {
		case 'png':
			return 'image/png';
		case 'jpg':
		case 'jpeg':
			return 'image/jpeg';
		case 'gif':
			return 'image/gif';
		case 'bmp':
			return 'image/bmp';
		case 'tif':
		case 'tiff':
			return 'image/tiff';
		case 'svg':
			return 'image/svg+xml';
		case 'emf':
			return 'image/x-emf';
		case 'wmf':
			return 'image/x-wmf';
		default:
			return 'application/octet-stream';
	}
}

function replaceExtension(partName: string, ext: string): string {
	const dot = partName.lastIndexOf('.');
	const stem = dot > partName.lastIndexOf('/') ? partName.slice(0, dot) : partName;
	return `${stem}.${ext}`;
}

/**
 * Compress raster pictures inside a DOCX, XLSX, or PPTX package without a browser or editor.
 */
export async function compressPackagePictures(
	bytes: Uint8Array,
	options: CompressPackagePicturesOptions = {},
): Promise<CompressPackagePicturesResult> {
	const targetPpi = options.targetPpi ?? 150;
	const deleteCroppedAreas = options.deleteCroppedAreas ?? false;
	const jpegQuality = options.jpegQuality ?? 0.85;
	const zipLimits = options.zipLimits ?? DEFAULT_ZIP_LIMITS;
	const { compressRasterImage } = await import('../drawingml/raster-resample');
	const imageLimits =
		options.imageLimits ?? (await import('../drawingml/raster-image')).RASTER_IMAGE_LIMITS;

	const archive = indexZipArchive(bytes, zipLimits);
	if (!archive) throw new Error('Invalid OOXML ZIP package.');
	const decoder = new TextDecoder('utf-8');
	let totalRead = 0;
	const readEntry = (name: string): Uint8Array => {
		const entry = archive.entries.get(name)!;
		const out = inflateZipEntry(entry, {
			limits: zipLimits,
			alreadyRead: totalRead,
		});
		totalRead += out.byteLength;
		return out;
	};

	const mediaParts = archive.order.filter((name) => MEDIA_PART_RE.test(name));
	const mediaSet = new Set(mediaParts);
	const relsByPart = new Map<
		string,
		{ relsPath: string; xml: string; targets: Map<string, string> }
	>();
	const usages = new Map<string, MediaUsage>();

	for (const relsPath of archive.order) {
		if (!isRelsPart(relsPath)) continue;
		const owner = ownerPartOfRels(relsPath);
		const xml = decoder.decode(readEntry(relsPath));
		const parsed = parseRelationships(xml);
		const targets = new Map<string, string>();
		for (const rel of parsed.values()) {
			if (rel.mode === 'External') continue;
			const resolved = resolvePartPath(owner, rel.target).replace(/^\//, '');
			if (mediaSet.has(resolved)) targets.set(rel.id, resolved);
		}
		if (targets.size > 0) {
			relsByPart.set(owner, { relsPath, xml, targets });
			if (archive.entries.has(owner)) {
				const ownerXml = decoder.decode(readEntry(owner));
				scanXmlUsages(owner, ownerXml, targets, usages);
			}
		}
	}

	const updates = new Map<string, Uint8Array | string>();
	const deletes = new Set<string>();
	const renamed = new Map<string, string>();
	const croppedRIdsByXml = new Map<string, Set<string>>();
	const rewritten: RewrittenPackagePicture[] = [];
	const skipped: SkippedPackagePicture[] = [];

	const ctXml = archive.entries.has('[Content_Types].xml')
		? decoder.decode(readEntry('[Content_Types].xml'))
		: undefined;
	const contentTypes = parseContentTypes(ctXml);
	let needJpgContentType = false;
	let needPngContentType = false;

	for (const partName of mediaParts) {
		const usage = usages.get(partName);
		const raw = readEntry(partName);
		const mimeHint = contentTypes.overrides.get(`/${partName}`) ?? mimeFromExtension(partName);

		const crop = usage ? sharedCrop(usage.crops) : undefined;
		// When drawn dimensions are known, target pixels = drawn inches * targetPpi (adjusted for crop if kept).
		const { maxWidthPx, maxHeightPx } = pictureTargetPixels(
			usage && usage.maxWidthInches > 0 && usage.maxHeightInches > 0
				? { widthInches: usage.maxWidthInches, heightInches: usage.maxHeightInches }
				: undefined,
			crop,
			targetPpi,
			deleteCroppedAreas,
		);

		const outcome = await compressRasterImage(raw, mimeHint, {
			maxWidthPx,
			maxHeightPx,
			...(crop ? { crop } : {}),
			deleteCrop: deleteCroppedAreas && crop !== undefined,
			jpegQuality,
			limits: imageLimits,
			...(options.codec ? { codec: options.codec } : {}),
		});

		if (outcome.status === 'skipped') {
			skipped.push({ partName, reason: outcome.reason });
			continue;
		}

		const targetExt = outcome.mimeType === 'image/jpeg' ? 'jpg' : 'png';
		let newPartName = partName;
		if (!partName.toLowerCase().endsWith(`.${targetExt}`)) {
			let candidate = replaceExtension(partName, targetExt);
			let suffix = 1;
			while ((archive.entries.has(candidate) && candidate !== partName) || updates.has(candidate)) {
				candidate = replaceExtension(partName, `${suffix++}.${targetExt}`);
			}
			newPartName = candidate;
			renamed.set(partName, newPartName);
			deletes.add(partName);
			if (targetExt === 'jpg') needJpgContentType = true;
			else needPngContentType = true;
		}
		updates.set(newPartName, outcome.bytes);

		if (outcome.deletedCrop && usage) {
			for (const owner of usage.xmlParts) {
				const relInfo = relsByPart.get(owner);
				if (!relInfo) continue;
				for (const [rId, target] of relInfo.targets) {
					if (target !== partName) continue;
					let set = croppedRIdsByXml.get(owner);
					if (!set) {
						set = new Set();
						croppedRIdsByXml.set(owner, set);
					}
					set.add(rId);
				}
			}
		}

		rewritten.push({
			partName,
			newPartName,
			bytesBefore: raw.byteLength,
			bytesAfter: outcome.bytes.byteLength,
			widthBefore: outcome.widthBefore,
			heightBefore: outcome.heightBefore,
			widthAfter: outcome.width,
			heightAfter: outcome.height,
			deletedCrop: outcome.deletedCrop,
		});
	}

	// Update .rels targets for renamed media parts
	if (renamed.size > 0) {
		for (const { relsPath, xml, targets } of relsByPart.values()) {
			let updatedXml = xml;
			let changed = false;
			for (const [rId, oldTarget] of targets) {
				const newTarget = renamed.get(oldTarget);
				if (!newTarget) continue;
				const oldFile = oldTarget.slice(oldTarget.lastIndexOf('/') + 1);
				const newFile = newTarget.slice(newTarget.lastIndexOf('/') + 1);
				const escapedId = rId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
				const escapedOldFile = oldFile.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
				updatedXml = updatedXml.replace(
					new RegExp(
						`(<Relationship\\b[^>]*\\bId="${escapedId}"[^>]*\\bTarget="[^"]*?)${escapedOldFile}(")`,
					),
					`$1${newFile}$2`,
				);
				changed = true;
			}
			if (changed) updates.set(relsPath, updatedXml);
		}
	}

	// Strip <a:srcRect .../> from XML blocks whose crop was baked into the image
	for (const [owner, rIds] of croppedRIdsByXml) {
		const entry = archive.entries.get(owner);
		if (!entry) continue;
		const xml = decoder.decode(inflateZipEntry(entry, { limits: zipLimits }));
		const updated = xml.replace(
			/<(wp:inline|wp:anchor|p:pic|xdr:pic|pic:pic)\b[\s\S]*?<\/\1>/g,
			(block) => {
				const embed = /\br:embed="([^"]+)"/.exec(block);
				if (!embed || !rIds.has(embed[1]!)) return block;
				return block.replace(/<a:srcRect\b[^>]*\/>/g, '');
			},
		);
		if (updated !== xml) updates.set(owner, updated);
	}

	// Ensure [Content_Types].xml declares jpg/png if extensions changed
	if (needJpgContentType || needPngContentType) {
		if (needJpgContentType && !contentTypes.defaults.has('jpg'))
			contentTypes.defaults.set('jpg', 'image/jpeg');
		if (needPngContentType && !contentTypes.defaults.has('png'))
			contentTypes.defaults.set('png', 'image/png');
		for (const [oldPart, newPart] of renamed) {
			if (contentTypes.overrides.has(`/${oldPart}`)) {
				contentTypes.overrides.delete(`/${oldPart}`);
				contentTypes.overrides.set(
					`/${newPart}`,
					newPart.endsWith('.jpg') ? 'image/jpeg' : 'image/png',
				);
			}
		}
		updates.set('[Content_Types].xml', buildContentTypesXml(contentTypes));
	}

	const outBytes =
		updates.size === 0 && deletes.size === 0
			? bytes
			: writeZipIncrementalSync(archive, updates, deletes);

	return {
		bytes: outBytes,
		report: {
			bytesBefore: bytes.byteLength,
			bytesAfter: outBytes.byteLength,
			rewritten,
			skipped,
		},
	};
}
