// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
import { imageContentType } from '../drawingml/image-content-type';
import { readJpegPhysicalHeightPt } from '../drawingml/jpeg-header';
import { pngChunks } from '../drawingml/raster-decode';
import { resolvePartPath, type Relationship } from '../opc/relationships';
import type { NumberingPictureBullet } from './numbering-model';
import { getR, getW, type XmlElement } from './xml';

/** The numbering part's relationships, used to resolve picture bullet images. */
export type NumberingRelationships = ReadonlyMap<string, Relationship>;
export const NUMBERING_PART = 'word/numbering.xml';

const descendants = (root: XmlElement, local: string): XmlElement[] =>
	Array.from(root.getElementsByTagName('*')).filter(
		(node): node is XmlElement => node.nodeType === 1 && (node as XmlElement).localName === local,
	);

const points = (style: string, property: string): number | undefined => {
	const match = new RegExp(`(?:^|;)\\s*${property}:\\s*([\\d.]+)(pt|px|in|cm|mm)?`, 'i').exec(
		style,
	);
	if (!match) return undefined;
	const value = Number(match[1]);
	const unit = (match[2] ?? 'pt').toLowerCase();
	const factor = { pt: 1, px: 0.75, in: 72, cm: 72 / 2.54, mm: 72 / 25.4 }[unit] ?? 1;
	return Number.isFinite(value) && value > 0 ? value * factor : undefined;
};

function parsePictureBullet(element: XmlElement, rels: NumberingRelationships) {
	const id = getW(element, 'numPicBulletId');
	if (id === undefined) return undefined;
	// Older files: w:pict/v:shape/v:imagedata[r:id]; newer ones: w:drawing with an a:blip[r:embed].
	const imagedata = descendants(element, 'imagedata')[0];
	const blip = descendants(element, 'blip')[0];
	const relId = (imagedata && getR(imagedata, 'id')) || (blip && getR(blip, 'embed')) || undefined;
	const rel = relId ? rels.get(relId) : undefined;
	if (!rel || rel.mode === 'External') return undefined;
	const partName = resolvePartPath(NUMBERING_PART, rel.target);
	const result: NumberingPictureBullet = {
		id,
		partName,
		contentType: imageContentType(partName),
	};
	const shape = descendants(element, 'shape')[0];
	if (shape && imagedata) result.legacyVml = true;
	const style = shape?.getAttribute('style') ?? '';
	let width = points(style, 'width');
	let height = points(style, 'height');
	const extent = descendants(element, 'extent')[0];
	if (extent && width === undefined && height === undefined) {
		const cx = Number(extent.getAttribute('cx'));
		const cy = Number(extent.getAttribute('cy'));
		if (cx > 0 && cy > 0) {
			width = cx / 12700;
			height = cy / 12700;
		}
	}
	if (width !== undefined) result.widthPt = width;
	if (height !== undefined) result.heightPt = height;
	return result;
}

/** Reads every `w:numPicBullet` whose image resolves through the numbering relationships. */
export function parseNumberingPictureBullets(
	root: XmlElement,
	rels: NumberingRelationships | undefined,
): Record<string, NumberingPictureBullet> {
	const bullets: Record<string, NumberingPictureBullet> = Object.create(null);
	if (!rels) return bullets;
	for (const element of descendants(root, 'numPicBullet')) {
		const parsed = parsePictureBullet(element, rels);
		if (parsed) bullets[parsed.id] = parsed;
	}
	return bullets;
}

const pictureHeights = new Map<string, (bytes: Uint8Array) => number | undefined>([
	['image/png', pngPhysicalHeight],
	['image/gif', gifPhysicalHeight],
	['image/jpeg', readJpegPhysicalHeightPt],
]);

/** Reads physical height from supported embedded VML pictures, without decoding media. */
export function resolvePictureBulletIntrinsicHeights(
	bullets: readonly NumberingPictureBullet[],
	media: ReadonlyMap<string, Uint8Array>,
): void {
	const heights = new Map<string, number | undefined>();
	for (const bullet of bullets) {
		if (!bullet.legacyVml || !bullet.widthPt || !bullet.heightPt) continue;
		if (!heights.has(bullet.partName)) {
			const bytes = media.get(bullet.partName);
			const readHeight = pictureHeights.get(bullet.contentType);
			heights.set(
				bullet.partName,
				bytes && bytes.byteLength <= MAX_PICTURE_BULLET_BYTES ? readHeight?.(bytes) : undefined,
			);
		}
		const height = heights.get(bullet.partName);
		if (height !== undefined) bullet.intrinsicHeightPt = height;
	}
}

/**
 * The height of a raster image in points at its own resolution, or undefined when it is not a PNG,
 * JPEG or GIF this can read or names no resolution (a JPEG without one).
 */
export const rasterPhysicalHeightPt = (
	bytes: Uint8Array,
	contentType: string,
): number | undefined => pictureHeights.get(contentType)?.(bytes);

const MAX_PICTURE_BULLET_BYTES = 8 * 1024 * 1024;
const MAX_PICTURE_BULLET_DIMENSION = 16384;

function gifPhysicalHeight(bytes: Uint8Array): number | undefined {
	if (bytes.length < 13) return;
	const signature = String.fromCharCode(...bytes.subarray(0, 6));
	if (signature !== 'GIF87a' && signature !== 'GIF89a') return;
	// Use only the logical screen descriptor. Image rendering validates the frame separately.
	const screen = new DataView(bytes.buffer, bytes.byteOffset, 13);
	const width = screen.getUint16(6, true);
	const height = screen.getUint16(8, true);
	if (!width || !height || Math.max(width, height) > MAX_PICTURE_BULLET_DIMENSION) return;
	// Word converts the logical GIF canvas at 96 dpi (72 points per inch).
	return (height * 3) / 4;
}

function pngPhysicalHeight(bytes: Uint8Array): number | undefined {
	if (bytes.length < 33) return;
	if (![137, 80, 78, 71, 13, 10, 26, 10].every((byte, i) => bytes[i] === byte)) return;
	const chunks = pngChunks(bytes);
	const header = chunks[0];
	if (header?.type !== 'IHDR' || header.data.length !== 13) return;
	const physical = chunks.find(({ type }) => type === 'pHYs')?.data;
	const pixelHeight = new DataView(header.data.buffer, header.data.byteOffset, 13).getUint32(4);
	if (!pixelHeight || pixelHeight > MAX_PICTURE_BULLET_DIMENSION) return;
	const ppm =
		physical?.length === 9 && physical[8] === 1
			? new DataView(physical.buffer, physical.byteOffset, 9).getUint32(4)
			: 0;
	// A PNG without physical units is 96 dpi in Word; a metric density gives pixels per metre.
	return ppm ? (pixelHeight * 72) / (ppm * 0.0254) : (pixelHeight * 3) / 4;
}

/**
 * The drawn size of a picture bullet in points. Word 16 draws the picture 2 pt shorter than the
 * marker's font size when its VML shape keeps the image's intrinsic size. Resizing the shape
 * scales both dimensions relative to that intrinsic height, without changing the source picture.
 * For other picture bullets and incomplete geometry, use the authored aspect ratio.
 */
export function pictureBulletSizePt(
	picture: Pick<NumberingPictureBullet, 'widthPt' | 'heightPt' | 'intrinsicHeightPt'>,
	fontSizePt: number,
): { widthPt: number; heightPt: number } {
	const heightPt = Math.max(1, fontSizePt - 2);
	const { widthPt, heightPt: authored, intrinsicHeightPt } = picture;
	if (widthPt && authored && intrinsicHeightPt) {
		const scale = heightPt / intrinsicHeightPt;
		const width = widthPt * scale;
		const height = authored * scale;
		if (width > 0 && height > 0 && Math.max(width, height) <= 12288)
			return { widthPt: width, heightPt: height };
	}
	const aspect = widthPt && authored ? widthPt / authored : 1;
	return { widthPt: heightPt * aspect, heightPt };
}
