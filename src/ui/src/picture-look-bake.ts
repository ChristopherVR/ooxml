// Draws a picture's look (Remove Background, sharpness, tone, saturation, an artistic effect) into
// its image. Word shows the image it finds, so the result has to be in it; the filters are the ones
// PowerPoint draws live, approximations of Office's own. DOM and canvas only, nothing leaves the
// page.
import {
	readPictureRasterHeader,
	type PictureBackgroundRemoval,
	type PictureLayerSettings,
} from 'ooxml-core/drawingml/picture-look';
import { contextFor, openRaster, type OpenPicture } from './form/picture-compression';
import { correctionFilterTokens, sharpenFilterMarkup } from './picture-correction-filters';
import { pictureFilterNodes } from './picture-paint';
import { rasterSegmentationSample, removeRasterBackground } from './picture-raster';

const NS = 'http://www.w3.org/2000/svg';
/** The strength PowerPoint draws an artistic effect with when the picture names none. */
const DEFAULT_ARTISTIC_RADIUS = 5;

/** The image to draw from, with its size read from the bytes before anything decodes them. */
export async function openPicture(bytes: Uint8Array): Promise<OpenPicture> {
	const copy = new Uint8Array(bytes);
	const header = readPictureRasterHeader(copy.buffer);
	if (!header) throw new Error('Picture type or dimensions are unsupported');
	return openRaster(new Blob([copy], { type: header.type }), header);
}

/** A small copy of a picture to draw previews on, with the width of the whole one. */
export interface PicturePreviewCopy extends OpenPicture {
	fullWidth: number;
}
/** The longest side of a preview's copy, in pixels. */
const MAX_PREVIEW_SIDE = 1024;

/** A copy no larger than a picture `shownWidth` wide needs; close its bitmap when done. */
export async function openPicturePreview(
	bytes: Uint8Array,
	shownWidth: number,
): Promise<PicturePreviewCopy> {
	const data = new Uint8Array(bytes);
	const header = readPictureRasterHeader(data.buffer);
	if (!header) throw new Error('Picture type or dimensions are unsupported');
	const source = new Blob([data], { type: header.type });
	const density = Math.min(2, Math.max(1, globalThis.devicePixelRatio || 1));
	const scale = Math.min(
		1,
		Math.max(1, shownWidth * density) / header.width,
		MAX_PREVIEW_SIDE / Math.max(header.width, header.height),
	);
	const fullWidth = header.width;
	if (scale === 1) return { ...(await openRaster(source, header)), fullWidth };
	// Only the width, so a photo that its file turns keeps its proportions.
	const bitmap = await createImageBitmap(source, {
		resizeWidth: Math.max(1, Math.round(header.width * scale)),
		resizeQuality: 'medium',
	});
	try {
		const context = contextFor(bitmap.width, bitmap.height);
		context.drawImage(bitmap, 0, 0);
		const copy = await context.canvas.convertToBlob({ type: header.type, quality: 0.9 });
		return { bitmap, source: copy, fullWidth };
	} catch (cause) {
		bitmap.close();
		throw cause;
	}
}

const SEPIA = [0.393, 0.769, 0.189, 0.349, 0.686, 0.168, 0.272, 0.534, 0.131];
/** The CSS `sepia()` matrix at `amount` (0 to 1). */
function sepiaMatrix(amount: number): string {
	const at = (index: number) => {
		const same = index % 4 === 0 ? 1 : 0;
		return Math.round((same + (SEPIA[index]! - same) * amount) * 1e6) / 1e6;
	};
	const row = (start: number) => `${at(start)} ${at(start + 1)} ${at(start + 2)} 0 0`;
	return `${row(0)} ${row(3)} ${row(6)} 0 0 0 1 0`;
}

/** A partial sepia and a hue rotation, which only a colour tone uses. */
function toneNode(doc: Document, effect: string, value: number): SVGElement | undefined {
	if (effect !== 'sepia' && effect !== 'hue-rotate') return undefined;
	const node = doc.createElementNS(NS, 'feColorMatrix');
	node.setAttribute('type', effect === 'sepia' ? 'matrix' : 'hueRotate');
	node.setAttribute('values', effect === 'sepia' ? sepiaMatrix(Math.min(1, value)) : String(value));
	return node;
}

/** The filters of `settings`, innermost first: corrections, then the artistic effect. */
function lookFilters(doc: Document, settings: PictureLayerSettings): SVGElement[][] {
	const { sharpen = 0, temperature, saturation, artistic } = settings;
	const css = correctionFilterTokens({
		...(sharpen < 0 && { sharpenSoften: { amount: sharpen * 100000 } }),
		...(temperature !== undefined && { colorTemperature: { colorTemp: temperature } }),
		...(saturation !== undefined && { colorSaturation: { sat: saturation * 100000 } }),
	}).join(' ');
	const tone = (effect: string, value: number) => toneNode(doc, effect, value);
	const corrections = (css && pictureFilterNodes.css(doc, css, tone)) || [];
	if (sharpen > 0) {
		const holder = doc.createElementNS(NS, 'svg');
		holder.innerHTML = sharpenFilterMarkup(sharpen * 100000);
		corrections.push(...(Array.from(holder.children) as SVGElement[]));
	}
	const effect =
		artistic &&
		pictureFilterNodes.artistic(doc, artistic.name, artistic.radius ?? DEFAULT_ARTISTIC_RADIUS);
	if (artistic && !effect) throw new Error('This artistic effect cannot be drawn');
	return [corrections, effect ?? []].filter((nodes) => nodes.length > 0);
}

const dataUrl = (blob: Blob): Promise<string> =>
	new Promise((resolve, reject) => {
		const reader = new FileReader();
		reader.onload = () => resolve(String(reader.result));
		reader.onerror = () => reject(reader.error ?? new Error('Could not read the picture.'));
		reader.readAsDataURL(blob);
	});

/**
 * Draws `source` through `filters`. Blurs and textures are sized for a picture `shownWidth` wide,
 * or `fullWidth` (that of the picture `source` is a copy of) when it is smaller.
 */
async function filterImage(
	doc: Document,
	source: Blob,
	size: { width: number; height: number },
	filters: readonly SVGElement[][],
	shownWidth: number,
	fullWidth: number,
	type: 'image/png' | 'image/jpeg',
): Promise<Blob> {
	const shown =
		Number.isFinite(shownWidth) && shownWidth >= 1 ? Math.min(shownWidth, fullWidth) : fullWidth;
	const height = (size.height * shown) / size.width;
	const svg = doc.createElementNS(NS, 'svg');
	svg.setAttribute('width', String(size.width));
	svg.setAttribute('height', String(size.height));
	svg.setAttribute('viewBox', `0 0 ${shown} ${height}`);
	const picture = doc.createElementNS(NS, 'image');
	picture.setAttribute('href', await dataUrl(source));
	picture.setAttribute('width', String(shown));
	picture.setAttribute('height', String(height));
	picture.setAttribute('preserveAspectRatio', 'none');
	let drawn: SVGElement = picture;
	filters.forEach((nodes, index) => {
		const filter = doc.createElementNS(NS, 'filter');
		filter.id = `look-${index}`;
		for (const [name, value] of [
			['x', '0'],
			['y', '0'],
			['width', '1'],
			['height', '1'],
			['color-interpolation-filters', 'sRGB'],
		] as const)
			filter.setAttribute(name, value);
		filter.append(...nodes);
		const group = doc.createElementNS(NS, 'g');
		group.setAttribute('filter', `url(#look-${index})`);
		group.append(drawn);
		svg.append(filter);
		drawn = group;
	});
	svg.append(drawn);
	const url = URL.createObjectURL(
		new Blob([new XMLSerializer().serializeToString(svg)], { type: 'image/svg+xml' }),
	);
	try {
		const image = doc.createElement('img');
		image.src = url;
		await image.decode();
		const canvas = doc.createElement('canvas');
		canvas.width = size.width;
		canvas.height = size.height;
		const context = canvas.getContext('2d');
		if (!context) throw new Error('Canvas is unavailable');
		// A blur fades out at the edges of the image; a photo has no transparency to fade into.
		if (type === 'image/jpeg') {
			const plain = await createImageBitmap(source);
			context.drawImage(plain, 0, 0, size.width, size.height);
			plain.close();
		}
		context.drawImage(image, 0, 0, size.width, size.height);
		const result = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, type, 0.92));
		if (!result || result.type !== type) throw new Error('The picture could not be encoded');
		return result;
	} finally {
		URL.revokeObjectURL(url);
	}
}

export interface BakedPicture {
	image: Blob;
	/** What was kept, measured again from the marks. */
	removal?: PictureBackgroundRemoval;
}

/** `picture` with `settings` drawn into it, at its own size. A small copy names its `fullWidth`. */
export async function bakePicture(
	doc: Document,
	picture: OpenPicture,
	settings: PictureLayerSettings,
	shownWidth: number,
	fullWidth = picture.bitmap.width,
): Promise<BakedPicture> {
	const { bitmap } = picture;
	let source = picture.source;
	let removal: PictureBackgroundRemoval | undefined;
	if (settings.removal) {
		const removed = await removeRasterBackground(
			bitmap,
			rasterSegmentationSample(bitmap),
			{
				foreground: settings.removal.foregroundMarks ?? [],
				background: settings.removal.backgroundMarks ?? [],
			},
			false,
		);
		source = removed.image;
		removal = removed.removal;
	}
	const filters = lookFilters(doc, settings);
	const image = filters.length
		? await filterImage(
				doc,
				source,
				{ width: bitmap.width, height: bitmap.height },
				filters,
				shownWidth,
				fullWidth,
				source.type === 'image/jpeg' ? 'image/jpeg' : 'image/png',
			)
		: source;
	return { image, ...(removal && { removal }) };
}
