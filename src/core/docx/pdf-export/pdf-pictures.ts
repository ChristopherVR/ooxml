/**
 * Pictures for the Word PDF export: JPEG bytes go into the file as they are (no re-encoding,
 * original resolution). Eligible PNGs keep their compressed scanlines, subject to Word's print
 * resolution for dense indexed pictures. Other non-interlaced PNGs, GIF first frames and supported
 * BMP/TIFF pictures decode into pixels. Metafiles and shapes go
 * through `pdf-drawings.ts`. Remaining pictures use the host decoder or are reported. DOM-free.
 */
import { RASTER_IMAGE_LIMITS } from '../../drawingml/index';
import { decodeGifFirstFrame } from '../../drawingml/gif-decode';
import { inspectRasterImageStructure } from '../../drawingml/raster-image';
import { opaquePngStream } from '../../drawingml/png-stream';
import type { LayoutObject } from '../layout/index';
import { isDirectPictureBox, pictureFrameExtentPx } from '../layout/picture-print-box';
import { drawBlurredSilhouette } from '../../pdf/write/pdf-blur-mask';
import { WASHOUT_LUMINANCE } from '../picture-watermark';
import { parsePath } from '../../pdf/write/pdf-path';
import {
	optimizePdfPicture,
	pdfPictureResource,
	type PdfOptimizeOptions,
} from '../../pdf/write/pdf-picture-resource';
import type { PdfImageResource, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { DocxPdfDrawings } from './pdf-drawings';
import { pictureTree } from './pdf-objects';
import type { DocxPdfReportBuilder } from './pdf-report';
import { cssRgba } from './pdf-text';
import { paintHorizontalRule } from './pdf-horizontal-rule';
import { monochromePdfPicture, pictureTone } from './pdf-picture-tone';
import { paintWashoutLayer, washedOutResource } from './pdf-washout';

/** RGBA pixels a host decoder returns for a picture format the export cannot read itself. */
export interface DecodedPicture {
	width: number;
	height: number;
	/** 8-bit RGBA, `width * height * 4` bytes. */
	rgba: Uint8Array | Uint8ClampedArray;
}

export type DocxPdfMedia =
	| ReadonlyMap<string, Uint8Array>
	| ((partName: string) => Uint8Array | undefined);

export type DocxPdfPictureDecoder = (
	bytes: Uint8Array,
	contentType: string,
) => Promise<DecodedPicture | undefined> | DecodedPicture | undefined;

/** A picture to draw: what the layout's inline objects and floats have in common. */
export type DocxPdfPicture = Pick<
	LayoutObject,
	| 'partName'
	| 'contentType'
	| 'widthPx'
	| 'heightPx'
	| 'transform'
	| 'pictureFill'
	| 'shadow'
	| 'chart'
	| 'textBox'
	| 'textBoxLayout'
	| 'groupTextBoxes'
	| 'inlineEffectExtentPx'
	| 'rule'
> & { inFloatingTable?: true };

/** Portion of the resource still visible after cropping along each axis. */
function visibleFraction(picture: DocxPdfPicture) {
	const crop = picture.pictureFill?.crop;
	return {
		x: Math.max(0.01, 1 - (crop?.cropLeft ?? 0) - (crop?.cropRight ?? 0)),
		y: Math.max(0.01, 1 - (crop?.cropTop ?? 0) - (crop?.cropBottom ?? 0)),
	};
}

/** True for the luminance effect a VML picture's washout (`gain`, `blacklevel`) becomes. */
function isWashout(fill: DocxPdfPicture['pictureFill']): boolean {
	return !!fill?.effects?.some(
		(effect) =>
			effect.kind === 'luminance' &&
			effect.brightness === WASHOUT_LUMINANCE.brightness &&
			effect.contrast === WASHOUT_LUMINANCE.contrast,
	);
}

function fromRgba(picture: DecodedPicture): PdfImageResource | undefined {
	const { width, height, rgba } = picture;
	if (
		!Number.isSafeInteger(width) ||
		!Number.isSafeInteger(height) ||
		width <= 0 ||
		height <= 0 ||
		width > RASTER_IMAGE_LIMITS.maxDimension ||
		height > RASTER_IMAGE_LIMITS.maxDimension ||
		width * height > RASTER_IMAGE_LIMITS.maxPixels ||
		rgba.length !== width * height * 4
	)
		return undefined;
	const rgb = new Uint8Array(width * height * 3);
	const alpha = new Uint8Array(width * height);
	let translucent = false;
	for (let pixel = 0; pixel < width * height; pixel++) {
		rgb[pixel * 3] = rgba[pixel * 4]!;
		rgb[pixel * 3 + 1] = rgba[pixel * 4 + 1]!;
		rgb[pixel * 3 + 2] = rgba[pixel * 4 + 2]!;
		alpha[pixel] = rgba[pixel * 4 + 3]!;
		if (alpha[pixel] !== 255) translucent = true;
	}
	return { width, height, data: rgb, ...(translucent ? { alpha: { data: alpha } } : {}) };
}

/** Reads, decodes and caches each picture part once per export. */
export class DocxPdfPictures {
	readonly #resources = new Map<string, PdfImageResource | null>();
	readonly #toneResources = new Map<string, PdfImageResource | null>();
	readonly #groupResources = new Map<string, Promise<PdfImageResource | null>>();
	/** Draws charts, shapes and text boxes; without it they are reported as left out. */
	drawings: DocxPdfDrawings | undefined;
	constructor(
		readonly media: DocxPdfMedia | undefined,
		readonly decoder: DocxPdfPictureDecoder | undefined,
		readonly report: DocxPdfReportBuilder,
		readonly optimize: PdfOptimizeOptions = {},
	) {}

	#bytes(partName: string): Uint8Array | undefined {
		if (!this.media) return undefined;
		return typeof this.media === 'function' ? this.media(partName) : this.media.get(partName);
	}

	/** Loads every picture `pictures` name, so painting stays synchronous. */
	async prepare(pictures: Iterable<DocxPdfPicture>): Promise<void> {
		const list = [...pictureTree(pictures)];
		const maxDrawn = new Map<string, { width: number; height: number }>();
		const reducedIndexedParts = new Set<string>();
		for (const picture of list) {
			if (!picture.partName || picture.chart) continue;
			const prior = maxDrawn.get(picture.partName);
			const fraction = visibleFraction(picture);
			maxDrawn.set(picture.partName, {
				width: Math.max(prior?.width ?? 0, picture.widthPx / fraction.x),
				height: Math.max(prior?.height ?? 0, picture.heightPx / fraction.y),
			});
		}
		for (const picture of list) {
			if (picture.chart) {
				await this.drawings?.prepare(picture);
				continue;
			}
			if (!picture.partName || this.#resources.has(picture.partName)) continue;
			const bytes = this.#bytes(picture.partName);
			let resource: PdfImageResource | null = null;
			if (bytes) {
				const drawn = maxDrawn.get(picture.partName) ?? {
					width: picture.widthPx,
					height: picture.heightPx,
				};
				const metafile = await this.drawings?.prepareMetafile(picture.partName, bytes, drawn);
				if (metafile !== 'vector') {
					const preserveOpaquePng =
						!isWashout(picture.pictureFill) && this.optimize.optimizeFor !== 'minimumSize';
					resource =
						(metafile && fromRgba(metafile)) ??
						(await this.decode(bytes, picture.contentType, preserveOpaquePng));
					if (resource && this.optimize.optimizeFor === 'minimumSize') {
						const optimized = await optimizePdfPicture(
							resource,
							drawn.width,
							drawn.height,
							this.optimize,
						);
						resource = optimized.resource;
						if (optimized.downsampled) this.report.downsampledPicture();
					} else if (resource?.palette && resource.bitsPerComponent === 8) {
						const { reduceIndexedPdfPicture } = await import('./pdf-picture-resolution');
						const reduced = reduceIndexedPdfPicture(bytes, resource, drawn.width, drawn.height);
						if (reduced) {
							resource = reduced;
							reducedIndexedParts.add(picture.partName);
							this.report.downsampledPicture();
						}
					}
				}
			}
			this.#resources.set(
				picture.partName,
				resource?.filter === 'DCTDecode' ? { ...resource, interpolate: true } : resource,
			);
		}
		for (const picture of list) {
			const tone = pictureTone(picture.pictureFill?.effects);
			if (tone === undefined) continue;
			const key = JSON.stringify([picture.partName, tone]);
			if (this.#toneResources.has(key)) continue;
			const resource = this.#resources.get(picture.partName);
			const decode = () => {
				const bytes = this.#bytes(picture.partName);
				return bytes ? this.decode(bytes, picture.contentType) : Promise.resolve(null);
			};
			const reduced = reducedIndexedParts.has(picture.partName) ? resource : undefined;
			const source = reduced ? await decode() : resource;
			let monochrome = source && (await monochromePdfPicture(source, tone, decode));
			if (monochrome && reduced) {
				const { resizePdfRgb } = await import('./pdf-picture-resolution');
				monochrome = resizePdfRgb(monochrome, reduced.width, reduced.height);
			}
			this.#toneResources.set(key, monochrome ?? null);
			if (!monochrome && (resource || this.drawings?.hasMetafile(picture.partName)))
				this.report.note('A picture could not be converted to grayscale or black and white.');
		}
	}

	/** A loaded picture part, after `prepare`. */
	resource(partName: string): PdfImageResource | undefined {
		return this.#resources.get(partName) ?? undefined;
	}

	/** Decodes a picture used by the generated SVG of a Word drawing group. */
	groupResource(partName: string, contentType: string): Promise<PdfImageResource | null> {
		const cached = this.#groupResources.get(partName);
		if (cached) return cached;
		const bytes = this.#bytes(partName);
		if (!bytes) return Promise.resolve(null);
		const resource = this.decode(bytes, contentType, true).then((image) =>
			image?.filter === 'DCTDecode' ? { ...image, interpolate: true } : image,
		);
		this.#groupResources.set(partName, resource);
		return resource;
	}

	/** Builds an image resource using the encoded bytes, built-in decoders or the host. */
	async decode(
		bytes: Uint8Array,
		contentType: string,
		preserveOpaquePng = false,
	): Promise<PdfImageResource | null> {
		const image = pdfPictureResource(bytes, {
			allowLarge: true,
			...(preserveOpaquePng ? { opaquePng: opaquePngStream } : {}),
			downsampled: () => this.report.note('Large PNG pictures were downsampled for PDF export.'),
		});
		if (image) return image;
		if (bytes.length <= RASTER_IMAGE_LIMITS.maxImageBytes) {
			if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
				const { bmpEncodedImage, decodeBmp } = await import('../../drawingml/bmp-inspection');
				const embedded = bmpEncodedImage(bytes);
				if (embedded) {
					const resource = pdfPictureResource(embedded.bytes);
					if (resource?.width === embedded.width && resource.height === embedded.height)
						return resource;
				}
				const raster = decodeBmp(bytes, RASTER_IMAGE_LIMITS);
				if (raster) {
					const { width, height, rgb, alpha } = raster;
					return { width, height, data: rgb, ...(alpha ? { alpha: { data: alpha } } : {}) };
				}
			} else if (bytes[0] === bytes[1] && (bytes[0] === 0x49 || bytes[0] === 0x4d)) {
				try {
					const { decodeTiffPicture, hasTiffSignature, inspectTiff } =
						await import('../../drawingml/tiff-picture');
					const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
					if (hasTiffSignature(view)) {
						const { width, height, rgb, alpha } = await decodeTiffPicture(
							inspectTiff(view, RASTER_IMAGE_LIMITS, { firstImageOnly: true }),
						);
						return { width, height, data: rgb, ...(alpha ? { alpha: { data: alpha } } : {}) };
					}
				} catch {
					// Unsupported TIFF layouts can still use the host decoder.
				}
			}
		}
		const decoded = await this.decoder?.(bytes, contentType);
		const resource = decoded && fromRgba(decoded);
		if (resource) return resource;
		if (
			bytes.length <= RASTER_IMAGE_LIMITS.maxImageBytes &&
			bytes[0] === 0x47 &&
			bytes[1] === 0x49 &&
			bytes[2] === 0x46
		) {
			try {
				if (inspectRasterImageStructure(bytes, RASTER_IMAGE_LIMITS).mimeType === 'image/gif') {
					const gif = decodeGifFirstFrame(bytes);
					if (gif) return fromRgba(gif) ?? null;
				}
			} catch {
				// Invalid or oversized GIF.
			}
		}
		return null;
	}

	/** Draws a picture into the box at (x, y), cropped as the document crops it. */
	draw(
		page: PdfVectorPage,
		picture: DocxPdfPicture,
		x: number,
		y: number,
		pageFloat = false,
	): void {
		const { widthPx: width, heightPx: height } = picture;
		if (picture.rule) {
			paintHorizontalRule(page, picture, x, y);
			return;
		}
		// A line or connector has a zero extent across it and is still stroked.
		const line = !!picture.chart?.shape && width >= 0 && height >= 0 && width + height > 0;
		if (!line && !(width > 0 && height > 0)) return;
		if (picture.chart) {
			if (this.drawings) this.drawings.draw(page, picture, x, y, pageFloat);
			else
				this.report.omitted(
					picture.chart.equation ? 'equation' : picture.chart.shape ? 'shape' : 'chart',
					'Charts and drawing shapes are not exported to PDF without a drawing painter.',
				);
			return;
		}
		const tone = pictureTone(picture.pictureFill?.effects);
		const resource =
			(tone !== undefined
				? this.#toneResources.get(JSON.stringify([picture.partName, tone]))
				: undefined) ?? this.#resources.get(picture.partName);
		if (!resource && !this.drawings?.hasMetafile(picture.partName)) {
			this.report.omitted(
				'picture',
				`Picture ${picture.partName} (${picture.contentType}) could not be read.`,
			);
			return;
		}
		const { rotation = 0, flipH, flipV } = picture.transform ?? {};
		if (!rotation && !flipH && !flipV) {
			this.#paintPicture(page, picture, x, y, resource);
			return;
		}
		const cx = x + width / 2;
		const cy = y + height / 2;
		const angle = (rotation * Math.PI) / 180;
		const cos = Math.cos(angle);
		const sin = Math.sin(angle);
		const a = flipH ? -cos : cos;
		const b = flipH ? -sin : sin;
		const c = flipV ? sin : -sin;
		const d = flipV ? -cos : cos;
		page.save();
		page.concat([a, b, c, d, cx - a * cx - c * cy, cy - b * cx - d * cy]);
		this.#paintPicture(page, picture, x, y, resource);
		page.restore();
	}

	#paintPicture(
		page: PdfVectorPage,
		picture: DocxPdfPicture,
		x: number,
		y: number,
		resource: PdfImageResource | null | undefined,
	): void {
		const { widthPx: width, heightPx: height } = picture;
		const shadow = picture.shadow;
		const color = shadow && cssRgba(shadow.color);
		if (shadow?.extent && !shadow.blur && resource && !resource.alpha && color) {
			page.save();
			if (shadow.opacity < 1) page.alpha(shadow.opacity);
			page.fillColor(color.r, color.g, color.b);
			page.rect(x + shadow.dx, y + shadow.dy, shadow.extent.widthPx, shadow.extent.heightPx);
			page.op('f');
			page.restore();
		} else if (shadow && !shadow.extent) {
			const fill = color ?? { r: 0, g: 0, b: 0, a: 1 };
			const segments = parsePath(`M 0 0 L ${width} 0 L ${width} ${height} L 0 ${height} Z`);
			if (segments)
				drawBlurredSilhouette(
					page,
					[
						{
							segments,
							fill: 'nonzero',
							matrix: [1, 0, 0, 1, x + shadow.dx, y + shadow.dy],
						},
					],
					shadow.blur / 2,
					fill,
					shadow.opacity,
				);
		}
		const crop = picture.pictureFill?.crop ?? {};
		const left = crop.cropLeft ?? 0;
		const top = crop.cropTop ?? 0;
		const fraction = visibleFraction(picture);
		// Word fits the authored aspect ratio in the physical frame used for printing.
		const scale =
			resource && isDirectPictureBox(picture)
				? Math.min(1, pictureFrameExtentPx(width) / width, pictureFrameExtentPx(height) / height)
				: 1;
		const fullWidth = (width * scale) / fraction.x;
		const fullHeight = (height * scale) / fraction.y;
		page.save();
		page.rect(x, y, width, height);
		page.op('W n');
		const opacity =
			picture.pictureFill?.effects?.reduce(
				(alpha, effect) => (effect.kind === 'alphaModFix' ? alpha * effect.amount : alpha),
				1,
			) ?? 1;
		if (opacity < 1) page.alpha(Math.max(0, opacity));
		if (!resource) {
			page.concat([1, 0, 0, 1, x - left * fullWidth, y - top * fullHeight]);
			this.drawings?.drawMetafile(page, picture.partName, fullWidth, fullHeight);
			page.restore();
			if (isWashout(picture.pictureFill)) paintWashoutLayer(page, x, y, width, height);
			return;
		}
		// The image fills the unit square with y up; the page space is y down.
		page.concat([
			fullWidth,
			0,
			0,
			-fullHeight,
			x - left * fullWidth,
			y - top * fullHeight + fullHeight,
		]);
		const light = isWashout(picture.pictureFill) ? washedOutResource(resource) : undefined;
		page.drawImage(light ?? resource);
		page.restore();
		if (!light && isWashout(picture.pictureFill)) paintWashoutLayer(page, x, y, width, height);
	}
}
