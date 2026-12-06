/**
 * Pictures for the Word PDF export: the standard export resamples dense lossless bitmaps,
 * recompresses supported JPEGs and compresses opaque PNG photos with JPEG when smaller.
 * Eligible lossless PNGs keep their compressed scanlines; other non-interlaced
 * PNGs, GIF first frames and supported BMP/TIFF pictures decode into pixels. Metafiles and shapes go
 * through `pdf-drawings.ts`. Remaining pictures use the host decoder or are reported. DOM-free.
 */
import { RASTER_IMAGE_LIMITS } from '../../drawingml/index';
import { imageContentType as guessContentType } from '../../drawingml/image-content-type';
import { decodeGifFirstFrame } from '../../drawingml/gif-decode';
import { inspectRasterImageStructure } from '../../drawingml/raster-image';
import { opaquePngStream } from '../../drawingml/png-stream';
import type { LayoutObject } from '../layout/index';
import type { LayoutFloatBox } from '../layout/result';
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
import { paintWashoutLayer, washedOutResource } from './pdf-washout';
import { cropWordBitmap, wordBitmapTwipScale } from './pdf-bitmap-resample';
import { paintTransformedInlinePicture } from './pdf-picture-transform';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import type { PictureLook } from '../picture-look';
import { clipToPictureShape } from './pdf-picture-look';
import {
	bakeLookSamples,
	lookKey,
	paintLookOver,
	paintLookUnder,
	paintTurnedPicture,
	pictureTransformMatrix,
	PICTURE_LOOK_NOTE,
	type LookSamples,
} from './pdf-picture-look-samples';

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

/** A picture to draw, with the text wrapping mode when it is an anchored float. */
export type DocxPdfPicture = Pick<
	LayoutObject,
	| 'partName'
	| 'contentType'
	| 'widthPx'
	| 'heightPx'
	| 'pictureFill'
	| 'transform'
	| 'inlinePictureFrame'
	| 'shadow'
	| 'chart'
	| 'textBox'
	| 'textBoxLayout'
	| 'groupTextBoxes'
	| 'inlineEffectExtentPx'
	| 'rule'
	| 'look'
> &
	Pick<LayoutFloatBox, 'wrap'> & { inFloatingTable?: true };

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
	readonly #cropped = new Map<string, PdfImageResource | null>();
	/** A picture's recoloured or soft-edged bitmap and its reflection, by `lookKey`. */
	readonly #looks = new Map<string, LookSamples | null>();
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
					} else if (resource?.filter === 'DCTDecode' && resource.data === bytes) {
						const { wordPrintJpeg } = await import('./pdf-picture-compression');
						resource = await wordPrintJpeg(resource);
					} else if (resource && !metafile && preserveOpaquePng) {
						const { downsampleWordPicture, wordPrintPng } =
							await import('./pdf-picture-compression');
						const resized = await downsampleWordPicture(bytes, resource, drawn.width, drawn.height);
						if (resized) {
							resource = resized;
							this.report.note('Standard PDF export downsampled pictures at 275 ppi or higher.');
						} else if (picture.contentType === 'image/png') {
							resource = await wordPrintPng(bytes, resource);
						}
					}
				}
			}
			this.#resources.set(
				picture.partName,
				resource?.filter === 'DCTDecode' ? { ...resource, interpolate: true } : resource,
			);
		}
		for (const picture of list) await this.#prepareLook(picture);
	}

	/** Bakes the samples a picture's look changes: its colours, soft edge and reflection. */
	async #prepareLook(picture: DocxPdfPicture): Promise<void> {
		const look = picture.look;
		if (
			!look ||
			picture.chart ||
			!(look.recolor || look.softEdgePx || look.reflection || look.bevel || look.camera)
		)
			return;
		const key = lookKey(picture);
		if (this.#looks.has(key)) return;
		const samples = await bakeLookSamples(picture, this.#resources.get(picture.partName));
		this.#looks.set(key, samples ?? null);
		if (!samples) this.report.note(PICTURE_LOOK_NOTE);
	}

	/** A package picture part's resource, read once per export (a picture inside a drawing). */
	async partResource(partName: string): Promise<PdfImageResource | undefined> {
		if (!this.#resources.has(partName)) {
			const bytes = this.#bytes(partName);
			this.#resources.set(
				partName,
				bytes ? await this.decode(bytes, guessContentType(partName)) : null,
			);
		}
		return this.#resources.get(partName) ?? undefined;
	}

	/** A loaded picture part, after `prepare`. */
	resource(partName: string): PdfImageResource | undefined {
		return this.#resources.get(partName) ?? undefined;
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
					const [{ hasTiffSignature, inspectTiff }, { decodeTiffPicture }] = await Promise.all([
						import('../../drawingml/tiff-picture'),
						import('../../drawingml/tiff-decode'),
					]);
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

	/**
	 * Draws a picture into the box at (x, y), cropped as the document crops it, with its glow and
	 * reflection under it and its border over it.
	 */
	draw(
		page: PdfVectorPage,
		picture: DocxPdfPicture,
		x: number,
		y: number,
		placement?: boolean | { centered: boolean; pageHeightPx: number | undefined },
	): void {
		const look = picture.look;
		if (!look || picture.rule || picture.chart) {
			this.#drawBitmap(page, picture, x, y, placement);
			return;
		}
		const samples = this.#looks.get(lookKey(picture)) ?? undefined;
		const box = {
			x: x + (picture.inlinePictureFrame?.left ?? 0),
			y,
			width: picture.widthPx,
			height: picture.heightPx,
		};
		paintLookUnder(page, picture, look, box, samples);
		if (samples?.turned) paintTurnedPicture(page, picture, look, box, samples.turned);
		else this.#drawBitmap(page, picture, x, y, placement, samples?.picture, look);
		paintLookOver(page, picture, look, box);
	}

	#drawBitmap(
		page: PdfVectorPage,
		picture: DocxPdfPicture,
		x: number,
		y: number,
		placement?: boolean | { centered: boolean; pageHeightPx: number | undefined },
		samples?: PdfImageResource,
		look?: PictureLook,
	): void {
		// Word's whole-twip bitmap placement applies to a plain picture; a reshaped or re-sampled one
		// is drawn in its box.
		const insets = picture.pictureFill?.layout?.fillRect;
		const fillRect = insets && Object.values(insets).some(Boolean) ? insets : undefined;
		const plain = !samples && !look?.geometry && !fillRect;
		const pageFloat = placement === true;
		const inline = typeof placement === 'object' ? placement : undefined;
		const { widthPx: width, heightPx: height } = picture;
		const { transform, inlinePictureFrame } = picture;
		x += inlinePictureFrame?.left ?? 0;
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
		const resource = samples ?? this.#resources.get(picture.partName);
		if (!resource && !this.drawings?.hasMetafile(picture.partName)) {
			this.report.omitted(
				'picture',
				`Picture ${picture.partName} (${picture.contentType}) could not be read.`,
			);
			return;
		}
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
		// `a:fillRect` stretches the (cropped) picture into a rectangle inset from the frame by
		// fractions of it (outset when negative); the frame still clips it.
		const fillX = x + (fillRect?.l ?? 0) * width;
		const fillY = y + (fillRect?.t ?? 0) * height;
		const fillWidth = width * (1 - (fillRect?.l ?? 0) - (fillRect?.r ?? 0));
		const fillHeight = height * (1 - (fillRect?.t ?? 0) - (fillRect?.b ?? 0));
		let fullWidth = fillWidth / fraction.x;
		let fullHeight = fillHeight / fraction.y;
		let bitmapX = fillX - left * fullWidth;
		let bitmapBottom = fillY - top * fullHeight + fullHeight;
		const washout = isWashout(picture.pictureFill);
		if (
			plain &&
			resource &&
			inline?.pageHeightPx !== undefined &&
			!transform &&
			!washout &&
			(fraction.x < 1 || fraction.y < 1)
		) {
			const key = JSON.stringify([
				picture.partName,
				crop.cropLeft,
				crop.cropTop,
				crop.cropRight,
				crop.cropBottom,
			]);
			if (!this.#cropped.has(key)) this.#cropped.set(key, cropWordBitmap(resource, crop) ?? null);
			const cropped = this.#cropped.get(key);
			if (cropped) {
				const wholeTwipPt = (px: number) => Math.round(px * 15) / 20;
				const imageLeft = wholeTwipPt(wordPdfPx(x));
				const imageRight = wholeTwipPt(wordPdfPx(x + width));
				const imageTop = wholeTwipPt(wordPdfBorderPx(y));
				const imageBottom = wholeTwipPt(wordPdfBorderPx(y + height));
				if (imageRight > imageLeft && imageBottom > imageTop) {
					inWordPdfPagePoints(page, inline.pageHeightPx, () => {
						page.concat([
							imageRight - imageLeft,
							0,
							0,
							imageBottom - imageTop,
							imageLeft,
							page.height - imageBottom,
						]);
						page.drawImage(cropped);
					});
					return;
				}
			}
		}
		if (plain && resource && fraction.x === 1 && fraction.y === 1 && left === 0 && top === 0) {
			// Word fits the uncropped bitmap to the inner whole-twip box, keeping its aspect ratio.
			const scale = wordBitmapTwipScale(width, height);
			if (scale > 0) {
				// Word writes bitmap matrices in points with five significant digits.
				fullWidth = Number(((width * scale * 72) / 96).toPrecision(5)) * (96 / 72);
				fullHeight = Number(((height * scale * 72) / 96).toPrecision(5)) * (96 / 72);
				if (inline?.centered) bitmapX += (width - fullWidth) / 2;
				bitmapBottom = y + fullHeight;
				if (inline?.pageHeightPx !== undefined) {
					const bottomPt = page.height - ((y + height * scale) * 72) / 96;
					bitmapBottom = inline.pageHeightPx - Number(bottomPt.toPrecision(5)) * (96 / 72);
				}
			}
			if (transform && inline?.pageHeightPx !== undefined && !washout) {
				paintTransformedInlinePicture(page, resource, transform, {
					x: bitmapX,
					y,
					width,
					height,
					bitmapWidth: fullWidth,
					bitmapHeight: fullHeight,
					pageHeightPx: inline.pageHeightPx,
					frame: inlinePictureFrame,
				});
				return;
			}
		}
		if (transform) {
			page.save();
			page.concat(pictureTransformMatrix(picture, { x, y, width, height }));
		}
		page.save();
		clipToPictureShape(page, look, { x, y, width, height });
		const opacity =
			picture.pictureFill?.effects?.reduce(
				(alpha, effect) => (effect.kind === 'alphaModFix' ? alpha * effect.amount : alpha),
				1,
			) ?? 1;
		if (opacity < 1) page.alpha(Math.max(0, opacity));
		if (!resource) {
			page.concat([1, 0, 0, 1, fillX - left * fullWidth, fillY - top * fullHeight]);
			this.drawings?.drawMetafile(page, picture.partName, fullWidth, fullHeight);
			page.restore();
			if (washout) paintWashoutLayer(page, x, y, width, height);
			if (transform) page.restore();
			return;
		}
		// The image fills the unit square with y up; the page space is y down.
		page.concat([fullWidth, 0, 0, -fullHeight, bitmapX, bitmapBottom]);
		const light = washout ? washedOutResource(resource) : undefined;
		page.drawImage(light ?? resource);
		page.restore();
		if (!light && washout) paintWashoutLayer(page, x, y, width, height);
		if (transform) page.restore();
	}
}
