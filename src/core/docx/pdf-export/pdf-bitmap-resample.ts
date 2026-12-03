import { TWIPS_PER_INCH } from '../../units/index';
import type { PdfImageResource } from '../../pdf/write/pdf-vector';

/** Word fits the bitmap proportionally inside its inner whole-twip box. */
export function wordBitmapTwipScale(widthPx: number, heightPx: number): number {
	const width = (widthPx * TWIPS_PER_INCH) / 96;
	const height = (heightPx * TWIPS_PER_INCH) / 96;
	return Math.min(Math.floor(width + 1e-9) / width, Math.floor(height + 1e-9) / height);
}

export function wordBitmapPixels(pixels: number, extentPx: number): number {
	if (!(extentPx > 0) || pixels < (extentPx * 275) / 96 - 1e-9) return pixels;
	return Math.max(1, Math.ceil((extentPx * 200) / 96 - 1e-9) - 1);
}

const FRACTION = 65536;

/** Area-average one axis with 16.16 boundaries, then transpose for the next pass. */
function resampleAxis(
	samples: Uint8Array,
	width: number,
	height: number,
	channels: number,
	outputWidth: number,
): Uint8Array {
	const result = new Uint8Array(outputWidth * height * channels);
	const step = Math.floor((width * FRACTION) / outputWidth);
	for (let outX = 0; outX < outputWidth; outX++) {
		const start = outX * step;
		const end = start + step;
		const first = Math.floor(start / FRACTION);
		const last = Math.ceil(end / FRACTION) - 1;
		for (let y = 0; y < height; y++) {
			const output = (outX * height + y) * channels;
			for (let c = 0; c < channels; c++) {
				let sum = 0;
				for (let x = first; x <= last; x++) {
					const weight = Math.min(end, (x + 1) * FRACTION) - Math.max(start, x * FRACTION);
					sum += weight * samples[(y * width + x) * channels + c]!;
				}
				result[output + c] = Math.round(sum / step);
			}
		}
	}
	return result;
}

export function resampleWordBitmap(
	source: PdfImageResource,
	width: number,
	height: number,
): PdfImageResource | undefined {
	const count = source.width * source.height;
	const alpha = source.alpha?.data;
	if (source.filter || source.data.length !== count * 3 || (alpha && alpha.length !== count))
		return undefined;
	const resize = (samples: Uint8Array, channels: number) =>
		resampleAxis(
			resampleAxis(samples, source.width, source.height, channels, width),
			source.height,
			width,
			channels,
			height,
		);
	let rgb = source.data;
	if (alpha) {
		rgb = new Uint8Array(rgb.length);
		for (let i = 0; i < rgb.length; i++)
			rgb[i] = Math.round((source.data[i]! * alpha[Math.floor(i / 3)]!) / 255);
	}
	return {
		width,
		height,
		data: resize(rgb, 3),
		...(alpha && { alpha: { data: resize(alpha, 1), matte: [0, 0, 0] } }),
	};
}
