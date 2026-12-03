const ONE = 65536;
const RGB_CHANNELS = 3;

/** Area reduction of one axis, retaining the coverage of partially sampled source pixels. */
function reduceAxis(
	source: Uint8Array,
	sourceExtent: number,
	targetExtent: number,
	lines: number,
	vertical: boolean,
): Uint8Array {
	if (sourceExtent === targetExtent) return source;
	const step = Math.floor((sourceExtent * ONE) / targetExtent);
	const output = new Uint8Array(targetExtent * lines * RGB_CHANNELS);
	const pixelStride = vertical ? lines * RGB_CHANNELS : RGB_CHANNELS;
	const sourceLineStride = vertical ? RGB_CHANNELS : sourceExtent * RGB_CHANNELS;
	const targetLineStride = vertical ? RGB_CHANNELS : targetExtent * RGB_CHANNELS;
	for (let pixel = 0; pixel < targetExtent; pixel++) {
		const start = pixel * step;
		const end = start + step;
		const first = Math.floor(start / ONE);
		const last = Math.ceil(end / ONE) - 1;
		const firstCoverage = Math.min(end, (first + 1) * ONE) - start;
		const lastCoverage = end - last * ONE;
		for (let line = 0; line < lines; line++) {
			const sourceBase = line * sourceLineStride;
			const outputBase = line * targetLineStride + pixel * pixelStride;
			for (let channel = 0; channel < RGB_CHANNELS; channel++) {
				const from = sourceBase + channel;
				let value = source[from + first * pixelStride]! * firstCoverage;
				for (let i = first + 1; i < last; i++) value += source[from + i * pixelStride]! * ONE;
				if (last > first) value += source[from + last * pixelStride]! * lastCoverage;
				output[outputBase + channel] = Math.round(value / step);
			}
		}
	}
	return output;
}

/** Downsamples interleaved RGB samples, rounding each axis to bytes before the next pass. */
export function reduceRasterArea(
	rgb: Uint8Array,
	sourceWidth: number,
	sourceHeight: number,
	width: number,
	height: number,
): Uint8Array {
	const horizontal = reduceAxis(rgb, sourceWidth, width, sourceHeight, false);
	return reduceAxis(horizontal, sourceHeight, height, width, true);
}
