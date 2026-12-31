/**
 * Pictures a browser's `<img>` does not draw. Chromium and Firefox show no TIFF, which Word,
 * Excel and PowerPoint files can hold, so a view that draws a document's picture parts asks for a
 * PNG of such a picture (its first image) and shows that instead. The part itself is never
 * changed: only what the page draws is converted, so the file keeps its TIFF.
 *
 * @module drawingml/browser-picture
 */

/**
 * Whether these bytes are a TIFF (or BigTIFF), by their signature. The same test as
 * `hasTiffSignature`, kept here so the views load no TIFF reader until they meet a TIFF.
 */
export function isTiffPicture(bytes: Uint8Array): boolean {
	if (bytes.byteLength < 4) return false;
	const [a, b, c, d] = bytes;
	if (a === 0x49 && b === 0x49) return (c === 0x2a || c === 0x2b) && d === 0;
	return a === 0x4d && b === 0x4d && c === 0 && (d === 0x2a || d === 0x2b);
}

/** Converted pictures by their bytes: a picture shown in several places is converted once. */
const converted = new WeakMap<Uint8Array, Promise<Uint8Array | undefined>>();

async function convert(bytes: Uint8Array): Promise<Uint8Array | undefined> {
	const [{ decodeLegacyRaster }, { encodePng }] = await Promise.all([
		import('./legacy-raster'),
		import('./raster-encode'),
	]);
	const raster = await decodeLegacyRaster(bytes);
	return raster && encodePng(raster.width, raster.height, raster.rgb, raster.alpha);
}

/**
 * The PNG a browser should draw in place of `bytes`, or `undefined` when the browser draws the
 * picture as it is. Only a TIFF is converted; its promise resolves to `undefined` when the TIFF is
 * damaged, unsupported or over the raster limits, so the view can fall back to the original
 * (Safari draws some TIFF itself). The decoders load with the first TIFF.
 */
export function browserDrawablePicture(
	bytes: Uint8Array,
): Promise<Uint8Array | undefined> | undefined {
	if (!isTiffPicture(bytes)) return undefined;
	let pending = converted.get(bytes);
	if (!pending) {
		pending = convert(bytes).catch(() => undefined);
		converted.set(bytes, pending);
	}
	return pending;
}
