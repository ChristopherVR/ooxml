import type { VisioImage } from './model';
import type { VisioMetafileTreeConverter } from './convert-metafile';
import { metafileMarkup, VISIO_METAFILE_IMAGE_LIMITS, type TreeNode } from './metafile-markup';
import { emfFrameSize, isEmf, playedMetafile } from './metafile-played';
import { metafileDrawing } from './metafile-work';
import { VISIO_METAFILE_BYTES } from './picture-memory';

/**
 * Gradients without an SVG counterpart are painted as pixels. At the own size of an icon, perhaps 20
 * pixels, they showed as blocks, so small metafiles are replayed up to four times larger. Large
 * ones are not: hairlines are one pixel wide at any size and would get thinner.
 */
function rasterScale(bytes: Uint8Array): number {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (view.getUint32(0, true) !== 1) return 1;
	const side = (at: number) => view.getInt32(at + 8, true) - view.getInt32(at, true) + 1;
	const longest = Math.max(side(8), side(12));
	// A whole number, as the converter rounds the size it draws at to whole pixels.
	return longest > 0 ? Math.min(4, Math.max(1, Math.floor(256 / longest))) : 1;
}

/** At least the pixels of the picture: those of the frame, or of the largest one drawn. */
function framePixels(bytes: Uint8Array, scale: number, side: number): number {
	const frame = isEmf(bytes) ? emfFrameSize(bytes) : undefined;
	return frame
		? Math.min(side, frame.width * scale) * Math.min(side, frame.height * scale)
		: side * side;
}

/** True for an enhanced metafile and for a Windows metafile, which Visio also stores as `.emf`. */
export function isMetafile(bytes: Uint8Array): boolean {
	if (bytes.length < 18) return false;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const start = view.getUint32(0, true);
	if (start === 1 && bytes.length >= 88) return view.getUint32(40, true) === 0x464d4520;
	return start === 0x9ac6cdd7 || start === 0x00090001 || start === 0x00090002;
}

/** Why a metafile is not drawn. */
export type MetafileFailure =
	/** The file is too large, or one figure in it would keep the converter busy. */
	| 'size'
	| 'work'
	| 'time'
	| 'unreadable'
	/** The picture it became is too large, or holds more than a still picture. */
	| 'output'
	| 'content';

/**
 * Replay a metafile into a self-contained SVG picture. Unlike `convertVisioMetafile`, which admits
 * a few drawing records as shapes of the scene, this takes text, bitmaps and EMF+ as well. The
 * result is only ever shown as an image, where a browser runs no script and loads nothing. It
 * covers the frame of the metafile, which Visio stretches over the shape, empty margin included.
 */
export async function convertMetafileToImage(
	bytes: Uint8Array,
	converter: VisioMetafileTreeConverter,
	timeoutMs = 2000,
): Promise<{ image: VisioImage } | { failure: MetafileFailure }> {
	const limits = VISIO_METAFILE_IMAGE_LIMITS;
	if (bytes.length > VISIO_METAFILE_BYTES) return { failure: 'size' };
	if (!isMetafile(bytes)) return { failure: 'unreadable' };
	const played = playedMetafile(bytes);
	const drawing = metafileDrawing(played);
	if (!drawing) return { failure: 'work' };
	const { side } = drawing;
	const dpiScale = rasterScale(played);
	const started = Date.now();
	try {
		const tree = (await converter(played.slice().buffer, {
			viewport: 'frame',
			dpiScale,
			maxWidth: side,
			maxHeight: side,
			maxCanvasDimension: side,
			maxRecords: limits.maxRecords,
			exactRasterOps: drawing.exactRaster(framePixels(played, dpiScale, side)),
			timeoutMs,
			includeSize: true,
			idPrefix: 'visio-metafile-',
		})) as TreeNode | null;
		if (tree?.tag !== 'svg') return { failure: 'unreadable' };
		const attrs = (tree.attrs ?? {}) as Record<string, unknown>;
		const pixelWidth = Math.ceil(Number(attrs.width)),
			pixelHeight = Math.ceil(Number(attrs.height));
		if (!(pixelWidth >= 1 && pixelHeight >= 1)) return { failure: 'unreadable' };
		if (Math.max(pixelWidth, pixelHeight) > limits.maxDimension) return { failure: 'output' };
		// The shape stretches the picture, as it does any other.
		attrs.preserveAspectRatio = 'none';
		const markup = metafileMarkup(tree);
		if (typeof markup !== 'string') return markup;
		const picture = new TextEncoder().encode(markup);
		if (picture.length > limits.maxMarkup) return { failure: 'output' };
		return {
			image: {
				mimeType: 'image/svg+xml',
				sourceMimeType: 'image/x-emf',
				pixelWidth,
				pixelHeight,
				bytes: picture,
			},
		};
	} catch (error) {
		const late = (error as Error | undefined)?.name === 'TimeoutError';
		return { failure: late || Date.now() - started >= timeoutMs ? 'time' : 'unreadable' };
	}
}
