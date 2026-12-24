// How many pixels to the inch a raster picture asks for: the `pHYs` chunk of a PNG and the JFIF
// header of a JPEG. OpenDocument crops a picture by lengths, which only mean something with it.

export interface PixelDensity {
	x: number;
	y: number;
}

/** What applications take for a picture that does not say. */
export const DEFAULT_PIXEL_DENSITY: PixelDensity = { x: 96, y: 96 };

const CM_PER_INCH = 2.54;
/** Chunks or segments looked at before the pixels. */
const MAX_PARTS = 256;

const usable = (x: number, y: number): PixelDensity | undefined =>
	x >= 1 && y >= 1 && x <= 100_000 && y <= 100_000 ? { x, y } : undefined;

function png(view: DataView): PixelDensity | undefined {
	for (let at = 8, part = 0; at + 12 <= view.byteLength && part < MAX_PARTS; part++) {
		const length = view.getUint32(at);
		const type = view.getUint32(at + 4);
		// IDAT: `pHYs` comes before the pixels.
		if (type === 0x49444154) return undefined;
		if (type === 0x70485973) {
			if (length !== 9 || at + 17 > view.byteLength || view.getUint8(at + 16) !== 1)
				return undefined;
			const perInch = CM_PER_INCH / 100;
			return usable(view.getUint32(at + 8) * perInch, view.getUint32(at + 12) * perInch);
		}
		at += length + 12;
	}
	return undefined;
}

function jpeg(view: DataView): PixelDensity | undefined {
	for (let at = 2, part = 0; at + 4 <= view.byteLength && part < MAX_PARTS; part++) {
		const marker = view.getUint16(at);
		// Anything but a segment, or the start of the pixels.
		if (marker < 0xffc0 || marker === 0xffda) return undefined;
		// APP0 with "JFIF".
		if (
			marker === 0xffe0 &&
			at + 16 <= view.byteLength &&
			view.getUint32(at + 4) === 0x4a464946 &&
			view.getUint8(at + 8) === 0
		) {
			const unit = view.getUint8(at + 11);
			const scale = unit === 1 ? 1 : unit === 2 ? CM_PER_INCH : 0;
			return usable(view.getUint16(at + 12) * scale, view.getUint16(at + 14) * scale);
		}
		at += view.getUint16(at + 2) + 2;
	}
	return undefined;
}

/** The density `bytes` states, or undefined when it states none (or only an aspect ratio). */
export function rasterPixelDensity(bytes: Uint8Array): PixelDensity | undefined {
	if (bytes.length < 16) return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	if (view.getUint32(0) === 0x89504e47) return png(view);
	return view.getUint16(0) === 0xffd8 ? jpeg(view) : undefined;
}
