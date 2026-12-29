/**
 * The type and natural size of an EMF, WMF or TIFF picture, from its header: the pictures a slide
 * keeps as they are while it shows a drawing of them. Sizes are pixels at 96 per inch, the size
 * PowerPoint inserts and resets to: an EMF's frame, a placeable WMF's box at its units per inch,
 * and a TIFF's pixels at its resolution.
 *
 * @module drawingml/picture-natural-size
 */

export interface VectorOrTiffHeader {
	type: 'image/x-emf' | 'image/x-wmf' | 'image/tiff';
	/** Natural size in CSS pixels; absent when the file declares none (a WMF without a placeable header). */
	width?: number;
	height?: number;
	/** A TIFF's size in its own pixels. */
	pixelWidth?: number;
	pixelHeight?: number;
}

const PX_PER_INCH = 96;

function sized(width: number, height: number): { width: number; height: number } | undefined {
	const valid = (value: number) => Number.isFinite(value) && value > 0 && value <= 1_000_000;
	return valid(width) && valid(height) ? { width, height } : undefined;
}

function tiffHeader(bytes: DataView): VectorOrTiffHeader | undefined {
	const little = bytes.getUint16(0) === 0x4949;
	const u16 = (at: number) => bytes.getUint16(at, little);
	const u32 = (at: number) => bytes.getUint32(at, little);
	if (u16(2) !== 42) return undefined;
	const directory = u32(4);
	if (directory + 2 > bytes.byteLength) return undefined;
	const count = u16(directory);
	if (directory + 2 + count * 12 > bytes.byteLength) return undefined;
	const tags = new Map<number, number>();
	for (let index = 0; index < count; index++) {
		const at = directory + 2 + index * 12;
		const tag = u16(at);
		const type = u16(at + 2);
		if (tag === 282 || tag === 283) {
			const offset = u32(at + 8);
			if (type !== 5 || offset + 8 > bytes.byteLength) continue;
			const denominator = u32(offset + 4);
			if (denominator) tags.set(tag, u32(offset) / denominator);
		} else if (type === 3) tags.set(tag, u16(at + 8));
		else if (type === 4) tags.set(tag, u32(at + 8));
	}
	const pixelWidth = tags.get(256);
	const pixelHeight = tags.get(257);
	if (!pixelWidth || !pixelHeight) return undefined;
	// ResolutionUnit: 2 is inches (the default), 3 centimetres, 1 none.
	const unit = tags.get(296) ?? 2;
	const perInch = (value: number | undefined) =>
		unit === 1 || !value ? PX_PER_INCH : unit === 3 ? value * 2.54 : value;
	return {
		type: 'image/tiff',
		pixelWidth,
		pixelHeight,
		...sized(
			(pixelWidth * PX_PER_INCH) / perInch(tags.get(282)),
			(pixelHeight * PX_PER_INCH) / perInch(tags.get(283)),
		),
	};
}

/** `undefined` for a picture of another kind, or one too damaged to tell. */
export function readVectorOrTiffHeader(buffer: ArrayBuffer): VectorOrTiffHeader | undefined {
	if (buffer.byteLength < 18) return undefined;
	const bytes = new DataView(buffer);
	const start = bytes.getUint16(0);
	if (start === 0x4949 || start === 0x4d4d) return tiffHeader(bytes);
	if (
		buffer.byteLength >= 88 &&
		bytes.getUint32(0, true) === 1 &&
		bytes.getUint32(40, true) === 0x464d4520
	) {
		// rclFrame, in hundredths of a millimetre.
		const px = (from: number, to: number) =>
			((bytes.getInt32(to, true) - bytes.getInt32(from, true)) / 2540) * PX_PER_INCH;
		return { type: 'image/x-emf', ...sized(px(24, 32), px(28, 36)) };
	}
	if (bytes.getUint32(0, true) === 0x9ac6cdd7 && buffer.byteLength >= 40) {
		const inch = bytes.getUint16(14, true);
		const px = (from: number, to: number) =>
			((bytes.getInt16(to, true) - bytes.getInt16(from, true)) * PX_PER_INCH) / inch;
		return { type: 'image/x-wmf', ...(inch ? sized(px(6, 10), px(8, 12)) : undefined) };
	}
	// A WMF without a placeable header: type 1 or 2, a header of 9 words.
	const type = bytes.getUint16(0, true);
	const version = bytes.getUint16(4, true);
	if (
		(type === 1 || type === 2) &&
		bytes.getUint16(2, true) === 9 &&
		(version === 0x0100 || version === 0x0300)
	)
		return { type: 'image/x-wmf' };
	return undefined;
}
