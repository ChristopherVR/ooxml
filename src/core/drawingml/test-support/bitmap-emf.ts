/** An EMF with a solid red 32-bit bitmap and optional searchable caption. */
export function bitmapEmf(width: number, height: number, caption = ''): Uint8Array<ArrayBuffer> {
	const pixels = width * height * 4;
	const headerSize = 88;
	const dibOffset = 80;
	const dibSize = 40;
	const recordSize = dibOffset + dibSize + pixels;
	const stringOffset = 76;
	const captionSize = caption ? stringOffset + Math.ceil(caption.length / 2) * 4 : 0;
	const bytes = new Uint8Array(headerSize + recordSize + captionSize + 20);
	const view = new DataView(bytes.buffer);
	const words = (offset: number, values: readonly number[]) => {
		values.forEach((value, index) => view.setUint32(offset + index * 4, value, true));
	};
	words(0, [
		1,
		headerSize,
		0,
		0,
		width,
		height,
		0,
		0,
		Math.round((width * 2540) / 96),
		Math.round((height * 2540) / 96),
		0x464d4520,
		0x10000,
		bytes.length,
		caption ? 4 : 3,
		1,
		0,
		0,
		0,
		1920,
		1080,
		508,
		286,
	]);
	words(headerSize, [
		81,
		recordSize,
		0,
		0,
		width,
		height,
		0,
		0,
		0,
		0,
		width,
		height,
		dibOffset,
		dibSize,
		dibOffset + dibSize,
		pixels,
		0,
		0x00cc0020,
		width,
		height,
	]);
	words(headerSize + dibOffset, [dibSize, width, height, 1 | (32 << 16), 0, pixels, 0, 0, 0, 0]);
	for (let at = headerSize + dibOffset + dibSize; at < headerSize + recordSize; at += 4) {
		view.setUint32(at, 0x00ff0000, true);
	}
	const captionOffset = headerSize + recordSize;
	if (caption) {
		// EMR_EXTTEXTOUTW with GM_COMPATIBLE, a UTF-16LE string and no spacing overrides.
		words(captionOffset, [
			84,
			captionSize,
			0,
			0,
			width,
			height,
			1,
			0x3f800000,
			0x3f800000,
			12,
			20,
			caption.length,
			stringOffset,
			0,
			0,
			0,
			width,
			height,
			0,
		]);
		for (let i = 0; i < caption.length; i++) {
			view.setUint16(captionOffset + stringOffset + i * 2, caption.charCodeAt(i), true);
		}
	}
	words(captionOffset + captionSize, [14, 20, 0, 16, 20]);
	return bytes;
}
