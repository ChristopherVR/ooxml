/** An EMF with one SRCCOPY StretchDIBits record and a solid red 32-bit bitmap. */
export function bitmapEmf(width: number, height: number): Uint8Array<ArrayBuffer> {
	const pixels = width * height * 4;
	const headerSize = 88;
	const dibOffset = 80;
	const dibSize = 40;
	const recordSize = dibOffset + dibSize + pixels;
	const bytes = new Uint8Array(headerSize + recordSize + 20);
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
		3,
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
	words(headerSize + recordSize, [14, 20, 0, 16, 20]);
	return bytes;
}
