/** Restore the BITMAPFILEHEADER omitted by packed Windows DIBs in Office files. */
export function dibToBmp(dib: Uint8Array): Uint8Array | undefined {
	if (dib.length < 40) return;
	const view = new DataView(dib.buffer, dib.byteOffset, dib.byteLength);
	const header = view.getUint32(0, true);
	const depth = view.getUint16(14, true);
	const compression = view.getUint32(16, true);
	const colors = view.getUint32(32, true) || (depth <= 8 ? 1 << depth : 0);
	// BITMAPINFOHEADER stores bitfield masks after the header. Later headers include them.
	const masks = header !== 40 ? 0 : compression === 3 ? 12 : compression === 6 ? 16 : 0;
	const pixels = header + masks + colors * 4;
	if (header < 40 || pixels >= dib.length) return;
	const bmp = new Uint8Array(14 + dib.length);
	const file = new DataView(bmp.buffer);
	bmp.set([0x42, 0x4d]);
	file.setUint32(2, bmp.length, true);
	file.setUint32(10, 14 + pixels, true);
	bmp.set(dib, 14);
	return bmp;
}
