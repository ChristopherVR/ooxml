// Exif IFD0 resolution (CIPA DC-008). Ignore orientation and secondary IFDs.
export function exifVerticalDpi(tiff: DataView): number | undefined {
	if (tiff.byteLength < 8) return undefined;
	const endian = tiff.getUint16(0);
	if (endian !== 0x4949 && endian !== 0x4d4d) return undefined;
	const little = endian === 0x4949;
	if (tiff.getUint16(2, little) !== 42) return undefined;

	const offset = tiff.getUint32(4, little);
	if (offset < 8 || offset > tiff.byteLength - 2) return undefined;
	const entries = tiff.getUint16(offset, little);
	const start = offset + 2;
	if (entries > Math.floor((tiff.byteLength - start) / 12)) return undefined;

	let unit = 2; // Inches are the TIFF default.
	let pixelsPerUnit: number | undefined;
	for (let i = 0; i < entries; i++) {
		const entry = start + i * 12;
		const tag = tiff.getUint16(entry, little);
		if (tag !== 283 && tag !== 296) continue;
		const type = tiff.getUint16(entry + 2, little);
		if (tiff.getUint32(entry + 4, little) !== 1) continue;
		if (tag === 296 && type === 3) unit = tiff.getUint16(entry + 8, little);
		if (tag === 283 && type === 5) {
			const rational = tiff.getUint32(entry + 8, little);
			if (rational < 8 || rational > tiff.byteLength - 8) continue;
			const numerator = tiff.getUint32(rational, little);
			const denominator = tiff.getUint32(rational + 4, little);
			if (numerator && denominator) pixelsPerUnit = numerator / denominator;
		}
	}
	if (!pixelsPerUnit) return undefined;
	return unit === 2 ? pixelsPerUnit : unit === 3 ? pixelsPerUnit * 2.54 : undefined;
}
