/** ODF 1.3 Part 2 §3.3 puts the uncompressed mimetype first. The
 * importer must verify the central directory and type after this sniff. */
export function odfMime(bytes: Uint8Array): string | undefined {
	if (bytes.length < 38) return;
	const header = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const length = header.getUint32(18, true);
	const start = 38 + header.getUint16(28, true);
	if (
		header.getUint32(0, true) !== 0x04034b50 ||
		header.getUint16(8, true) !== 0 ||
		header.getUint16(26, true) !== 8 ||
		length > 128 ||
		start + length > bytes.length ||
		String.fromCharCode(...bytes.subarray(30, 38)) !== 'mimetype'
	)
		return;
	return String.fromCharCode(...bytes.subarray(start, start + length));
}
