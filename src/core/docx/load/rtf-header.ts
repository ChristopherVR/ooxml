/** Offset of the RTF 1.x signature, allowing a UTF-8 BOM and incidental whitespace. */
export function rtfStart(bytes: Uint8Array): number | undefined {
	let start = bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
	while (start < 64 && [9, 10, 13, 32].includes(bytes[start] ?? -1)) start++;
	if ([123, 92, 114, 116, 102, 49].every((byte, i) => bytes[start + i] === byte)) {
		const next = bytes[start + 6] ?? 0;
		if (next < 48 || next > 57) return start;
	}
}
