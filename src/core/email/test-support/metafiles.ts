/** A generated WMF without a placeable header, as RTF stores one: a red rectangle, 100 by 50. */
export const WMF: Uint8Array = (() => {
	const record = (type: number, ...words: number[]) => [3 + words.length, 0, type, ...words];
	const records = [
		...record(0x020b, 0, 0), // SetWindowOrg
		...record(0x020c, 50, 100), // SetWindowExt, height first
		...record(0x02fc, 0, 0x00ff, 0, 0), // CreateBrushIndirect, red
		...record(0x012d, 0), // SelectObject
		...record(0x041b, 50, 100, 0, 0), // Rectangle
		...record(0),
	];
	const words = [1, 9, 0x0300, 9 + records.length, 0, 1, 7, 0, 0, ...records];
	const bytes = new Uint8Array(words.length * 2);
	words.forEach((word, index) => new DataView(bytes.buffer).setUint16(index * 2, word, true));
	return bytes;
})();
