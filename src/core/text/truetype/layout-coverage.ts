/** OpenType Coverage index of a glyph in a format 1 or format 2 table. */
export function coverageIndex(view: DataView, at: number, glyph: number): number {
	if (at < 0 || at + 4 > view.byteLength) return -1;
	const format = view.getUint16(at);
	const count = view.getUint16(at + 2);
	if (format !== 1 && format !== 2) return -1;
	const recordSize = format === 1 ? 2 : 6;
	if (at + 4 + count * recordSize > view.byteLength) return -1;
	let start = 0;
	let end = count - 1;
	while (start <= end) {
		const middle = (start + end) >>> 1;
		const entry = at + 4 + middle * recordSize;
		const first = view.getUint16(entry);
		const last = format === 1 ? first : view.getUint16(entry + 2);
		if (glyph < first) end = middle - 1;
		else if (glyph > last) start = middle + 1;
		else return format === 1 ? middle : view.getUint16(entry + 4) + glyph - first;
	}
	return -1;
}
