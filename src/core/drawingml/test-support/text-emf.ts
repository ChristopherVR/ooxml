/** An EMF of 400 by 100 pixels with `text` in Arial at 40 pixels from (10, 20), its letters `advances` apart. */
export function textEmf(text: string, advances: readonly number[]): Uint8Array {
	const letters = Math.ceil(text.length / 2) * 4;
	const [header, font, select, end] = [88, 332, 12, 20];
	const run = 76 + letters + advances.length * 4;
	const view = new DataView(new ArrayBuffer(header + font + select + run + end));
	let at = 0;
	const record = (size: number, type: number, ...fields: number[]) => {
		for (const [index, value] of [type, size, ...fields].entries())
			view.setInt32(at + index * 4, value, true);
		at += size;
		return at - size;
	};
	const write = (from: number, value: string) => {
		for (let index = 0; index < value.length; index++)
			view.setUint16(from + index * 2, value.charCodeAt(index), true);
	};
	// The bounds, the frame in 0.01 mm, " EMF", and a device of 1920 by 1080 pixels, 508 by 286 mm.
	// prettier-ignore
	record(header, 1, 0, 0, 399, 99, 0, 0, 10583, 2646, 0x464d4520, 0x10000, view.byteLength, 5, 2, 0, 0, 0, 1920, 1080, 508, 286);
	// EMR_EXTCREATEFONTINDIRECTW, its face name after 28 bytes of LOGFONT, and EMR_SELECTOBJECT.
	write(record(font, 82, 1, -40, 0, 0, 0, 400) + 40, 'Arial');
	record(select, 37, 1);
	// EMR_EXTTEXTOUTW: the letters, then the advance of each.
	// prettier-ignore
	const start = record(run, 84, 0, 0, 399, 99, 1, 0, 0, 10, 20, text.length, 76, 0, 0, 0, 0, 0, 76 + letters);
	write(start + 76, text);
	for (const [index, advance] of advances.entries())
		view.setInt32(start + 76 + letters + index * 4, advance, true);
	record(end, 14, 0, 16, 20);
	return new Uint8Array(view.buffer);
}
