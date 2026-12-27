const segment = (marker: number, ...body: number[]) => [
	0xff,
	marker,
	(body.length + 2) >> 8,
	(body.length + 2) & 255,
	...body,
];
/** A Huffman table with one symbol, whose code is a single 0 bit. */
const table = (id: number, symbol: number) =>
	segment(0xc4, id, 1, ...Array.from({ length: 15 }, () => 0), symbol);

/**
 * A grey progressive JPEG whose `scans` scans hold no detail: each passes over every block of the
 * picture and takes 13 bytes. `width` and `height` are multiples of 8, at most 32767 blocks.
 */
export function manyScanJpeg(width: number, height: number, scans: number): Uint8Array {
	const blocks = (width * height) / 64;
	// The end of all blocks in one code: a 0 bit, then 14 bits more than 2^14 blocks.
	const rest = Math.max(0, blocks - 16384);
	const detail = [
		...segment(0xda, 1, 1, 0, 1, 63, 0),
		(rest >> 7) & 127,
		// A stuffed byte would follow FF: the last bit is padding, 0 here.
		(rest << 1) & 255,
	];
	const head = [
		0xff,
		0xd8,
		...segment(0xdb, 0, ...Array.from({ length: 64 }, () => 1)),
		...segment(0xc2, 8, height >> 8, height & 255, width >> 8, width & 255, 1, 1, 0x11, 0),
		...table(0x00, 0),
		...table(0x10, 0xe0),
		// Every block at the same level: one 0 bit each.
		...segment(0xda, 1, 1, 0, 0, 0, 0),
	];
	const first = head.length + Math.ceil(blocks / 8);
	const bytes = new Uint8Array(first + (scans - 1) * detail.length + 2);
	bytes.set(head);
	for (let i = 0; i < scans - 1; i++) bytes.set(detail, first + i * detail.length);
	bytes.set([0xff, 0xd9], bytes.length - 2);
	return bytes;
}
