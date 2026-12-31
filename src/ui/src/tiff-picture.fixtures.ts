/** A 2 by 1 uncompressed RGB TIFF, a red pixel then a green one: a picture browsers do not draw. */
export function tiffTestPicture(): Uint8Array<ArrayBuffer> {
	const pixels = [255, 0, 0, 0, 255, 0];
	const tags = [
		[256, 3, 1, 2],
		[257, 3, 1, 1],
		[258, 3, 3, 122],
		[259, 3, 1, 1],
		[262, 3, 1, 2],
		[273, 4, 1, 128],
		[277, 3, 1, 3],
		[278, 3, 1, 1],
		[279, 4, 1, pixels.length],
	];
	const bytes = new Uint8Array(128 + pixels.length);
	const view = new DataView(bytes.buffer);
	view.setUint16(0, 0x4949);
	view.setUint16(2, 42, true);
	view.setUint32(4, 8, true);
	view.setUint16(8, tags.length, true);
	for (const [index, [tag, type, count, value]] of tags.entries()) {
		const at = 10 + index * 12;
		view.setUint16(at, tag!, true);
		view.setUint16(at + 2, type!, true);
		view.setUint32(at + 4, count!, true);
		if (type === 3 && count === 1) view.setUint16(at + 8, value!, true);
		else view.setUint32(at + 8, value!, true);
	}
	for (const index of [0, 1, 2]) view.setUint16(122 + index * 2, 8, true);
	bytes.set(pixels, 128);
	return bytes;
}

/** The PNG signature, which a converted picture's bytes start with. */
export const PNG_SIGNATURE = [137, 80, 78, 71, 13, 10, 26, 10];
