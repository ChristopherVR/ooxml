/** Writes the structures of a `CFF ` table (Adobe Technical Note 5176): DICT entries and INDEXes. */

const integer = (value: number) => [
	29,
	(value >> 24) & 255,
	(value >> 16) & 255,
	(value >> 8) & 255,
	value & 255,
];
const operator = (code: number) => (code > 255 ? [12, code & 255] : [code]);
/** A DICT entry; its operands are always five-byte numbers, so its size does not depend on them. */
export const entry = (code: number, ...operands: number[]) => [
	...operands.flatMap(integer),
	...operator(code),
];

export function join(parts: readonly ArrayLike<number>[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) {
		out.set(part, at);
		at += part.length;
	}
	return out;
}

/** An INDEX of `objects`. */
export function writeIndex(objects: readonly ArrayLike<number>[]): Uint8Array {
	if (!objects.length) return new Uint8Array(2);
	const offsets = new Uint8Array(3 + (objects.length + 1) * 4);
	const view = new DataView(offsets.buffer);
	view.setUint16(0, objects.length);
	offsets[2] = 4;
	let at = 1;
	objects.forEach((object, index) => {
		view.setUint32(3 + index * 4, at);
		at += object.length;
	});
	view.setUint32(3 + objects.length * 4, at);
	return join([offsets, ...objects]);
}
