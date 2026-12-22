/**
 * What a writer has to know of an OpenType font's `CFF ` table (Adobe Technical Note 5176) before
 * it embeds the font whole: whether the table is readable and whether it is CID-keyed. The
 * outlines are not decoded. DOM-free; the bytes are untrusted, so every offset is checked.
 */

/** ROS, the operator every CID-keyed font's Top DICT starts with. */
const ROS = 30;

/** The end of the INDEX at `at`, and where its first object lies. */
function readIndex(
	table: Uint8Array,
	at: number,
): { end: number; first?: readonly [number, number] } | undefined {
	if (at + 2 > table.length) return undefined;
	const count = (table[at]! << 8) | table[at + 1]!;
	if (!count) return { end: at + 2 };
	const size = table[at + 2]!;
	const data = at + 3 + (count + 1) * size - 1;
	if (!(size >= 1 && size <= 4) || data >= table.length) return undefined;
	const offset = (index: number) => {
		let value = 0;
		for (let byte = 0; byte < size; byte++)
			value = value * 256 + table[at + 3 + index * size + byte]!;
		return data + value;
	};
	const [start, stop, end] = [offset(0), offset(1), offset(count)];
	return start === data + 1 && stop >= start && end >= stop && end <= table.length
		? { end, first: [start, stop] }
		: undefined;
}

export type CffKeying = (table: Uint8Array) => 'name' | 'cid' | undefined;

/** `name` for a font whose glyphs are named, `cid` for a CID-keyed one, `undefined` if malformed. */
export function cffKeying(table: Uint8Array): 'name' | 'cid' | undefined {
	if (table.length < 4 || table[0] !== 1 || table[2]! < 4) return undefined;
	const names = readIndex(table, table[2]!);
	const dictionary = names?.first && readIndex(table, names.end)?.first;
	if (!dictionary) return undefined;
	for (let at = dictionary[0]; at < dictionary[1]; at++) {
		const byte = table[at]!;
		if (byte === 12) {
			if (table[++at] === ROS) return 'cid';
		} else if (byte === 28) at += 2;
		else if (byte === 29) at += 4;
		else if (byte === 30) {
			// A real number: packed digits up to a nibble of 15.
			while (++at < dictionary[1] && (table[at]! & 15) !== 15 && table[at]! >> 4 !== 15);
		} else if (byte >= 247 && byte <= 254) at++;
	}
	return 'name';
}
