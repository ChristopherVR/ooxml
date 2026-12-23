/**
 * The parts of an OpenType font's `CFF ` table (Adobe Technical Note 5176) every reader of it here
 * shares: INDEX structures, DICT entries, and whether the font names its glyphs or numbers them
 * with CIDs. The outlines are not decoded. DOM-free; the bytes are untrusted, so every offset is
 * checked.
 */

/** ROS, the operator every CID-keyed font's Top DICT starts with (`12 30`, see `dictEntries`). */
export const ROS = 0xc1e;

export interface CffIndex {
	readonly count: number;
	/** Where the data after the INDEX starts. */
	readonly end: number;
	/** The bytes of object `index`; undefined when there is none or its offsets are damaged. */
	object(index: number): Uint8Array | undefined;
}

/** The INDEX at `at`; undefined when it does not fit the table. */
export function readIndex(table: Uint8Array, at: number): CffIndex | undefined {
	if (at + 2 > table.length) return undefined;
	const count = (table[at]! << 8) | table[at + 1]!;
	if (!count) return { count, end: at + 2, object: () => undefined };
	const size = table[at + 2]!;
	const data = at + 3 + (count + 1) * size - 1;
	if (!(size >= 1 && size <= 4) || data >= table.length) return undefined;
	const offset = (index: number) => {
		let value = 0;
		for (let byte = 0; byte < size; byte++)
			value = value * 256 + table[at + 3 + index * size + byte]!;
		return data + value;
	};
	const end = offset(count);
	if (offset(0) !== data + 1 || end <= data || end > table.length) return undefined;
	return {
		count,
		end,
		object: (index) => {
			if (index < 0 || index >= count) return undefined;
			const [start, stop] = [offset(index), offset(index + 1)];
			return start > data && stop >= start && stop <= end ? table.subarray(start, stop) : undefined;
		},
	};
}

export interface CffDictEntry {
	/** The operator; a two-byte one (`12 n`) is `0xc00 + n`. */
	readonly operator: number;
	/** The integer operands; a real number is NaN. */
	readonly operands: readonly number[];
	/** The operands and the operator as they are written. */
	readonly bytes: Uint8Array;
}

/** The entries of a DICT, as far as they are whole. */
export function dictEntries(dict: Uint8Array): CffDictEntry[] {
	const out: CffDictEntry[] = [];
	let operands: number[] = [];
	let start = 0;
	for (let at = 0; at < dict.length; at++) {
		const byte = dict[at]!;
		const next = (offset: number) => dict[at + offset] ?? 0;
		if (byte <= 21) {
			let operator = byte;
			if (byte === 12) {
				if (++at >= dict.length) break;
				operator = 0xc00 + dict[at]!;
			}
			out.push({ operator, operands, bytes: dict.subarray(start, at + 1) });
			operands = [];
			start = at + 1;
		} else if (byte === 28) {
			operands.push(((next(1) << 24) | (next(2) << 16)) >> 16);
			at += 2;
		} else if (byte === 29) {
			operands.push((next(1) << 24) | (next(2) << 16) | (next(3) << 8) | next(4));
			at += 4;
		} else if (byte === 30) {
			// A real number: packed digits up to a nibble of 15.
			while (++at < dict.length && (dict[at]! & 15) !== 15 && dict[at]! >> 4 !== 15);
			operands.push(NaN);
		} else if (byte >= 32 && byte <= 246) operands.push(byte - 139);
		else if (byte >= 247 && byte <= 250) operands.push((byte - 247) * 256 + next(1) + 108);
		else if (byte >= 251 && byte <= 254) operands.push(-(byte - 251) * 256 - next(1) - 108);
		if (byte >= 247 && byte <= 254) at++;
	}
	return out;
}

export type CffKeying = (table: Uint8Array) => 'name' | 'cid' | undefined;

/** The Top DICT of the table's first font, and the INDEX of strings after it. */
export function readTopDict(
	table: Uint8Array,
): { name: Uint8Array; dict: Uint8Array; end: number } | undefined {
	if (table.length < 4 || table[0] !== 1 || table[2]! < 4) return undefined;
	const names = readIndex(table, table[2]!);
	const name = names?.object(0);
	const dictionaries = name && readIndex(table, names!.end);
	const dict = dictionaries?.object(0);
	return dict && { name: name!, dict, end: dictionaries!.end };
}

/** `name` for a font whose glyphs are named, `cid` for a CID-keyed one, `undefined` if malformed. */
export function cffKeying(table: Uint8Array): 'name' | 'cid' | undefined {
	const top = readTopDict(table);
	if (!top) return undefined;
	return dictEntries(top.dict).some((entry) => entry.operator === ROS) ? 'cid' : 'name';
}
