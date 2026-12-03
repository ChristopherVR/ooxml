import { partNameKey } from './part-names';

const utf8 = new TextDecoder('utf-8');

/**
 * The first entry name of a zip's central directory that repeats an earlier one, or `undefined`.
 *
 * JSZip keeps one entry per name (the last), and Office rejects a package that repeats a part
 * name, so a duplicate lets two readers of one file see different parts. With `caseSensitive`
 * unset a name also repeats when it differs only by ASCII case or by percent-encoded non-ASCII
 * characters (ECMA-376 Part 2, 6.2.3: part names are compared case-insensitively); an OpenDocument
 * package, whose names are case-sensitive, passes it set.
 *
 * Reads only the central directory, in at most `maxEntries` records, and returns `undefined` for
 * anything it cannot read, so malformed input still reaches the zip reader's own error.
 */
export function findRepeatedEntryName(
	bytes: Uint8Array,
	maxEntries: number,
	caseSensitive = false,
): string | undefined {
	if (bytes.length < 22) return undefined;
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	let end = -1;
	for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
		if (view.getUint32(i, true) === 0x06054b50) {
			end = i;
			break;
		}
	}
	if (end < 0) return undefined;
	const count = view.getUint16(end + 10, true);
	let offset = view.getUint32(end + 16, true);
	if (count > maxEntries || offset >= end) return undefined;
	const seen = new Set<string>();
	for (let i = 0; i < count; i++) {
		if (offset + 46 > bytes.length || view.getUint32(offset, true) !== 0x02014b50) return undefined;
		const nameLength = view.getUint16(offset + 28, true);
		const extraLength = view.getUint16(offset + 30, true);
		const commentLength = view.getUint16(offset + 32, true);
		const nameEnd = offset + 46 + nameLength;
		if (nameEnd > bytes.length) return undefined;
		const name = utf8.decode(bytes.subarray(offset + 46, nameEnd));
		const body = name.endsWith('/') ? name.slice(0, -1) : name;
		const key = caseSensitive ? body : partNameKey(body);
		if (seen.has(key)) return name;
		seen.add(key);
		offset = nameEnd + extraLength + commentLength;
	}
	return undefined;
}
