/**
 * Minimal reader for OpenType/TrueType names and horizontal line metrics.
 * Supports TrueType (`0x00010000`, `true`, `typ1`), OpenType CFF (`OTTO`), and TrueType
 * Collections (`ttcf`). DOM-free and dependency-free.
 */

export interface SfntNames {
	/** The horizontal line height from `hhea`, in em. */
	lineHeightEm?: number;
	/** Font Family name (nameID 1, Windows GDI family, e.g. "Calibri Light", "Gill Sans MT"). */
	family?: string;
	/** Font Subfamily name (nameID 2, e.g. "Regular", "Bold", "Italic", "Bold Italic"). */
	subfamily?: string;
}

const TAG_TTCF = 0x74746366; // 'ttcf'
const TAG_OTTO = 0x4f54544f; // 'OTTO'
const TAG_TRUE = 0x74727565; // 'true'
const TAG_TYP1 = 0x74797031; // 'typ1'
const TAG_HEAD = 0x68656164; // 'head'
const TAG_HHEA = 0x68686561; // 'hhea'
const TAG_NAME = 0x6e616d65; // 'name'

function decodeUtf16Be(view: DataView, offset: number, length: number): string {
	let out = '';
	for (let i = 0; i + 1 < length; i += 2) {
		const code = view.getUint16(offset + i);
		if (code !== 0) out += String.fromCharCode(code);
	}
	return out;
}

function decodeMacRoman(view: DataView, offset: number, length: number): string {
	let out = '';
	for (let i = 0; i < length; i++) {
		const byte = view.getUint8(offset + i);
		if (byte !== 0) out += String.fromCharCode(byte);
	}
	return out;
}

function platformRank(platformId: number, encodingId: number, languageId: number): number {
	if (platformId === 3 && (encodingId === 1 || encodingId === 10 || encodingId === 0)) {
		if (languageId === 0x0409) return 60;
		if ((languageId & 0xff) === 0x09) return 50;
		return 30;
	}
	if (platformId === 0) return 40;
	if (platformId === 1 && encodingId === 0) return languageId === 0 ? 25 : 15;
	return 0;
}

/** Reads the family (nameID 1) and subfamily (nameID 2) from an sfnt font's `name` table. */
export function readSfntNames(data: Uint8Array): SfntNames | undefined {
	if (data.length < 12) return undefined;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const magic = view.getUint32(0);
	let base = 0;
	if (magic === TAG_TTCF) {
		if (data.length < 16) return undefined;
		base = view.getUint32(12);
		if (base + 12 > data.length) return undefined;
	}
	const version = view.getUint32(base);
	if (
		version !== 0x00010000 &&
		version !== TAG_OTTO &&
		version !== TAG_TRUE &&
		version !== TAG_TYP1
	)
		return undefined;

	const numTables = view.getUint16(base + 4);
	let nameOffset = -1;
	let nameLength = 0;
	let unitsPerEm = 0;
	let lineHeight = 0;
	for (let i = 0; i < numTables; i++) {
		const entry = base + 12 + i * 16;
		if (entry + 16 > data.length) return undefined;
		const tag = view.getUint32(entry);
		const offset = view.getUint32(entry + 8);
		const length = view.getUint32(entry + 12);
		if (offset + length > data.length) continue;
		if (tag === TAG_NAME && length >= 6) {
			nameOffset = offset;
			nameLength = length;
		} else if (tag === TAG_HEAD && length >= 20) {
			unitsPerEm = view.getUint16(offset + 18);
		} else if (tag === TAG_HHEA && length >= 10) {
			lineHeight =
				view.getInt16(offset + 4) -
				view.getInt16(offset + 6) +
				Math.max(0, view.getInt16(offset + 8));
		}
	}
	const em = unitsPerEm ? lineHeight / unitsPerEm : 0;
	const metrics = em >= 0.5 && em <= 4 ? { lineHeightEm: em } : undefined;
	if (nameOffset < 0) return metrics;
	const count = view.getUint16(nameOffset + 2);
	const storageOffset = view.getUint16(nameOffset + 4);
	const storageBase = nameOffset + storageOffset;
	if (storageBase > nameOffset + nameLength) return undefined;

	const best = new Map<number, { rank: number; value: string }>();
	for (let i = 0; i < count; i++) {
		const rec = nameOffset + 6 + i * 12;
		if (rec + 12 > nameOffset + nameLength) break;
		const platformId = view.getUint16(rec);
		const encodingId = view.getUint16(rec + 2);
		const languageId = view.getUint16(rec + 4);
		const nameId = view.getUint16(rec + 6);
		if (nameId !== 1 && nameId !== 2 && nameId !== 16) continue;
		const length = view.getUint16(rec + 8);
		const offset = view.getUint16(rec + 10);
		if (length === 0 || storageBase + offset + length > data.length) continue;

		const rank = platformRank(platformId, encodingId, languageId);
		if (rank === 0) continue;
		const current = best.get(nameId);
		if (current && current.rank >= rank) continue;

		const raw =
			platformId === 1
				? decodeMacRoman(view, storageBase + offset, length)
				: decodeUtf16Be(view, storageBase + offset, length);
		const value = raw.trim();
		if (value) best.set(nameId, { rank, value });
	}

	const family = best.get(1)?.value ?? best.get(16)?.value;
	const subfamily = best.get(2)?.value;
	if (!family && !subfamily) return metrics;
	return {
		...metrics,
		...(family ? { family } : {}),
		...(subfamily ? { subfamily } : {}),
	};
}
