/**
 * CID-keyed CFF fonts, as East Asian OpenType fonts are: the CID each glyph has in the font's
 * charset, the character collection (ROS) those CIDs belong to, and a font program of only the
 * glyphs a document uses. A PDF addresses such a font by CID, never by glyph index (ISO 32000-1
 * section 9.7.4.2), so a subset keeps every glyph's CID. DOM-free; the bytes are untrusted.
 */
import { dictEntries, readIndex, readTopDict, ROS, type CffDictEntry, type CffIndex } from './cff';
import { inlineSubroutines } from './cff-charstring';
import { entry, join, writeIndex } from './cff-write';

const UNIQUE_ID = 13;
const XUID = 14;
const CHARSET = 15;
const ENCODING = 16;
const CHAR_STRINGS = 17;
const PRIVATE = 18;
const SUBRS = 19;
const CHARSTRING_TYPE = 0xc06;
const FD_ARRAY = 0xc24;
const FD_SELECT = 0xc25;
/** Strings with a lower number are the standard ones, which no character collection uses. */
const STANDARD_STRINGS = 391;

/** The character collection of a CID-keyed font (PDF's `CIDSystemInfo`). */
export interface CidSystemInfo {
	readonly registry: string;
	readonly ordering: string;
	readonly supplement: number;
}

export interface CidKeyedCff {
	/** The whole `CFF ` table. */
	readonly table: Uint8Array;
	readonly systemInfo: CidSystemInfo;
	/** The CID of each glyph; glyph 0 is CID 0. */
	readonly cids: Uint16Array;
	/**
	 * A CFF table holding glyph 0 and `glyphs` under their own CIDs, without subroutines; undefined
	 * when a glyph's program cannot be followed (the font can still be embedded whole).
	 */
	subset(glyphs: Iterable<number>): Uint8Array | undefined;
}

const u16 = (table: Uint8Array, at: number) => ((table[at] ?? 0) << 8) | (table[at + 1] ?? 0);

/** The charset at `at` as a CID for each of `count` glyphs; undefined when damaged. */
function readCharset(table: Uint8Array, at: number, count: number): Uint16Array | undefined {
	const cids = new Uint16Array(count);
	if (at <= 2) {
		// A predefined charset lists names, which a CID-keyed font has none of: glyph indexes are CIDs.
		for (let glyph = 0; glyph < count; glyph++) cids[glyph] = glyph;
		return cids;
	}
	const seen = new Uint8Array(65_536);
	seen[0] = 1;
	const format = table[at++];
	if (format === undefined || format > 2) return undefined;
	const size = [2, 3, 4][format]!;
	for (let glyph = 1; glyph < count; at += size) {
		if (at + size > table.length) return undefined;
		let cid = u16(table, at);
		let left = format === 0 ? 0 : format === 1 ? table[at + 2]! : u16(table, at + 2);
		for (; left >= 0 && glyph < count; left--, cid++) {
			// One CID for two glyphs would leave a PDF's code ambiguous.
			if (cid > 0xffff || seen[cid]) return undefined;
			seen[cid] = 1;
			cids[glyph++] = cid;
		}
	}
	return cids;
}

/** The font DICT each glyph uses (FDSelect); undefined when damaged. */
function readSelect(table: Uint8Array, at: number, count: number): Uint8Array | undefined {
	if (table[at] === 0)
		return at + 1 + count <= table.length ? table.subarray(at + 1, at + 1 + count) : undefined;
	if (table[at] !== 3) return undefined;
	const ranges = u16(table, at + 1);
	if (at + 5 + ranges * 3 > table.length || !ranges || u16(table, at + 3)) return undefined;
	const select = new Uint8Array(count);
	for (let range = 0; range < ranges; range++) {
		const entry = at + 3 + range * 3;
		const [first, next] = [u16(table, entry), u16(table, entry + 3)];
		if (next <= first) return undefined;
		select.fill(table[entry + 2]!, first, next);
	}
	return select;
}

const kept = (entries: readonly CffDictEntry[], dropped: readonly number[]) =>
	join(entries.filter((item) => !dropped.includes(item.operator)).map((item) => item.bytes));

/** Reads a CID-keyed `CFF ` table of `glyphCount` glyphs; undefined for any other or damaged one. */
export function readCidKeyedCff(table: Uint8Array, glyphCount: number): CidKeyedCff | undefined {
	const top = readTopDict(table);
	const strings = top && readIndex(table, top.end);
	const global = strings && readIndex(table, strings.end);
	if (!global) return undefined;
	const entries = dictEntries(top.dict);
	const operands = (code: number) => entries.find((item) => item.operator === code)?.operands;
	const offset = (code: number) => operands(code)?.at(-1) ?? 0;
	const ros = operands(ROS);
	const index = (code: number) => (offset(code) > 0 ? readIndex(table, offset(code)) : undefined);
	const programs = index(CHAR_STRINGS);
	const fonts = index(FD_ARRAY);
	if (ros?.length !== 3 || !programs || programs.count < glyphCount || !fonts) return undefined;
	const cids = readCharset(table, offset(CHARSET), glyphCount);
	const select =
		offset(FD_SELECT) > 0 ? readSelect(table, offset(FD_SELECT), glyphCount) : undefined;
	if (!cids || !select) return undefined;
	const text = (id: number) =>
		String.fromCharCode(...(strings.object(id - STANDARD_STRINGS)?.subarray(0, 127) ?? []));
	const [registry, ordering] = [text(ros[0]!), text(ros[1]!)];
	// Printable names without the PDF string delimiters; anything else is no known collection.
	const named = [registry, ordering].every((name) => /^[\w.+-]+$/.test(name));
	return {
		table,
		systemInfo: named
			? { registry, ordering, supplement: Math.max(0, ros[2]! || 0) }
			: { registry: 'Adobe', ordering: 'Identity', supplement: 0 },
		cids,
		subset: (glyphs) => writeSubset(glyphs),
	};

	function writeSubset(glyphs: Iterable<number>): Uint8Array | undefined {
		// Type 1 charstrings (CharstringType 1) are another language.
		if ((operands(CHARSTRING_TYPE)?.[0] ?? 2) !== 2) return undefined;
		const wanted = [...new Set([0, ...glyphs])]
			.filter((glyph) => glyph >= 0 && glyph < glyphCount)
			.sort((a, b) => cids![a]! - cids![b]!);
		const dicts = new Map<number, { index: number; font: Uint8Array; hints: Uint8Array }>();
		const locals = new Map<number, CffIndex | undefined>();
		const outlines: Uint8Array[] = [];
		for (const glyph of wanted) {
			const from = select![glyph]!;
			if (!dicts.has(from)) {
				const font = fonts!.object(from);
				if (!font) return undefined;
				const parsed = dictEntries(font);
				const [size, at] = parsed.find((item) => item.operator === PRIVATE)?.operands ?? [];
				if (size === undefined || at === undefined || !(size >= 0 && at >= 0)) return undefined;
				if (at + size > table.length) return undefined;
				const hints = dictEntries(table.subarray(at, at + size));
				const subrs = hints.find((item) => item.operator === SUBRS)?.operands.at(-1);
				locals.set(from, subrs ? readIndex(table, at + subrs) : undefined);
				dicts.set(from, {
					index: dicts.size,
					font: kept(parsed, [PRIVATE, UNIQUE_ID, XUID]),
					hints: kept(hints, [SUBRS]),
				});
			}
			const program = programs!.object(glyph);
			const outline = program && inlineSubroutines(program, locals.get(from), global);
			if (!outline) return undefined;
			outlines.push(outline);
		}
		const charset = join([[0], ...wanted.slice(1).map((g) => [cids![g]! >> 8, cids![g]! & 255])]);
		const selection = join([[0], wanted.map((glyph) => dicts.get(select![glyph]!)!.index)]);
		const programIndex = writeIndex(outlines);
		const topEntries = kept(entries, [
			UNIQUE_ID,
			XUID,
			CHARSET,
			ENCODING,
			CHAR_STRINGS,
			FD_ARRAY,
			FD_SELECT,
		]);
		// Every offset is a five-byte number, so the parts have their size before they have a place.
		const topDict = (offsets: readonly [number, number, number, number]) =>
			writeIndex([
				join([
					topEntries,
					entry(CHARSET, offsets[0]),
					entry(FD_SELECT, offsets[1]),
					entry(CHAR_STRINGS, offsets[2]),
					entry(FD_ARRAY, offsets[3]),
				]),
			]);
		const fontIndex = (at: number) => {
			let place = at;
			return writeIndex(
				[...dicts.values()].map(({ font, hints }) => {
					const dict = join([font, entry(PRIVATE, hints.length, place)]);
					place += hints.length;
					return dict;
				}),
			);
		};
		const name = writeIndex([top!.name]);
		const start = join([[1, 0, 4, 4], name]);
		const stringIndex = table.subarray(top!.end, strings!.end);
		const noSubroutines = writeIndex([]);
		const charsetAt =
			start.length + topDict([0, 0, 0, 0]).length + stringIndex.length + noSubroutines.length;
		const selectAt = charsetAt + charset.length;
		const programsAt = selectAt + selection.length;
		const fontsAt = programsAt + programIndex.length;
		return join([
			start,
			topDict([charsetAt, selectAt, programsAt, fontsAt]),
			stringIndex,
			noSubroutines,
			charset,
			selection,
			programIndex,
			fontIndex(fontsAt + fontIndex(0).length),
			...[...dicts.values()].map(({ hints }) => hints),
		]);
	}
}
