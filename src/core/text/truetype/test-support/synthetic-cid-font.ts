/**
 * Test fixture: a small CID-keyed OpenType font whose glyph indexes and CIDs differ, as in an East
 * Asian font. Glyph 1 (`A`, CID 20) is a square drawn by a local subroutine of the first font DICT,
 * glyph 2 (`B`, CID 40) a triangle drawn through a global subroutine of the second, with a hint
 * mask, and glyph 3 is the blank space (CID 41).
 */
import { join, writeIndex } from '../cff-write';
import { parseTrueType } from '../parse';
import { writeSfnt } from '../sfnt-write';
import { syntheticTrueType } from './synthetic-truetype';

/** A charstring number from -1131 to 1131. */
const n = (value: number) =>
	value >= -107 && value <= 107
		? [value + 139]
		: value > 0
			? [247 + ((value - 108) >> 8), (value - 108) & 255]
			: [251 + ((-value - 108) >> 8), (-value - 108) & 255];
const long = (value: number) => [
	29,
	value >> 24,
	(value >> 16) & 255,
	(value >> 8) & 255,
	value & 255,
];
const [RMOVETO, RLINETO, HLINETO, HSTEMHM, HINTMASK, ENDCHAR, RETURN] = [21, 5, 6, 18, 19, 14, 11];
const [CALLSUBR, CALLGSUBR] = [10, 29];
const text = (value: string) => Array.from(value, (char) => char.charCodeAt(0));

/** The square `A` and the triangle `B` with their subroutines written out. */
export const SQUARE = [
	...n(100),
	...n(0),
	RMOVETO,
	...n(500),
	...n(500),
	...n(-500),
	HLINETO,
	ENDCHAR,
];
export const TRIANGLE = [
	...[...n(0), ...n(50), HSTEMHM, ...n(10), ...n(60), HINTMASK, 0xc0],
	...[...n(100), ...n(0), RMOVETO, ...n(500), ...n(0), ...n(-250), ...n(600), RLINETO, ENDCHAR],
];

export interface CidFontOptions {
	/** The charset's bytes; format 0 with CIDs 20, 40 and 41 otherwise. */
	charset?: readonly number[];
	/** The programs of the glyphs after `.notdef`. */
	programs?: readonly (readonly number[])[];
	ordering?: string;
	/** Adds an `OS/2` table with this `fsType`. */
	fsType?: number;
}

/** The `CFF ` table; blank glyphs fill it up to `glyphs`. */
export function cidKeyedTable(glyphs: number, options: CidFontOptions = {}): Uint8Array {
	const programs = [
		[ENDCHAR],
		...(options.programs ?? [
			[...n(100), ...n(0), RMOVETO, ...n(-107), CALLSUBR],
			[...TRIANGLE.slice(0, 7), ...n(-106), CALLGSUBR, ENDCHAR],
		]),
	];
	while (programs.length < glyphs) programs.push([ENDCHAR]);
	const charset = options.charset ?? [
		0,
		...programs.slice(1).flatMap((_, index) => [0, index ? 39 + index : 20]),
	];
	const select = [3, 0, 2, 0, 0, 0, 0, 2, 1, programs.length >> 8, programs.length & 255];
	const header = join([[1, 0, 4, 4], writeIndex([text('Synth')])]);
	const strings = writeIndex([text('Adobe'), text(options.ordering ?? 'Japan1')]);
	const global = writeIndex([[RETURN], [...TRIANGLE.slice(7, -1), RETURN]]);
	const charStrings = writeIndex(programs);
	// The private DICTs: a default width of 0 and, in the first, its subroutines right after it.
	const hints = [...n(0), 20];
	const first = [...hints, ...n(4), 19];
	const local = writeIndex([SQUARE.slice(3)]);
	const top = (at: readonly number[]) =>
		writeIndex([
			[
				...[248, 27, 248, 28, 139 + 6, 12, 30],
				...[...long(at[0]!), 15, ...long(at[1]!), 12, 37],
				...[...long(at[2]!), 17, ...long(at[3]!), 12, 36],
			],
		]);
	const fonts = (at: number) =>
		writeIndex([
			[...long(first.length), ...long(at), 18],
			[...long(hints.length), ...long(at + first.length + local.length), 18],
		]);
	const base = header.length + top([0, 0, 0, 0]).length + strings.length + global.length;
	const selectAt = base + charset.length;
	const programsAt = selectAt + select.length;
	const fontsAt = programsAt + charStrings.length;
	return join([
		header,
		top([base, selectAt, programsAt, fontsAt]),
		strings,
		global,
		charset,
		select,
		charStrings,
		fonts(fontsAt + fonts(0).length),
		first,
		local,
		hints,
	]);
}

/** The OpenType font around that table; `A` is glyph 1 and `B` glyph 2 in its character map. */
export function syntheticCidFont(options: CidFontOptions = {}): Uint8Array {
	const font = parseTrueType(syntheticTrueType())!;
	const tables = [...font.tables]
		.filter(([name]) => name !== 'glyf' && name !== 'loca')
		.map(([name, { offset, length }]) => [name, font.data.slice(offset, offset + length)] as const);
	const os2 = new Uint8Array(12);
	new DataView(os2.buffer).setUint16(8, options.fsType ?? 0);
	const bytes = writeSfnt([
		['CFF ', cidKeyedTable(font.glyphCount, options)],
		...(options.fsType === undefined ? [] : [['OS/2', os2] as const]),
		...tables,
	]);
	bytes.set(text('OTTO'));
	return bytes;
}
