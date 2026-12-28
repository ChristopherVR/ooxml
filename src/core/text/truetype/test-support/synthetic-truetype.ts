/**
 * Test fixture: a minimal TrueType font (glyphs for space, `A` and `B`), so PDF tests can check
 * font embedding without a system font. Built the same way as the core TrueType tests' font.
 */
import { parseTrueType } from '../parse';
import { writeSfnt } from '../sfnt-write';

const be16 = (v: number) => [(v >> 8) & 255, v & 255];
const be32 = (v: number) => [(v >>> 24) & 255, (v >> 16) & 255, (v >> 8) & 255, v & 255];

/**
 * `extra` maps more characters (code point, glyph 1 to 3; in the BMP) to the glyphs. `encoding` is
 * the Windows cmap encoding: 1 (Unicode BMP), or 0 for a symbol font's cmap. A non-zero
 * `italicAngle` (whole degrees, negative leans right) adds a `post` table that says so. `more` are
 * further tables.
 */
export function syntheticTrueType(
	extra: readonly (readonly [number, number])[] = [],
	encoding: 0 | 1 = 1,
	italicAngle = 0,
	more: readonly { name: string; bytes: readonly number[] }[] = [],
): Uint8Array {
	const simple = [...be16(1), ...be16(0), ...be16(0), ...be16(100), ...be16(100), 0, 0, 0, 0, 0, 0];
	const pad = (b: number[]) => (b.length % 4 ? [...b, ...Array(4 - (b.length % 4)).fill(0)] : b);
	const glyphs = [[], pad(simple), pad(simple), []] as number[][];
	let at = 0;
	const loca = [0, ...glyphs.map((g) => (at += g.length))].flatMap(be32);
	const head = [
		...be32(0x00010000),
		...be32(0),
		...be32(0),
		...be32(0x5f0f3cf5),
		...be16(0),
		...be16(1000),
		...Array(16).fill(0),
		...be16(0),
		...be16(0),
		...be16(100),
		...be16(100),
		...be16(0),
		...be16(8),
		...be16(2),
		...be16(1),
		...be16(0),
	];
	const hhea = [...be32(0x00010000), ...be16(800), ...be16(-200), ...Array(26).fill(0), ...be16(4)];
	const maxp = [...be32(0x00010000), ...be16(4), ...Array(26).fill(0)];
	const hmtx = [500, 600, 700, 300].flatMap((w) => [...be16(w), ...be16(10)]);
	const segments: (readonly [number, number, number])[] = [
		[0x20, 0x20, 3 - 0x20],
		[0x41, 0x42, 1 - 0x41],
		...extra.map(([code, glyph]) => [code, code, glyph - code] as const),
		[0xffff, 0xffff, 1],
	];
	segments.sort((a, b) => a[0] - b[0]);
	const sub = [
		...be16(4),
		...be16(16 + segments.length * 8),
		...be16(0),
		...be16(segments.length * 2),
		...be16(0),
		...be16(0),
		...be16(0),
		...segments.flatMap((s) => be16(s[1])),
		...be16(0),
		...segments.flatMap((s) => be16(s[0])),
		...segments.flatMap((s) => be16(s[2] & 0xffff)),
		...segments.flatMap(() => be16(0)),
	];
	const cmap = [...be16(0), ...be16(1), ...be16(3), ...be16(encoding), ...be32(12), ...sub];
	const tables = [
		{ name: 'cmap', bytes: cmap },
		{ name: 'glyf', bytes: glyphs.flat() },
		{ name: 'head', bytes: head },
		{ name: 'hhea', bytes: hhea },
		{ name: 'hmtx', bytes: hmtx },
		{ name: 'loca', bytes: loca },
		{ name: 'maxp', bytes: maxp },
		...(italicAngle
			? [
					{
						name: 'post',
						bytes: [
							...be32(0x00030000),
							...be16(italicAngle & 0xffff),
							...be16(0),
							...Array(24).fill(0),
						],
					},
				]
			: []),
		...more.map(({ name, bytes }) => ({ name, bytes: [...bytes] })),
	];
	const header = [...be32(0x00010000), ...be16(tables.length), ...Array(6).fill(0)];
	let offset = 12 + tables.length * 16;
	const directory: number[] = [];
	const body: number[] = [];
	for (const t of tables) {
		directory.push(...[...t.name].map((c) => c.charCodeAt(0)), ...be32(0), ...be32(offset));
		directory.push(...be32(t.bytes.length));
		const padded = pad(t.bytes);
		body.push(...padded);
		offset += padded.length;
	}
	return Uint8Array.from([...header, ...directory, ...body]);
}

/** The same fixture with a standard Latin ligature mapping AB to B's outline. */
export function syntheticLigatureTrueType(): Uint8Array {
	const gsub = Uint8Array.from([
		...[1, 0, 10, 30, 44].flatMap(be16), // Header.
		...be16(1),
		...be32(0x6c61746e),
		...[8, 4, 0, 0, 0xffff, 1, 0].flatMap(be16), // Latin script.
		...be16(1),
		...be32(0x6c696761),
		...[8, 0, 1, 0].flatMap(be16), // Standard ligatures.
		...[1, 4, 4, 0, 1, 8].flatMap(be16), // Ligature substitution lookup.
		...[1, 8, 1, 14, 1, 1, 1, 1, 4, 2, 2, 2].flatMap(be16),
	]);
	return withGsub(syntheticTrueType(), gsub);
}

/** `1` is wide by default; `2` is narrow. Features switch between those glyphs. */
export function syntheticFigureTrueType(): Uint8Array {
	const features = ['lnum', 'onum', 'pnum', 'tnum'];
	const lookups = [
		[1, 0, 1, 8, 1, 6, 1, 1, 1, 1], // lnum: glyph 1 + 1
		[1, 0, 1, 8, 2, 8, 1, 1, 1, 1, 2], // onum: glyph 2 to 1
		[1, 0, 1, 8, 1, 6, -1, 1, 1, 2], // pnum: glyph 2 - 1
		[7, 0, 1, 8, 1, 1, 0, 8, 2, 8, 1, 2, 1, 1, 1], // tnum: extended glyph 1 to 2
	];
	const scriptList = [
		...be16(1),
		...be32(0x6c61746e),
		...[8, 4, 0, 0, 0xffff, features.length, 0, 1, 2, 3].flatMap(be16),
	];
	const featureList = [
		...be16(features.length),
		...features.flatMap((tag, i) => [
			...Array.from(tag, (c) => c.charCodeAt(0)),
			...be16(26 + i * 6),
		]),
		...features.flatMap((_, i) => [0, 1, i].flatMap(be16)),
	];
	let offset = 2 + 2 * lookups.length;
	const lookupOffsets = lookups.flatMap((words) => {
		const start = offset;
		offset += 2 * words.length;
		return be16(start);
	});
	return withGsub(
		syntheticTrueType([
			[49, 2],
			[50, 1],
		]),
		Uint8Array.from([
			...[1, 0, 10, 10 + scriptList.length, 10 + scriptList.length + featureList.length].flatMap(
				be16,
			),
			...scriptList,
			...featureList,
			...be16(lookups.length),
			...lookupOffsets,
			...lookups.flatMap((words) => words.flatMap(be16)),
		]),
	);
}

function withGsub(data: Uint8Array, gsub: Uint8Array): Uint8Array {
	const source = parseTrueType(data)!;
	const tables = Array.from(
		source.tables,
		([tag, { offset, length }]) => [tag, source.data.subarray(offset, offset + length)] as const,
	);
	tables.push(['GSUB', gsub]);
	return writeSfnt(tables.sort());
}
