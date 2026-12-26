import { describe, expect, it } from 'vitest';
import { cffKeying } from './cff';
import { cffGlyphOutlinePath } from './cff-outline';
import { entry, join, writeIndex } from './cff-write';
import { glyphOutlinePath } from './outline';
import { parseTrueType } from './parse';
import { writeSfnt } from './sfnt-write';
import { syntheticTrueType } from './test-support/synthetic-truetype';

/** Encode a small integer in Type 2 charstring format. */
function num(n: number): number[] {
	if (n >= -107 && n <= 107) return [n + 139];
	return [28, (n >> 8) & 0xff, n & 0xff];
}

function buildNameCff(
	charStrings: readonly (readonly number[])[],
	options: {
		globalSubrs?: readonly (readonly number[])[];
		localSubrs?: readonly (readonly number[])[];
	} = {},
): Uint8Array {
	const header = Uint8Array.from([1, 0, 4, 4]);
	const nameIndex = writeIndex([Uint8Array.from([0x53, 0x79, 0x6e])]);
	const stringIndex = writeIndex([]);
	const globalIndex = writeIndex((options.globalSubrs ?? []).map((b) => Uint8Array.from(b)));
	const csIndex = writeIndex(charStrings.map((b) => Uint8Array.from(b)));
	const localIndex = options.localSubrs
		? writeIndex(options.localSubrs.map((b) => Uint8Array.from(b)))
		: undefined;

	const makeTop = (csAt: number, privSize: number, privAt: number) =>
		writeIndex([join([entry(17, csAt), ...(privSize > 0 ? [entry(18, privSize, privAt)] : [])])]);

	const makePriv = (subrRel: number) => (localIndex ? entry(19, subrRel) : new Uint8Array(0));
	const privBytes = makePriv(localIndex ? makePriv(0).length : 0);

	const dummyTop = makeTop(0, privBytes.length, 0);
	const csAt =
		header.length + nameIndex.length + dummyTop.length + stringIndex.length + globalIndex.length;
	const privAt = csAt + csIndex.length;
	return join([
		header,
		nameIndex,
		makeTop(csAt, privBytes.length, privAt),
		stringIndex,
		globalIndex,
		csIndex,
		privBytes,
		...(localIndex ? [localIndex] : []),
	]);
}

function buildCidCff(
	charStrings: readonly (readonly number[])[],
	localSubrs: readonly (readonly number[])[],
): Uint8Array {
	const header = Uint8Array.from([1, 0, 4, 4]);
	const nameIndex = writeIndex([Uint8Array.from([0x43, 0x49, 0x44])]);
	const stringIndex = writeIndex([]);
	const globalIndex = writeIndex([]);
	const csIndex = writeIndex(charStrings.map((b) => Uint8Array.from(b)));
	const localIndex = writeIndex(localSubrs.map((b) => Uint8Array.from(b)));
	const fdSelect = Uint8Array.from([0, ...charStrings.map(() => 0)]);
	const privSample = entry(19, 0);
	const privBytes = entry(19, privSample.length);
	const makeFdArray = (privAt: number) => writeIndex([entry(18, privBytes.length, privAt)]);
	const dummyFd = makeFdArray(0);
	const makeTop = (csAt: number, fdaAt: number, fdsAt: number) =>
		writeIndex([
			join([entry(0xc1e, 0, 0, 0), entry(17, csAt), entry(0xc24, fdaAt), entry(0xc25, fdsAt)]),
		]);
	const dummyTop = makeTop(0, 0, 0);
	const csAt =
		header.length + nameIndex.length + dummyTop.length + stringIndex.length + globalIndex.length;
	const fdsAt = csAt + csIndex.length;
	const fdaAt = fdsAt + fdSelect.length;
	const privAt = fdaAt + dummyFd.length;
	return join([
		header,
		nameIndex,
		makeTop(csAt, fdaAt, fdsAt),
		stringIndex,
		globalIndex,
		csIndex,
		fdSelect,
		makeFdArray(privAt),
		privBytes,
		localIndex,
	]);
}

function wrapInOtf(cff: Uint8Array): Uint8Array {
	const base = parseTrueType(syntheticTrueType())!;
	const tables = [...base.tables]
		.filter(([name]) => name !== 'glyf' && name !== 'loca')
		.map(([name, { offset, length }]) => [name, base.data.slice(offset, offset + length)] as const);
	const bytes = writeSfnt([['CFF ', cff], ...tables]);
	bytes.set([0x4f, 0x54, 0x54, 0x4f]);
	return bytes;
}

describe('cffGlyphOutlinePath', () => {
	it('decodes lines, moves, widths, stems and hintmasks', () => {
		// Width 500, hstem (0 100), hintmask (1 byte), rmoveto (10 20), hlineto (100 200 -100), endchar
		const glyph = [
			...num(500),
			...num(0),
			...num(100),
			1, // hstem (consumes width 500 + 2 stem args)
			19,
			0x80, // hintmask (1 stem -> 1 mask byte)
			...num(10),
			...num(20),
			21, // rmoveto
			...num(100),
			...num(200),
			...num(-100),
			6, // hlineto
			14, // endchar
		];
		const cff = buildNameCff([[14], glyph]);
		expect(cffGlyphOutlinePath(cff, 1)).toEqual([
			{ t: 'M', x: 10, y: 20 },
			{ t: 'L', x: 110, y: 20 },
			{ t: 'L', x: 110, y: 220 },
			{ t: 'L', x: 10, y: 220 },
			{ t: 'Z' },
		]);
	});

	it('decodes cubic curve operators (rrcurveto, hvcurveto, vhcurveto, hhcurveto, vvcurveto)', () => {
		const glyph = [
			...num(0),
			...num(0),
			21, // rmoveto (0, 0)
			...num(10),
			...num(20),
			...num(30),
			...num(40),
			...num(50),
			...num(60),
			8, // rrcurveto
			...num(10),
			...num(20),
			...num(30),
			...num(40),
			31, // hvcurveto
			...num(5),
			...num(10),
			...num(15),
			...num(20),
			30, // vhcurveto
			14,
		];
		const cff = buildNameCff([[14], glyph]);
		const path = cffGlyphOutlinePath(cff, 1);
		expect(path).toEqual([
			{ t: 'M', x: 0, y: 0 },
			{ t: 'C', x1: 10, y1: 20, x2: 40, y2: 60, x: 90, y: 120 },
			{ t: 'C', x1: 100, y1: 120, x2: 120, y2: 150, x: 120, y: 190 },
			{ t: 'C', x1: 120, y1: 195, x2: 130, y2: 210, x: 150, y: 210 },
			{ t: 'Z' },
		]);
	});

	it('inlines global and local subroutines for name-keyed and CID-keyed fonts', () => {
		// Global subr 0 (-107): rlineto (50, 0) return
		const gsubr = [...num(50), ...num(0), 5, 11];
		// Local subr 0 (-107): rlineto (0, 80) return
		const lsubr = [...num(0), ...num(80), 5, 11];
		const glyph = [
			...num(0),
			...num(0),
			21,
			...num(-107),
			29, // callgsubr 0
			...num(-107),
			10, // callsubr 0
			14,
		];
		const nameCff = buildNameCff([[14], glyph], { globalSubrs: [gsubr], localSubrs: [lsubr] });
		expect(cffGlyphOutlinePath(nameCff, 1)).toEqual([
			{ t: 'M', x: 0, y: 0 },
			{ t: 'L', x: 50, y: 0 },
			{ t: 'L', x: 50, y: 80 },
			{ t: 'Z' },
		]);

		const cidGlyph = [...num(10), ...num(10), 21, ...num(-107), 10, 14];
		const cidCff = buildCidCff([[14], cidGlyph], [lsubr]);
		expect(cffGlyphOutlinePath(cidCff, 1)).toEqual([
			{ t: 'M', x: 10, y: 10 },
			{ t: 'L', x: 10, y: 90 },
			{ t: 'Z' },
		]);
	});

	it('dispatches through glyphOutlinePath on a parsed OpenType CFF font', () => {
		const glyph = [...num(0), ...num(0), 21, ...num(100), 6, ...num(200), 7, 14];
		const otf = wrapInOtf(buildNameCff([[14], glyph, [14], [14]]));
		const font = parseTrueType(otf, { cff: cffKeying })!;
		expect(glyphOutlinePath(font, 1)).toEqual([
			{ t: 'M', x: 0, y: 0 },
			{ t: 'L', x: 100, y: 0 },
			{ t: 'L', x: 100, y: 200 },
			{ t: 'Z' },
		]);
	});

	it('returns empty for truncated or invalid CFF tables without throwing', () => {
		expect(cffGlyphOutlinePath(new Uint8Array(0), 1)).toEqual([]);
		expect(cffGlyphOutlinePath(new Uint8Array([1, 0, 4, 1]), -1)).toEqual([]);
	});
});
