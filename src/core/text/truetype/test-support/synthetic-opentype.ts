/**
 * Test fixture: the synthetic TrueType font of this folder with its outlines replaced by a small
 * `CFF ` table, so tests can check how an OpenType font is embedded without a system font. The
 * table has a header, a name and a Top DICT; the glyph programs are left out, since nothing here
 * draws them.
 */
import { parseTrueType } from '../parse';
import { writeSfnt } from '../sfnt-write';
import { syntheticTrueType } from './synthetic-truetype';

const index = (bytes: readonly number[]) => [0, 1, 1, 1, bytes.length + 1, ...bytes];
/** A CFF table whose Top DICT holds these bytes. */
export const cffTable = (dictionary: readonly number[]): Uint8Array =>
	Uint8Array.from([1, 0, 4, 1, ...index([0x53, 0x79, 0x6e]), ...index(dictionary)]);
/** `charset 0`, and a number of each encoding before it. */
export const NAMED = [28, 1, 44, 29, 0, 1, 0, 0, 30, 0x1a, 0x5f, 247, 0, 5, 139, 15];
/** `ROS`, which starts the Top DICT of a CID-keyed font. */
export const KEYED = [139, 140, 139, 12, 30];

export function syntheticOpenType(
	dictionary: readonly number[] = NAMED,
	/** A table the font does not draw with. */
	stray?: readonly [name: string, bytes: Uint8Array],
): Uint8Array {
	const font = parseTrueType(syntheticTrueType())!;
	const tables = [...font.tables]
		.filter(([name]) => name !== 'glyf' && name !== 'loca')
		.map(([name, { offset, length }]) => [name, font.data.slice(offset, offset + length)] as const);
	const bytes = writeSfnt([['CFF ', cffTable(dictionary)], ...tables, ...(stray ? [stray] : [])]);
	bytes.set([0x4f, 0x54, 0x54, 0x4f]);
	return bytes;
}
