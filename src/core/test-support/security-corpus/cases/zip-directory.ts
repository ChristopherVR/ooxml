import { readDeclaredFonts } from '../../../opc/declared-fonts';
import type { SecurityCase } from '../case';

/** An empty archive of 98 bytes whose zip64 end record claims `entries` directory entries. */
function emptyZipClaiming(entries: number): Uint8Array {
	const bytes = new Uint8Array(98);
	const view = new DataView(bytes.buffer);
	const at = (offset: number, value: number) => view.setUint32(offset, value, true);
	// The zip64 end record: its signature, its size, and both counts.
	at(0, 0x06064b50);
	at(4, 44);
	at(24, entries);
	at(32, entries);
	// Its locator, pointing at offset 0 of the one disk.
	at(56, 0x07064b50);
	at(72, 1);
	// The end record, saturated so that readers go to the zip64 one.
	at(76, 0x06054b50);
	at(84, 0xffffffff);
	at(88, 0xffffffff);
	at(92, 0xffffffff);
	return bytes;
}

// The font scan is the one reader here on fflate's own directory walk, which looped over the claimed
// count up to 0.8.3 (CVE-2026-142183).
export const cases: readonly SecurityCase[] = [
	{
		name: 'a zip directory that claims more entries than the file holds is not walked',
		limits: { ms: 3_000, heapMb: 128 },
		run: () => JSON.stringify(readDeclaredFonts(emptyZipClaiming(0xffffffff))),
		expected: '{"families":[],"embedded":[]}',
	},
];
