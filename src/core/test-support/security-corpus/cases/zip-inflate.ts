import { deflateZeros, lyingZipOf } from '../../../opc/__fixtures__/lying-zip';
import { inflateRawCapped } from '../../../opc/inflate-raw';
import { indexZipArchive, inflateZipEntry } from '../../../opc/zip-archive';
import type { SecurityCase } from '../case';

/** 256 MiB of zeros behind a header that declares 64 bytes: about 256 KB of DEFLATE input. */
const BOMB_BYTES = 256 * 1024 * 1024;

function failure(error: unknown): string {
	const fault = error as { code?: string; kind?: string };
	return `${fault.code}:${fault.kind}`;
}

// The guarded inflater runs on native zlib where the runtime has it and on fflate in slices
// elsewhere; both must stop near the declared size instead of inflating the whole entry.
export const cases: readonly SecurityCase[] = [
	{
		name: 'a zip entry that inflates past its declared size is refused before it is inflated whole',
		limits: { ms: 8_000, heapMb: 160 },
		run: async () => {
			const zip = lyingZipOf([
				{ name: 'a.xml', data: await deflateZeros(BOMB_BYTES), declared: 64 },
			]);
			const entry = indexZipArchive(zip)!.entries.get('a.xml')!;
			try {
				inflateZipEntry(entry);
				return 'inflated';
			} catch (error) {
				return failure(error);
			}
		},
		expected: 'ZIP_BOMB:declaredSize',
	},
	{
		name: 'the script inflater refuses an understated entry within one bounded slice',
		limits: { ms: 8_000, heapMb: 160 },
		run: async () => {
			const data = await deflateZeros(BOMB_BYTES);
			let produced = 0;
			try {
				inflateRawCapped(
					data,
					64,
					(size) => {
						produced = size;
						return new Error('over');
					},
					{ scriptOnly: true },
				);
				return 'inflated';
			} catch {
				// One slice may run ahead of the cap, never the whole entry.
				return produced > 64 && produced <= 8 * 1024 * 1024 ? 'refused' : `produced ${produced}`;
			}
		},
		expected: 'refused',
	},
];
