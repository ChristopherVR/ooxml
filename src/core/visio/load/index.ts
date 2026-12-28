import { parseVsdx, type ParseVsdxOptions } from '../parser';
import { VisioPackageError } from '../package';
import type { VisioDocument } from '../model';
import type { LegacyVsdEdit } from './vsd-copy';
import type { ParseLegacyVsdOptions } from '../legacy';
export type { LegacyVsdEdit };
export { defaultXmlHeapBytes } from '../heap-limit';

/** Export a separate VSD copy, preserving opaque streams including macros. */
export async function saveLegacyVsdCopy(
	input: Uint8Array | ArrayBuffer,
	edit: LegacyVsdEdit | readonly LegacyVsdEdit[],
	options: ParseLegacyVsdOptions = {},
): Promise<Uint8Array> {
	if (input.byteLength > (options.limits?.maxInputBytes ?? 32 * 1024 * 1024))
		throw new VisioPackageError('LIMIT_INPUT', 'Legacy Visio input exceeds limit.');
	const bytes =
		input instanceof Uint8Array ? Uint8Array.from(input) : new Uint8Array(input.slice(0));
	const edits: readonly LegacyVsdEdit[] = 'type' in edit ? [edit] : edit;
	const commands = edits.map((item) => ({ ...item }));
	const { editLegacyVsdCopy } = await import('./vsd-copy');
	return editLegacyVsdCopy(bytes, commands, options);
}

/**
 * Dispatch on container bytes, keeping the VSDX parser and its options intact. The legacy VSD
 * reader (ole2's binary codecs) loads only for a compound file, so opening or creating a VSDX
 * drawing never downloads it.
 */
export async function loadVisio(
	input: Uint8Array | ArrayBuffer,
	options: ParseVsdxOptions = {},
): Promise<VisioDocument> {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	if (
		[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((value, index) => bytes[index] === value)
	) {
		const { parseLegacyVsd } = await import('../legacy');
		return parseLegacyVsd(bytes, options);
	}
	if (bytes[0] === 0x50 && bytes[1] === 0x4b) return parseVsdx(input, options);
	if ([0x3c, 0xef, 0xfe, 0xff, 0, 9, 10, 13, 32].includes(bytes[0] ?? -1)) {
		const { parseLegacyVdx } = await import('./vdx');
		return parseLegacyVdx(bytes, options);
	}
	throw new VisioPackageError(
		'UNSUPPORTED_FORMAT',
		'Expected a VSD compound file, VDX drawing or VSDX ZIP package.',
	);
}
