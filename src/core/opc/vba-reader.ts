// Package readers for the VBA inspection: parts already in memory, or an open JSZip package.
import type JSZip from 'jszip';
import type { VbaPackageReader } from './vba-part';

const utf8 = new TextDecoder();

/** A reader over package parts already in memory, keyed by ZIP item name. */
export function mapPackageReader(
	parts: ReadonlyMap<string, Uint8Array | string>,
): VbaPackageReader {
	return {
		names: [...parts.keys()],
		text(name) {
			const data = parts.get(name);
			return data === undefined || typeof data === 'string' ? data : utf8.decode(data);
		},
	};
}

/** A reader over an open JSZip package (directories are not items). */
export function zipPackageReader(zip: JSZip): VbaPackageReader {
	return {
		names: Object.keys(zip.files).filter((name) => !zip.files[name]?.dir),
		text: (name) => zip.file(name)?.async('string'),
	};
}
