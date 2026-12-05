/**
 * Applies a VBA package edit to a package held in memory, in JSZip or as ZIP bytes.
 */
import type JSZip from 'jszip';
import {
	indexZipArchive,
	inflateZipEntry,
	writeZipIncrementalSync,
	type ZipArchiveLimits,
} from './zip-archive';
import { openZip } from './zip-limits';
import { planVbaProjectEdit } from './vba-edit';
import type { VbaEditLimits, VbaPackageEdit } from './vba-edit-plan';
import { zipPackageReader, type VbaPackageReader } from './vba-part';

/** Applies a plan to parts kept in memory (XML is stored as UTF-8 bytes). */
export function applyVbaEditToParts(parts: Map<string, Uint8Array>, edit: VbaPackageEdit): void {
	for (const name of edit.removes) parts.delete(name);
	const encoder = new TextEncoder();
	for (const [name, data] of edit.writes)
		parts.set(name, typeof data === 'string' ? encoder.encode(data) : data);
}

/** Applies a plan to an open JSZip package. */
export function applyVbaEditToZip(zip: JSZip, edit: VbaPackageEdit): void {
	for (const name of edit.removes) zip.remove(name);
	for (const [name, data] of edit.writes) zip.file(name, data, { createFolders: false });
}

export interface SetVbaProjectOptions extends VbaEditLimits {
	/** Limits on the package archive (entry count, sizes); the shared ZIP defaults otherwise. */
	zip?: ZipArchiveLimits;
}

/**
 * {@link planVbaProjectEdit} on package bytes: returns the edited package, copying every entry the
 * plan does not touch without recompressing it.
 */
export async function setVbaProjectInPackage(
	input: Uint8Array,
	project: Uint8Array | null,
	options: SetVbaProjectOptions = {},
): Promise<{ bytes: Uint8Array; edit: VbaPackageEdit }> {
	const limits = options.zip ?? {};
	const archive = indexZipArchive(input, limits);
	if (!archive) {
		// ZIP64 and other archives the index does not take go through JSZip.
		const zip = await openZip(input, limits);
		const edit = await planVbaProjectEdit(zipPackageReader(zip), project, options);
		applyVbaEditToZip(zip, edit);
		const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
		return { bytes, edit };
	}
	const decoder = new TextDecoder();
	let read = 0;
	const reader: VbaPackageReader = {
		names: archive.order.filter((name) => !archive.entries.get(name)?.directory),
		text(name) {
			const entry = archive.entries.get(name);
			if (!entry || entry.directory) return undefined;
			const bytes = inflateZipEntry(entry, { limits, alreadyRead: read, verifyCrc: true });
			read += bytes.byteLength;
			return decoder.decode(bytes);
		},
	};
	const edit = await planVbaProjectEdit(reader, project, options);
	const bytes = writeZipIncrementalSync(archive, edit.writes, edit.removes);
	return { bytes, edit };
}
