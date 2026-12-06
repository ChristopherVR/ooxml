/**
 * Applies a VBA package edit to a package held in memory, in JSZip or as ZIP bytes.
 */
import type JSZip from 'jszip';
import {
	indexZipArchive,
	inflateZipEntry,
	writeZipIncrementalSync,
	type ZipArchiveIndex,
	type ZipArchiveLimits,
} from './zip-archive';
import { openZip } from './zip-limits';
import { planVbaProjectEdit } from './vba-edit';
import type { VbaEditLimits, VbaEditOptions, VbaPackageEdit } from './vba-edit-plan';
import { officeFileExtension } from './vba-content-types';
import {
	inspectVbaPackage,
	zipPackageReader,
	type VbaPackageInfo,
	type VbaPackageReader,
} from './vba-part';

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

export interface SetVbaProjectOptions extends VbaEditOptions {
	/** Limits on the package archive (entry count, sizes); the shared ZIP defaults otherwise. */
	zip?: ZipArchiveLimits;
}

/** A reader over package bytes: the archive index when it takes them, else JSZip. */
async function bytesReader(
	input: Uint8Array,
	limits: ZipArchiveLimits,
): Promise<
	{ reader: VbaPackageReader; archive: ZipArchiveIndex } | { reader: VbaPackageReader; zip: JSZip }
> {
	const archive = indexZipArchive(input, limits);
	if (!archive) {
		// ZIP64 and other archives the index does not take go through JSZip.
		const zip = await openZip(input, limits);
		return { reader: zipPackageReader(zip), zip };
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
	return { reader, archive };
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
	const source = await bytesReader(input, options.zip ?? {});
	const edit = await planVbaProjectEdit(source.reader, project, options);
	if ('zip' in source) {
		applyVbaEditToZip(source.zip, edit);
		const bytes = await source.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
		return { bytes, edit };
	}
	return { bytes: writeZipIncrementalSync(source.archive, edit.writes, edit.removes), edit };
}

/** The macros of package bytes (see {@link inspectVbaPackage}), read without inflating the rest. */
export async function inspectVbaPackageBytes(
	input: Uint8Array,
	limits: ZipArchiveLimits = {},
): Promise<VbaPackageInfo> {
	return inspectVbaPackage((await bytesReader(input, limits)).reader);
}

/**
 * The file extension (no dot) Office gives package bytes, from their main content type: what a
 * saved package should be called (`docm` once a project was added, `xlsx` once it was removed).
 */
export async function officePackageExtension(
	input: Uint8Array,
	limits: ZipArchiveLimits = {},
): Promise<string | undefined> {
	return officeFileExtension((await inspectVbaPackageBytes(input, limits)).mainContentType);
}
