import { indexZipArchive, inflateZipEntry, officePackageKind } from 'ooxml-core/opc';
import { officePackageExtension } from 'ooxml-core/opc/vba';
import { entryName, maxArchiveBytes, maxArchiveFiles } from './archive-names.js';
import { readLocalBytes } from './read-local-bytes.js';

const limits = {
	label: 'Project',
	maxEntries: maxArchiveFiles,
	maxEntryBytes: maxArchiveBytes,
	maxTotalBytes: maxArchiveBytes,
	// Download ZIP stores packages without compression. Leave room for their ZIP headers.
	maxInputBytes: maxArchiveBytes + 1024 * 1024,
};

class ArchiveError extends Error {}

/** Read only a flat collection of native documents. Return no partial selection on error. */
export async function readProjectArchive(file) {
	const tooLarge = 'Choose a ZIP of up to 100 Office files totalling 128 MB or less.';
	if (file.size > limits.maxInputBytes) throw new ArchiveError(tooLarge);
	try {
		const input = await readLocalBytes(file).catch(() => {
			throw new ArchiveError(
				'Office could not read this ZIP. Choose it again or try a local copy.',
			);
		});
		const zip = indexZipArchive(input, limits);
		if (!zip?.entries.size)
			throw new ArchiveError('Choose a non-empty ZIP created with Download ZIP.');
		const files = [];
		const used = new Set();
		let alreadyRead = 0;
		for (const entry of zip.entries.values()) {
			const kind = officePackageKind(entry.name);
			if (!kind || /[/\\]/u.test(entry.name))
				throw new ArchiveError(
					'Choose a ZIP containing only Word, Excel, PowerPoint or Visio files, without folders.',
				);
			const raw = inflateZipEntry(entry, { limits, alreadyRead, verifyCrc: true });
			alreadyRead += raw.byteLength;
			const extension = await officePackageExtension(raw).catch(() => {
				throw new ArchiveError(
					'An Office file could not be checked. Open large, damaged or protected files separately.',
				);
			});
			if (!extension || !entry.name.toLowerCase().endsWith('.' + extension))
				throw new ArchiveError(
					'A file in this ZIP does not match its Office file type. Check the original files.',
				);
			// Stored entries are views of the same archive. Give each file its own backing store.
			const bytes = raw.byteLength === raw.buffer.byteLength ? raw : raw.slice();
			files.push({ name: entryName(entry.name, used), kind, bytes });
		}
		return files;
	} catch (cause) {
		if (cause instanceof ArchiveError) throw cause;
		if (['maxEntries', 'maxTotalBytes', 'maxEntryBytes', 'maxInputBytes'].includes(cause?.kind))
			throw new ArchiveError(tooLarge);
		throw new ArchiveError(
			'Office could not read every file. Check for damaged or password-protected files and try a new ZIP.',
		);
	}
}

if (typeof WorkerGlobalScope !== 'undefined' && self instanceof WorkerGlobalScope) {
	self.addEventListener('message', async (event) => {
		if (event.origin && event.origin !== self.location.origin) return;
		try {
			const files = await readProjectArchive(event.data);
			self.postMessage(
				{ files },
				files.map((file) => file.bytes.buffer),
			);
		} catch (error) {
			self.postMessage({ error: error instanceof ArchiveError ? error.message : undefined });
		}
	});
}
