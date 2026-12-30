import { WorkspaceCopyError } from './errors.js';

const defaultName = 'Office files';
const deviceName = /^(?:con|prn|aux|nul|clock\$|conin\$|conout\$|(?:com|lpt)\d)(?: *\.|$)/iu;

/** Keep one portable filename, without directories, device names or encoded separators. */
function portableStem(name, fallback) {
	const leaf = name.normalize('NFKC').split(/[\\/]/u).at(-1);
	const clean = leaf.replace(/[<>:"|?*%#\p{Cc}\p{Cf}\p{Cs}]+/gu, '_').replace(/\s+/gu, ' ');
	// Reserve room for a collision suffix and extension. Streaming drops an unfinished UTF-8 character.
	const bytes = new TextEncoder().encode(clean).subarray(0, 240);
	const stem = new TextDecoder().decode(bytes, { stream: true }).replace(/^[ .]+|[ .]+$/gu, '');
	return deviceName.test(stem) ? '_' + stem : stem || fallback;
}

function entryName(name, used) {
	const dot = name.lastIndexOf('.');
	const stem = portableStem(name.slice(0, dot), 'Document');
	const extension = name.slice(dot);
	for (let n = 1; ; n++) {
		const candidate = stem + (n === 1 ? '' : ` (${n})`) + extension;
		// Fold case on both sides of mappings such as sharp S, and compare composed characters.
		const key = candidate.toLowerCase().toUpperCase().normalize('NFC');
		if (used.has(key)) continue;
		used.add(key);
		return candidate;
	}
}

function requireExportable(sessions, id) {
	const open = sessions.sessions.get(id);
	if (open?.preview)
		throw new Error('Finish reviewing suggested changes before downloading these files.');
	if (open?.incomplete)
		throw new Error(
			'A selected presentation did not finish loading. Reopen it or remove it from the selection.',
		);
}

/** The profile's export command returns unsaved edits as a copy or the original stored bytes.
 * Only the exported names and bytes enter the ZIP, never the document or its connection details. */
export async function archiveFiles(
	ids,
	sessions,
	name = defaultName,
	onProgress = () => {},
	selectedFiles,
) {
	const selected = Array.isArray(ids) || ids instanceof Set ? [...ids] : [];
	if (!selected.length) throw new Error('Select files to download.');
	if (selected.length > 100) throw new Error('Select up to 100 files for one ZIP.');
	if (
		new Set(selected).size !== selected.length ||
		selected.some((id) => typeof id !== 'string' || !/^[\w-]{1,100}$/u.test(id))
	)
		throw new Error('Select each file once from this workspace.');

	const { officePackageKind, writeZipIncremental } = await import('ooxml-core/opc');
	const entries = new Map();
	const used = new Set();
	let total = 0;
	for (const id of selected) {
		requireExportable(sessions, id);
		let file;
		try {
			file = await sessions.export(id, selectedFiles?.get(id));
		} catch (cause) {
			requireExportable(sessions, id);
			if (cause instanceof WorkspaceCopyError) throw cause;
			throw new Error(
				'Office could not export a selected file. Check that it opens and try again.',
				{ cause },
			);
		}
		requireExportable(sessions, id);
		if (
			file?.id !== id ||
			typeof file.name !== 'string' ||
			!officePackageKind(file.name) ||
			!(file.bytes instanceof Uint8Array) ||
			!file.bytes.byteLength
		)
			throw new Error('A selected file is unavailable. Refresh the workspace and try again.');
		total += file.bytes.byteLength;
		if (total > 128 * 1024 * 1024)
			throw new Error('Select files totaling 128 MB or less for one ZIP.');
		entries.set(entryName(file.name, used), file.bytes);
		onProgress(entries.size, selected.length);
	}
	const stem = portableStem(name.trim().replace(/\.zip$/iu, ''), defaultName);
	// Office packages are already compressed.
	const bytes = await writeZipIncremental(null, entries, undefined, { level: 0 });
	return { name: stem + '.zip', bytes };
}
