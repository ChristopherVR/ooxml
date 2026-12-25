// The first save of a restored recovery copy. The storage takes the edits for ones made to the file
// it opened, but the copy can be older than that file: they are combined here first.
import {
	StorageConflictError,
	type DocumentSaveMeta,
	type DocumentSaveResult,
	type DocumentStorage,
	type StorageConflict,
	type StorageMergeResult,
} from 'ooxml-core/embedding';

/** What `FileRecovery` knows of the open document. */
export interface RestoredCopy {
	/** A version of the file that the edits were made to, where that is known. */
	base?: Uint8Array | undefined;
	/** The file as it was before a copy was restored over it, until the user has saved that copy. */
	file?: Uint8Array | undefined;
}

const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
	a.byteLength === b.byteLength && a.every((value, index) => value === b[index]);

const WHOLE_FILE = 'restored-file';

/** Without the file that the copy was made from, only the user can tell which one to keep. */
function chooseFile(
	{ local, remote }: StorageConflict,
	meta: DocumentSaveMeta,
): StorageMergeResult {
	const side = meta.choices?.[WHOLE_FILE];
	if (side) return { status: 'merged', bytes: side === 'mine' ? local : remote.bytes };
	return {
		status: 'unresolved',
		issues: [],
		overlaps: [
			{
				id: WHOLE_FILE,
				part: '',
				kind: 'edited',
				where: 'whole document',
				place: [{ kind: 'document' }],
				base: null,
				mine: { text: meta.fileName },
				theirs: { text: meta.fileName },
			},
		],
	};
}

async function combine(
	conflict: StorageConflict,
	meta: DocumentSaveMeta,
	isBaseKnown: boolean,
): Promise<StorageMergeResult> {
	const { merge, choices } = meta;
	if (!isBaseKnown) return chooseFile(conflict, meta);
	if (!merge) return { status: 'unresolved', issues: [] };
	try {
		return await merge({
			...conflict,
			kind: conflict.remote.file.kind,
			...(choices ? { choices } : {}),
		});
	} catch {
		return { status: 'unresolved', issues: ['merge-failed'] };
	}
}

/** `storage` for the saves of a restored copy. Ends `copy.file` once the document is the file's. */
export function restoredStorage(storage: DocumentStorage, copy: RestoredCopy): DocumentStorage {
	const { label, reload } = storage;
	return {
		...(label === undefined ? {} : { label }),
		...(reload ? { reload: () => reload.call(storage) } : {}),
		save: (bytes, meta) => saveRestored(storage, bytes, meta, copy),
	};
}

/** Rejects like any save that meets a newer version when the user has to choose. */
async function saveRestored(
	storage: DocumentStorage,
	bytes: Uint8Array,
	meta: DocumentSaveMeta,
	copy: RestoredCopy,
): Promise<DocumentSaveResult | void> {
	const { base, file } = copy;
	const isCopy = meta.keepOriginal || meta.reason === 'saveAs';
	// Without live changes a host's own store says itself when a copy is out of date (`requiresCopy`).
	const isCurrent = base && file ? sameBytes(base, file) : !storage.live;
	if (!file || isCopy || isCurrent) {
		const result = await storage.save(bytes, meta);
		if (!meta.keepOriginal && !result?.keepOriginal) copy.file = undefined;
		return result;
	}
	const name = meta.fileName;
	const about = { name, kind: name.slice(name.lastIndexOf('.') + 1).toLowerCase() };
	const conflict: StorageConflict = {
		base: { file: about, bytes: base ?? file },
		local: bytes,
		remote: { file: about, bytes: file },
	};
	const merged = await combine(conflict, meta, !!base);
	if (merged.status !== 'merged') {
		const { issues, overlaps } = merged;
		throw new StorageConflictError({
			...conflict,
			issues,
			...(overlaps?.length ? { overlaps } : {}),
		});
	}
	const result = await storage.save(merged.bytes, meta);
	if (result?.keepOriginal) return result;
	const latest = result?.stored?.bytes ?? merged.bytes;
	// Until it is shown, the open document lacks what others wrote, and the next save adds it again.
	copy.file = latest;
	return {
		...result,
		stored: {
			bytes: latest,
			fileName: result?.fileName ?? name,
			shown() {
				result?.stored?.shown();
				copy.file = undefined;
			},
		},
	};
}
