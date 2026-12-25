import { lazyLiveSource, loadLiveRuntime } from './storage-live-lazy';
import { runStorageMerge } from './storage-merge';
import { documentSaveReason } from './storage';
import type { DocumentStoredVersion } from './storage';
import { StorageConflictError } from './versioned-storage';
import type {
	VersionedFile,
	StoredDocument,
	StorageConflict,
	StorageMerger,
	StorageRequestOptions,
	StorageSaveOptions,
	VersionedStorageProvider,
	StorageSession,
	StorageSessionOptions,
} from './versioned-storage';
/**
 * One serialized cloud document identity and its last acknowledged baseline. Bytes from failed
 * saves remain available for conflict recovery. This is storage coordination, not Office merging.
 */
export function createStorageSession<F extends VersionedFile>(
	client: VersionedStorageProvider<F>,
	opened: StoredDocument<F>,
	settings: StorageSessionOptions<F> = {},
): StorageSession<F> {
	const cloneFile: (file: F) => F = settings.cloneFile ?? ((file) => structuredClone(file));
	const clone = (value: StoredDocument<F>): StoredDocument<F> => ({
		file: cloneFile(value.file),
		bytes: value.bytes.slice(),
	});
	const equal = (a: Uint8Array, b: Uint8Array) =>
		a.length === b.length && a.every((value, index) => value === b[index]);
	const cloneConflict = (value: StorageConflict<F>): StorageConflict<F> => ({
		base: clone(value.base),
		local: value.local.slice(),
		remote: clone(value.remote),
		...(value.issues ? { issues: [...value.issues] } : {}),
		...(value.overlaps ? { overlaps: structuredClone(value.overlaps) } : {}),
	});

	const conflictError = (value: StorageConflict<F>) => {
		const copy = cloneConflict(value);
		return settings.conflictError?.(copy) ?? new StorageConflictError(copy);
	};

	const attempts = settings.maxMergeAttempts ?? 1;
	if (!Number.isInteger(attempts) || attempts < 1 || attempts > 10)
		throw new RangeError('Storage merge attempts must be an integer from 1 to 10.');
	let base = clone(opened);
	let acknowledgedLocal = opened.bytes.slice();
	let local = opened.bytes.slice();
	let conflict: StorageConflict<F> | null = null;
	/** Saves without an answer. One may be stored all the same: a version like it is our own. */
	let sent: { bytes: Uint8Array; submitted: Uint8Array }[] = [];
	if (settings.unanswered) sent = [{ bytes: settings.unanswered, submitted: settings.unanswered }];
	let pending: Promise<unknown> = Promise.resolve();
	function enqueue<T>(run: () => Promise<T>): Promise<T> {
		const result = pending.then(run);
		pending = result.catch(() => {});
		return result;
	}
	function adopt(next: StoredDocument<F>, submitted = next.bytes) {
		base = clone(next);
		acknowledgedLocal = submitted.slice();
		local = next.bytes.slice();
		conflict = null;
		sent = [];
	}
	/** Goes on from `remote` when it is a save of ours that was never answered. */
	function recall(remote: StoredDocument<F>): boolean {
		const own = sent.find(({ bytes }) => equal(bytes, remote.bytes));
		if (own) adopt(remote, own.submitted);
		return !!own;
	}
	async function save(
		snapshot: Uint8Array,
		options?: StorageSaveOptions,
		editorMerge?: StorageMerger,
	): Promise<F> {
		const merge = settings.merge === false ? undefined : (settings.merge ?? editorMerge);
		const maxRebases = settings.maxMergeAttempts ?? (merge ? 3 : 1);
		local = snapshot.slice();
		conflict = null;
		let ancestor = clone(base);
		let candidate: Uint8Array = snapshot.slice();
		let rebases = 0;
		/** Until it is combined with a newer version. */
		let own: Uint8Array | undefined = snapshot;
		if (!equal(acknowledgedLocal, base.bytes)) {
			// A queued editor snapshot may predate our previous successful remote merge. Rebase its
			// local changes on the actual acknowledged bytes before writing with their fresh eTag.
			conflict = {
				base: { file: cloneFile(base.file), bytes: acknowledgedLocal.slice() },
				local: candidate.slice(),
				remote: clone(base),
			};
			if (!merge) throw conflictError(conflict);
			candidate = await mergeConflict(merge, conflict, options);
			local = candidate.slice();
		}
		// Choices are for the edits of this snapshot, not for a merge of them with an older remote.
		const origin = options?.choices && { base: clone(base), local: candidate.slice() };
		// Offline, this fails instead of one more save whose fate nobody knows.
		if (sent.length) await client.latest?.(base.file, options);
		while (true) {
			options?.signal?.throwIfAborted();
			try {
				const file = await client.save(ancestor.file, candidate, options);
				adopt({ file, bytes: candidate }, snapshot);
				return cloneFile(file);
			} catch (error) {
				if (!client.isConflict(error)) {
					sent = [{ bytes: candidate, submitted: snapshot }, ...sent.slice(0, 3)];
					throw error;
				}
			}
			options?.onSaveProgress?.({ phase: 'checking' });
			if (client.latest && client.sameContent) {
				const current = await client.latest(ancestor.file, options);
				if (
					current.kind === ancestor.file.kind &&
					documentSaveReason(ancestor.file.name, current.name) !== 'saveAs' &&
					client.sameContent(ancestor.file, current)
				) {
					// Only the revision moved (the service touched the file): retry, nothing to merge.
					if (rebases >= maxRebases) {
						conflict = {
							base: clone(ancestor),
							local: candidate.slice(),
							remote: clone(ancestor),
							issues: ['remote-keeps-changing'],
						};
						throw conflictError(conflict);
					}
					rebases++;
					ancestor = { file: cloneFile(current), bytes: ancestor.bytes.slice() };
					continue;
				}
			}
			const remote = await client.read(ancestor.file, options);
			if (
				remote.file.kind !== ancestor.file.kind ||
				documentSaveReason(ancestor.file.name, remote.file.name) === 'saveAs'
			) {
				conflict = {
					base: clone(ancestor),
					local: candidate.slice(),
					remote: clone(remote),
					issues: ['file-format-changed'],
				};
				throw conflictError(conflict);
			}
			if (equal(candidate, remote.bytes)) {
				adopt(remote, snapshot);
				return cloneFile(remote.file);
			}
			if (recall(remote)) return save(snapshot, options, editorMerge);
			conflict = {
				...(origin ?? { base: clone(ancestor), local: candidate.slice() }),
				remote: clone(remote),
			};
			if (rebases >= maxRebases) {
				conflict.issues = ['remote-keeps-changing'];
				throw conflictError(conflict);
			}
			rebases++;
			if (!equal(ancestor.bytes, remote.bytes)) {
				if (!merge) throw conflictError(conflict);
				options?.onSaveProgress?.({ phase: 'merging' });
				candidate = await mergeConflict(merge, conflict, options, own);
				own = origin && own;
				local = candidate.slice();
			}
			ancestor = clone(remote);
		}
	}
	/** `own`: what the editor has, if saves without an answer may be part of the newer version. */
	async function mergeConflict(
		merge: StorageMerger<F>,
		value: StorageConflict<F>,
		options?: StorageSaveOptions,
		own?: Uint8Array,
	): Promise<Uint8Array> {
		if (own && sent.length)
			return (await loadLiveRuntime()).mergeUnanswered(
				sent,
				own,
				mergeConflict,
				conflictError,
				merge,
				value,
				options,
			);
		let result;
		try {
			result = await runStorageMerge(merge, {
				...cloneConflict(value),
				kind: value.base.file.kind,
				...(options?.choices ? { choices: { ...options.choices } } : {}),
				...(options?.signal ? { signal: options.signal } : {}),
			});
		} catch {
			options?.signal?.throwIfAborted();
			value.issues = ['merge-failed'];
			throw conflictError(value);
		}
		options?.signal?.throwIfAborted();
		if (
			!result ||
			result.status !== 'merged' ||
			!ArrayBuffer.isView(result.bytes) ||
			!result.bytes.length
		) {
			value.issues =
				result?.status === 'unresolved' && Array.isArray(result.issues)
					? result.issues.filter((issue): issue is string => typeof issue === 'string')
					: ['invalid-merge-result'];
			if (result?.status === 'unresolved' && result.overlaps?.length)
				value.overlaps = result.overlaps;
			throw conflictError(value);
		}
		return result.bytes.slice();
	}
	async function writeCopy(
		bytes?: Uint8Array,
		name?: string,
		options?: StorageRequestOptions,
		keepOriginal = false,
	) {
		if (!client.saveCopy) throw new Error('This storage provider does not support saving copies.');
		const next = await client.saveCopy(base.file, bytes ?? local, name, options);
		if (!keepOriginal) adopt(next);
		return clone(next);
	}
	/** A stored version for the editor. It becomes the open one, in turn, once the editor shows it. */
	const storedVersion = (value: StoredDocument<F>): DocumentStoredVersion => ({
		bytes: value.bytes.slice(),
		fileName: value.file.name,
		shown: () => void enqueue(async () => adopt(value)),
	});
	const live =
		settings.live && client.watch && client.latest && client.sameContent
			? lazyLiveSource<F>({
					client,
					enqueue,
					clone,
					equal,
					state: () => ({ base, acknowledged: acknowledgedLocal }),
					refresh: (file) => (base = { ...base, file: cloneFile(file) }),
					adopt,
					recall,
					isUnsure: () => sent.length > 0,
					merge(value, editorMerge, signal) {
						const merge = settings.merge === false ? undefined : (settings.merge ?? editorMerge);
						if (!merge) throw conflictError(value);
						return mergeConflict(merge, value, signal ? { signal } : {}, value.local);
					},
					conflictError,
				})
			: undefined;
	const session: StorageSession<F> = {
		idle: () => enqueue(async () => {}),
		getSnapshot: () => ({
			file: cloneFile(base.file),
			baseBytes: base.bytes.slice(),
			conflict: conflict ? cloneConflict(conflict) : null,
		}),
		save(bytes, options) {
			const snapshot = bytes.slice();
			return enqueue(() => save(snapshot, options));
		},
		reload(options) {
			return enqueue(async () => {
				const next = await client.read(base.file, options);
				adopt(next);
				return clone(next);
			});
		},
		saveCopy(bytes, name, options) {
			const snapshot = bytes?.slice();
			return enqueue(() => writeCopy(snapshot, name, options));
		},
		storage: {
			async save(bytes, meta) {
				const snapshot = bytes.slice();
				const request = { ...meta };
				return enqueue(async () => {
					// A preceding Save As may have changed the provider's current file.
					const reason = request.keepOriginal
						? 'saveAs'
						: documentSaveReason(base.file.name, request.fileName, request.reason);
					settings.validateSave?.({ ...request, reason }, cloneFile(base.file));
					const options = {
						...(request.onProgress ? { onSaveProgress: request.onProgress } : {}),
						...(request.choices ? { choices: request.choices } : {}),
					};
					if (reason === 'saveAs') {
						const { fileName, keepOriginal } = request;
						const copy = await writeCopy(snapshot, fileName, options, keepOriginal);
						return { fileName: copy.file.name };
					}
					const file = await save(snapshot, options, request.merge);
					return {
						fileName: file.name,
						...(equal(base.bytes, snapshot) ? {} : { stored: storedVersion(clone(base)) }),
					};
				});
			},
			reload: () => enqueue(async () => storedVersion(await client.read(base.file))),
			...(live ? { live } : {}),
		},
	};
	return session;
}
