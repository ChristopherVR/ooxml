import type {
	StorageConflict,
	StorageMerger,
	StorageSaveOptions,
	VersionedFile,
} from './versioned-storage';

/** The merge of a storage session. A conflict is noted in `value` and thrown. */
export type SessionMerge<F extends VersionedFile> = (
	merge: StorageMerger<F>,
	value: StorageConflict<F>,
	options?: StorageSaveOptions,
) => Promise<Uint8Array>;

/**
 * Combines `own`, what the editor has, with a newer version after saves that were never answered.
 * Others may have built on such a save, and what the user took back since then looks untouched. So
 * the edits since each of them are applied as well, which changes nothing when it was not stored.
 */
export async function mergeUnanswered<F extends VersionedFile>(
	sent: readonly { submitted: Uint8Array }[],
	own: Uint8Array,
	mergeConflict: SessionMerge<F>,
	conflictError: (value: StorageConflict<F>) => Error,
	...[merge, value, options]: Parameters<SessionMerge<F>>
): Promise<Uint8Array> {
	const { signal, choices } = options ?? {};
	let bytes = await mergeConflict(merge, value, options);
	for (const { submitted } of sent) {
		const step: StorageConflict<F> = {
			base: { file: value.base.file, bytes: submitted },
			local: own,
			remote: { file: value.remote.file, bytes },
		};
		try {
			bytes = await mergeConflict(merge, step, options).catch((error: unknown) => {
				if (!choices || !step.overlaps) throw error;
				// Asked about it once already: beyond that, what somebody else wrote stays.
				const theirs = step.overlaps.map(({ id }) => [id, 'theirs' as const]);
				return mergeConflict(merge, step, {
					...options,
					choices: { ...Object.fromEntries(theirs), ...choices },
				});
			});
		} catch {
			signal?.throwIfAborted();
			// The versions to show are the real ones, not those of this step.
			Object.assign(value, { issues: step.issues, overlaps: step.overlaps });
			throw conflictError(value);
		}
	}
	return bytes;
}
