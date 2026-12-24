import type {
	MergeChoices,
	StorageMergeInput,
	StorageMergeResult,
	StorageMerger,
	VersionedFile,
} from './versioned-storage';

/** Route by file kind. Overrides replace a handler; absent kinds stay unresolved. No engines imported. */
export function createStorageMerger<F extends VersionedFile = VersionedFile>(
	handlers: Readonly<Record<string, StorageMerger<F> | undefined>>,
	options: { fallback?: StorageMerger<F> } = {},
): StorageMerger<F> {
	const registry = new Map(Object.entries(handlers));
	return (input) => {
		input.signal?.throwIfAborted();
		const handler = registry.has(input.kind) ? registry.get(input.kind) : options.fallback;
		return handler
			? runStorageMerge(handler, input)
			: {
					status: 'unresolved',
					issues: [`unsupported-merge-kind:${input.kind}`],
				};
	};
}

/** A format's three-way merger of whole files, such as `mergeDocxSnapshots`. */
export type SnapshotMerger = (
	base: Uint8Array,
	local: Uint8Array,
	remote: Uint8Array,
	options: { choices?: MergeChoices },
) => StorageMergeResult | Promise<StorageMergeResult>;

/** A storage merger over a format's, which `load` imports when two versions first need it. */
export function createLazyMerger(load: () => Promise<SnapshotMerger>): StorageMerger {
	return async ({ base, local, remote, choices, signal }) => {
		const merge = await load();
		signal?.throwIfAborted();
		return merge(base.bytes, local, remote.bytes, choices ? { choices } : {});
	};
}

/** An aborted host merge must never continue into a cloud write when it eventually resolves. */
export async function runStorageMerge<F extends VersionedFile>(
	merge: StorageMerger<F>,
	input: StorageMergeInput<F>,
): Promise<StorageMergeResult> {
	const { signal } = input;
	signal?.throwIfAborted();
	if (!signal) return merge(input);
	let abort: () => void = () => {};
	try {
		return await Promise.race([
			merge(input),
			new Promise<never>((_, reject) => {
				abort = () => reject(signal.reason);
				signal.addEventListener('abort', abort, { once: true });
				if (signal.aborted) abort();
			}),
		]);
	} finally {
		signal.removeEventListener('abort', abort);
	}
}
