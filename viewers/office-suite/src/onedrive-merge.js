import { createStorageMerger } from 'ooxml-core/embedding';

const lazy =
	(load) =>
	async ({ base, local, remote, choices, signal }) => {
		const merge = await load();
		signal?.throwIfAborted();
		return merge(base.bytes, local, remote.bytes, { choices });
	};

/** Hosts may replace individual handlers, disable them with undefined, or replace the router. */
export const officeMergeHandlers = {
	docx: lazy(async () => (await import('./merge-engines.js')).mergeDocx),
	xlsx: lazy(async () => (await import('./merge-engines.js')).mergeXlsx),
	pptx: lazy(async () => (await import('./merge-engines.js')).mergePptx),
	vsdx: lazy(async () => (await import('./merge-engines.js')).mergeVisio),
};
export const mergeOneDriveChanges = createStorageMerger(officeMergeHandlers);
