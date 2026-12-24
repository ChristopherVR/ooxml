import { createStorageMerger } from 'ooxml-core/embedding';

const lazy =
	(name) =>
	async ({ base, local, remote, choices, signal }) => {
		const { [name]: merge } = await import('./merge-engines.js');
		signal?.throwIfAborted();
		return merge(base.bytes, local, remote.bytes, { choices });
	};

/** Hosts may replace individual handlers, disable them with undefined, or replace the router. */
export const officeMergeHandlers = {
	docx: lazy('mergeDocx'),
	xlsx: lazy('mergeXlsx'),
	pptx: lazy('mergePptx'),
	vsdx: lazy('mergeVisio'),
};
export const mergeOneDriveChanges = createStorageMerger(officeMergeHandlers);
