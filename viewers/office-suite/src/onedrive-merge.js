import { createLazyMerger, createStorageMerger } from 'ooxml-core/embedding';

const lazy = (name) => createLazyMerger(async () => (await import('./merge-engines.js'))[name]);

/** Hosts may replace individual handlers, disable them with undefined, or replace the router. */
export const officeMergeHandlers = {
	docx: lazy('mergeDocx'),
	xlsx: lazy('mergeXlsx'),
	pptx: lazy('mergePptx'),
	vsdx: lazy('mergeVisio'),
};
export const mergeOneDriveChanges = createStorageMerger(officeMergeHandlers);
