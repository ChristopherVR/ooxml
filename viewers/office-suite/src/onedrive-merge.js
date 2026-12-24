import { createStorageMerger } from 'ooxml-core/embedding';

/** Hosts may replace individual handlers, disable them with undefined, or replace the router. */
export const officeMergeHandlers = Object.fromEntries(
	['docx', 'xlsx', 'pptx', 'vsdx'].map((kind) => [
		kind,
		async (input) => (await import('./merge-engines.js'))[kind](input),
	]),
);
export const mergeOneDriveChanges = createStorageMerger(officeMergeHandlers);
