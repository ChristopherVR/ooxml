/**
 * The three-way merges OneDrive needs when a file changed in both places. They load through this
 * module, so the start screen does not download the names of the files each merge is made of. Each is
 * exported by its file kind.
 * The loaders destructure, which lets the bundle leave the rest of each engine's exports out.
 */
import { createLazyMerger } from 'ooxml-core/embedding';

export const docx = createLazyMerger(async () => {
	const { mergeDocxSnapshots } = await import('ooxml-core/docx');
	return mergeDocxSnapshots;
});
export const xlsx = createLazyMerger(async () => {
	const { mergeWorkbookSnapshots } = await import('ooxml-core/xlsx/collab');
	return mergeWorkbookSnapshots;
});
export const pptx = createLazyMerger(async () => {
	const { mergePptxSnapshots } = await import('ooxml-core/pptx');
	return mergePptxSnapshots;
});
export const vsdx = createLazyMerger(async () => {
	const { mergeDrawingSnapshots } = await import('ooxml-core/visio/collab');
	return mergeDrawingSnapshots;
});
