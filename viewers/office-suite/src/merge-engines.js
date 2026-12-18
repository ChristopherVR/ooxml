/**
 * The three-way merges OneDrive needs when a file changed in both places. They load through this
 * module, so the start screen does not download the names of the files each merge is made of.
 * The wrappers destructure, which lets the bundle leave the rest of each engine's exports out.
 */
/** @param {Parameters<typeof import('ooxml-core/docx').mergeDocxSnapshots>} args */
export async function mergeDocx(...args) {
	const { mergeDocxSnapshots: merge } = await import('ooxml-core/docx');
	return merge(...args);
}
/** @param {Parameters<typeof import('ooxml-core/xlsx/collab').mergeWorkbookSnapshots>} args */
export async function mergeXlsx(...args) {
	const { mergeWorkbookSnapshots: merge } = await import('ooxml-core/xlsx/collab');
	return merge(...args);
}
/** @param {Parameters<typeof import('ooxml-core/pptx').mergePptxSnapshots>} args */
export async function mergePptx(...args) {
	const { mergePptxSnapshots: merge } = await import('ooxml-core/pptx');
	return merge(...args);
}
/** @param {Parameters<typeof import('ooxml-core/visio/collab').mergeDrawingSnapshots>} args */
export async function mergeVisio(...args) {
	const { mergeDrawingSnapshots: merge } = await import('ooxml-core/visio/collab');
	return merge(...args);
}
