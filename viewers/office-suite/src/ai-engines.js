/**
 * The PowerPoint and Excel functions the assistant's operations call. `ai-operations.js` imports
 * this module lazily, so the list of files the two engines preload (a few hundred chunk names)
 * sits in this module's small chunk instead of the chat page's: the chat route downloads it on
 * the first tool call that needs an engine, not when the page opens. Each function is
 * destructured where it is imported, so the bundle keeps only what it uses of each entry: the
 * whole Excel namespace would hold the chart engine, and the chunk that holds it would join every
 * Excel workbook's download.
 */

/** @param {Uint8Array} bytes */
export const inspectPresentationText = async (bytes) => {
	const { inspectPresentationText: inspect } = await import('ooxml-core/pptx');
	return inspect(bytes, { includeData: true, omitHidden: true });
};

/** @param {Parameters<typeof import('ooxml-core/pptx').setPresentationRunText>} args */
export const setPresentationRunText = async (...args) => {
	const { setPresentationRunText: set } = await import('ooxml-core/pptx');
	return set(...args);
};

/** @param {Parameters<typeof import('ooxml-core/pptx').createPresentationFromOutline>} args */
export const createPresentationFromOutline = async (...args) => {
	const { createPresentationFromOutline: create } = await import('ooxml-core/pptx');
	return create(...args);
};

/** @param {Parameters<typeof import('ooxml-core/pptx').planPresentation>} args */
export const planPresentation = async (...args) => {
	const { planPresentation: plan } = await import('ooxml-core/pptx');
	return plan(...args);
};

/** Excel's address formatter. */
export const addressFormatter = () =>
	import('ooxml-core/xlsx').then(({ formatAddress }) => formatAddress);

/** How many cells an A1 range covers; 0 when it is none. */
export const rangeCells = async (range) => {
	const { parseRange, rangeSize } = await import('ooxml-core/xlsx');
	const parsed = parseRange(range);
	return parsed ? rangeSize(parsed) : 0;
};
