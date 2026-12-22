import { HIDE_INK_ATTRIBUTE, INK_ATTRIBUTE, INK_CAPTURE_ATTRIBUTE } from '../ink-visibility';

/** The classes the bindings give an ink element, drawn here (`ink`) or read as a content part. */
const INK = ['ink', 'contentpart']
	.flatMap((kind) => ['pptxv', 'pptx-vue', 'pptx-ng', 'pptx-svelte'].map((p) => `.${p}-${kind}`))
	.concat(`[${INK_ATTRIBUTE}]`)
	.join(', ');

/** Some viewers present inside the editing viewport, so `data-pptx-presenting` is left out, as is a capture. */
export const EDITOR_INK_VISIBILITY_CSS = `
  [${HIDE_INK_ATTRIBUTE}]:not([${INK_CAPTURE_ATTRIBUTE}]) [data-pptx-viewport] :is(${INK}):not([data-pptx-presenting] *) {
    visibility: hidden;
  }
`;
