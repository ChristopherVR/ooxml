import type { PptxElement } from 'pptx-viewer-core';
import type { InjectionKey } from 'vue';

/** The elements the Format pane formats, primary first; not provided outside it. */
export const FormatSelectionKey: InjectionKey<() => readonly PptxElement[]> =
	Symbol('pptx-format-selection');
