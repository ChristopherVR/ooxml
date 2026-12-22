import { createLiveParagraphs } from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { useState, useSyncExternalStore } from 'react';

/** The format of the paragraphs being edited in `element`, or of all of them; it follows the caret. */
export function useLiveParagraphStyle(
	element: PptxElement | null | undefined,
): TextStyle | undefined {
	const [paragraphs] = useState(createLiveParagraphs);
	const read = () => paragraphs.style(element);
	return useSyncExternalStore(paragraphs.subscribe, read, read);
}
