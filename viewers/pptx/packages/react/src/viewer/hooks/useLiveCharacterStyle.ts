import { createLiveCharacters } from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { useState, useSyncExternalStore } from 'react';

/** The format of the words that were selected in `element` when the user went to the Format pane, or of all of it. */
export function useLiveCharacterStyle(
	element: PptxElement | null | undefined,
): TextStyle | undefined {
	const [characters] = useState(createLiveCharacters);
	const read = () => characters.style(element);
	return useSyncExternalStore(characters.subscribe, read, read);
}
