import { createLiveParagraphs } from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';
import { getContext, setContext } from 'svelte';
import { createSubscriber } from 'svelte/reactivity';

/**
 * Reads the format of the paragraphs being edited in an element, or of all of them. A template or
 * rune that reads it runs again when the caret moves to another format.
 */
export function liveParagraphStyle(): (
	element: PptxElement | null | undefined,
) => TextStyle | undefined {
	const paragraphs = createLiveParagraphs();
	const track = createSubscriber((update) => paragraphs.subscribe(update));
	return (element) => {
		track();
		return paragraphs.style(element);
	};
}

const FormatSelectionKey = Symbol('pptx-svelte-format-selection');

/** Provide the elements the Format pane formats, primary first. Call at component init. */
export function provideFormatSelection(get: () => readonly PptxElement[]): void {
	setContext(FormatSelectionKey, get);
}

/** Those elements; empty outside the Format pane. Call at component init. */
export function getFormatSelection(): () => readonly PptxElement[] {
	return getContext<(() => readonly PptxElement[]) | undefined>(FormatSelectionKey) ?? (() => []);
}
