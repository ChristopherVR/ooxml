import { createLiveCharacters, createLiveFont, createLiveParagraphs } from 'ooxml-ui/pptx';
import type { HomeFont, HomeFontSubject } from 'ooxml-ui/pptx';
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

/** Reads the format of the words that were selected when the user went to the Format pane, or of all. */
export function liveCharacterStyle(): (
	element: PptxElement | null | undefined,
) => TextStyle | undefined {
	const characters = createLiveCharacters();
	const track = createSubscriber((update) => characters.subscribe(update));
	return (element) => {
		track();
		return characters.style(element);
	};
}

/** Reads the font the Home tab shows; what reads it runs again when the caret moves to another. */
export function liveFont(): (subject: HomeFontSubject) => HomeFont {
	const font = createLiveFont();
	const track = createSubscriber((update) => font.subscribe(update));
	return (subject) => {
		track();
		return font.read(subject);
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
