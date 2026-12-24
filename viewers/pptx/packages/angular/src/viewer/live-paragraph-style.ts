import { computed, DestroyRef, inject, Injectable, signal } from '@angular/core';
import type { Signal } from '@angular/core';
import { createLiveCharacters, createLiveFont, createLiveParagraphs } from 'ooxml-ui/pptx';
import type { HomeFont, HomeFontSubject } from 'ooxml-ui/pptx';
import type { PptxElement, TextStyle } from 'pptx-viewer-core';

/** The format of the paragraphs being edited in `element`, or of all of them; it follows the caret. */
export function injectLiveParagraphStyle(
	element: () => PptxElement | null | undefined,
): Signal<TextStyle | undefined> {
	const paragraphs = createLiveParagraphs();
	const moved = signal(0);
	inject(DestroyRef).onDestroy(paragraphs.subscribe(() => moved.update((count) => count + 1)));
	return computed(() => {
		moved();
		return paragraphs.style(element());
	});
}

/** The format of the words that were selected in `element` when the user went to the Format pane, or of all of it. */
export function injectLiveCharacterStyle(
	element: () => PptxElement | null | undefined,
): Signal<TextStyle | undefined> {
	const characters = createLiveCharacters();
	const moved = signal(0);
	inject(DestroyRef).onDestroy(characters.subscribe(() => moved.update((count) => count + 1)));
	return computed(() => {
		moved();
		return characters.style(element());
	});
}

/** The font the Home tab shows for `subject`; it follows the caret. */
export function injectLiveFont(subject: () => HomeFontSubject): Signal<HomeFont> {
	const font = createLiveFont();
	const moved = signal(0);
	inject(DestroyRef).onDestroy(font.subscribe(() => moved.update((count) => count + 1)));
	return computed(() => {
		moved();
		return font.read(subject());
	});
}

/** The elements the Format pane formats, primary first. Provided by the inspector panel. */
@Injectable()
export class FormatSelectionService {
	elements: () => readonly PptxElement[] = () => [];
}
