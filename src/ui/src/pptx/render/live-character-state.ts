/**
 * What the character fields of the Format pane show: the format of the characters that were
 * selected when the user went to the pane, the first of them where they differ, or of the text box.
 *
 * @module render/live-character-state
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { followHeldParagraphs, heldCharacters } from './held-paragraphs';
import { textColorOf } from './inspector-helpers';
import { createLiveReading } from './live-reading';
import type { LiveReading } from './live-reading';
import { elementAtLiveSelection } from './live-text-format';

/** The style a character field shows for `element`; undefined for no text. For reading only. */
export function characterStyleAtHeldSelection(element: PptxElement): TextStyle | undefined {
	if (!hasTextProperties(element)) {
		return undefined;
	}
	return heldCharacters(element) ? elementAtLiveSelection(element).textStyle : element.textStyle;
}

/** The colour the pane's text colour control starts from. */
export const textColorAtHeldSelection = (element: PptxElement): string =>
	(hasTextProperties(element) && characterStyleAtHeldSelection(element)?.color) ||
	textColorOf(element);

/** {@link characterStyleAtHeldSelection} for one control, with word of its changes. */
export interface LiveCharacters {
	/** The style now: the same object until the format changes. Undefined for no text element. */
	style(element: PptxElement | null | undefined): TextStyle | undefined;
	subscribe: LiveReading<PptxElement, TextStyle | undefined>['subscribe'];
}

export function createLiveCharacters(): LiveCharacters {
	followHeldParagraphs();
	const reading = createLiveReading(
		(element: PptxElement | undefined) => element && characterStyleAtHeldSelection(element),
		(style, element) => [element?.id, style],
	);
	return { style: (element) => reading.read(element ?? undefined), subscribe: reading.subscribe };
}
