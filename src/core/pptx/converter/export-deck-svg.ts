import type { PptxData } from '../core/types/presentation';
import type { DeckSvgOptions, DeckSvgResult, DeckSvgWarning } from './deck-svg';

export type { DeckSvgOptions, DeckSvgResult, DeckSvgWarning } from './deck-svg';

/**
 * Draws the slides of a deck as SVG files with the deck's own context: theme font, table styles,
 * field values, the chart painter the PDF writer uses, and text placed inside its insets. Nothing
 * in the output refers to an address outside the file: linked pictures and link targets are left
 * out. The drawing code is loaded with the first export.
 */
export async function exportDeckSvg(
	data: PptxData,
	options?: DeckSvgOptions,
): Promise<DeckSvgResult> {
	const deck = await import('./deck-svg');
	return deck.exportDeckSvg(data, options);
}

/** Whether a warning is about content the files lack, rather than content drawn differently. */
export function deckSvgLeftOut({ message }: DeckSvgWarning): boolean {
	return /\bleft out\b/u.test(message);
}
