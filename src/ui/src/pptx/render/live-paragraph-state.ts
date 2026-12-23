/**
 * What the Paragraph controls show: the format of the paragraph that holds the caret, of the
 * selected ones, of those that were being edited when the user went to the Format pane, or of the
 * whole text box. A property on which those
 * paragraphs disagree is marked mixed ({@link withOtherTargets}), so a field shows no value.
 *
 * @module render/live-paragraph-state
 */
import type { PptxElement, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { followHeldParagraphs, heldParagraphs } from './held-paragraphs';
import { getActiveInlineListSelection } from './inline-list-controller';
import { elementWithDraft } from './inline-list-draft';
import { activeInlineListParagraphs } from './inline-paragraph-range';
import { otherTargetsOf, withOtherTargets } from './inspector/mixed-target';
import { createLiveReading } from './live-reading';
import type { LiveReading } from './live-reading';
import { readLivePlainText } from './live-text-format';
import { indentStepUpdate } from './paragraph-indent-step';
import { paragraphStyleEntries } from './paragraph-styles';
import type { ParagraphHomeInput } from './ribbon-home-state';
import { paragraphHomeAlign } from './ribbon-home-state';

/** The styles of the paragraphs a paragraph format given now would change. */
function liveParagraphStyles(element: PptxElement): TextStyle[] {
	const list = getActiveInlineListSelection();
	if (list) {
		if (list.kind !== 'supported' || list.snapshot.elementId !== element.id) {
			return [];
		}
		const draft = elementWithDraft(element, list.snapshot);
		const range = activeInlineListParagraphs(draft) ?? heldParagraphs(draft);
		return range ? paragraphStyleEntries(draft, range).map(({ style }) => style) : [];
	}
	const live = readLivePlainText(element);
	const shown = live?.element ?? element;
	return paragraphStyleEntries(shown, live?.paragraphs ?? heldParagraphs(shown)).map(
		({ style }) => style,
	);
}

/**
 * The style of the first paragraph a paragraph format given now would change, with the others'
 * beside it: the body's with what that paragraph declares. For reading only.
 */
export function paragraphStyleAtLiveSelection(element: PptxElement): TextStyle | undefined {
	if (!hasTextProperties(element)) {
		return undefined;
	}
	const [first, ...others] = liveParagraphStyles(element);
	return first ? withOtherTargets(first, others) : element.textStyle;
}

/**
 * The change Increase or Decrease Indent makes, `delta` pixels from the indent of the paragraph
 * being edited; several paragraphs each move from their own. `shown` is the style to step from
 * where `element` has no text of its own (a table).
 */
export function steppedParagraphIndent(
	element: PptxElement | null | undefined,
	delta: number,
	shown?: Partial<TextStyle>,
): Partial<TextStyle> {
	const current = (element && paragraphStyleAtLiveSelection(element)) ?? shown;
	return indentStepUpdate(current?.paragraphMarginLeft, delta);
}

/** {@link paragraphStyleAtLiveSelection} for one control, with word of its changes. */
export interface LiveParagraphs {
	/** The style now: the same object until the format changes. Undefined for no text element. */
	style(element: PptxElement | null | undefined): TextStyle | undefined;
	subscribe: LiveReading<PptxElement, TextStyle | undefined>['subscribe'];
}

export function createLiveParagraphs(): LiveParagraphs {
	followHeldParagraphs();
	const reading = createLiveReading(
		(element: PptxElement | undefined) => element && paragraphStyleAtLiveSelection(element),
		(style, element) => [element?.id, style, otherTargetsOf(style)],
	);
	return { style: (element) => reading.read(element ?? undefined), subscribe: reading.subscribe };
}

/** The parts of the Paragraph group's state that come from `style`; blank where it is mixed. */
export function paragraphHomeFormat(
	style: Partial<TextStyle> | undefined,
): Pick<ParagraphHomeInput, 'align' | 'lineSpacing' | 'columns' | 'textDirection'> {
	const styles = [style, ...otherTargetsOf(style)];
	const agree = (read: (style: Partial<TextStyle> | undefined) => unknown) =>
		new Set(styles.map(read)).size === 1;
	return {
		align: agree((one) => one?.align ?? 'left') ? paragraphHomeAlign(style?.align) : undefined,
		lineSpacing: agree((one) => one?.lineSpacingExactPt ?? `x${one?.lineSpacing ?? 1}`)
			? style?.lineSpacing
			: 'mixed',
		columns: style?.columnCount,
		textDirection: style?.textDirection,
	};
}
