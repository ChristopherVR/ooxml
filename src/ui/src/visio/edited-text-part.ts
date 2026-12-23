import type { VisioEdit, VisioPage, VisioShape } from 'ooxml-core/visio';
import { visioDraftShape } from 'ooxml-core/visio/ui';
import type { InlineTextSelection, ViewerInlineText } from './viewer-inline-text';

/** The selected part of the text being edited on a shape, as a command that formats it needs it. */
export interface EditedTextPart {
	/** The shape with what was typed so far. */
	shape: VisioShape;
	start: number;
	end: number;
	/** The edit that stores what was typed; it goes first, in the same transaction. */
	typed?: VisioEdit;
}

/** Where the on-shape editor has its selection, when it is open on the one shape of `shapes`. */
export function editedTextSelection(
	text: ViewerInlineText | undefined,
	shapes: readonly VisioShape[],
): InlineTextSelection | undefined {
	const at = text?.selection;
	return at && shapes.length === 1 && shapes[0]!.id === at.shapeId ? at : undefined;
}

/**
 * The part a command formats. `at` is the selection the command was given for: it still counts when
 * the editor closed since and nothing typed was waiting, otherwise there is no part left to format.
 */
export function editedTextPart(
	text: ViewerInlineText | undefined,
	page: VisioPage,
	stored: VisioShape,
	at: InlineTextSelection,
): EditedTextPart | undefined {
	const now = text?.selection;
	if (!text || now?.shapeId !== stored.id)
		return at.saved ? { shape: stored, start: at.start, end: at.end } : undefined;
	const typed = text.takeDraft(page);
	const { start, end } = text.selection ?? now;
	return typed
		? { shape: visioDraftShape(stored, typed, text.input.value), start, end, typed }
		: { shape: stored, start, end };
}
