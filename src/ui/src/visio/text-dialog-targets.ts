import type { VisioEdit, VisioPage, VisioShape } from 'ooxml-core/visio';
import {
	splitVisioCharacterPatch,
	visioCaretShape,
	visioTextDialogValues,
	visioTextRangeDialogValues,
	visioTextRangeEdits,
	type VisioFormattedSpan,
	type VisioTextDialogPatch,
	type VisioTextDialogValues,
} from 'ooxml-core/visio/ui';
import type { ViewerController } from './controller';
import { editedTextPart, editedTextSelection } from './edited-text-part';
import type { InlineTextSelection, ViewerInlineText } from './viewer-inline-text';
import type { TextDialogScope } from './viewer-text-dialog';

/**
 * What the Text and Language dialogs change: the selected shapes, or, while text is edited on a
 * shape, the characters selected in the editor and the paragraphs they or the insertion point are
 * in.
 */
export class TextDialogTargets {
	#taken:
		| { page: VisioPage; shapes: VisioShape[]; generation: number; at?: InlineTextSelection }
		| undefined;
	constructor(
		private readonly controller: ViewerController,
		private readonly text: () => ViewerInlineText | undefined,
	) {}
	get shapes(): readonly VisioShape[] {
		return this.#taken?.shapes ?? [];
	}
	/** Whether the drawing changed since the target was taken. */
	get stale(): boolean {
		return !!this.#taken && this.#taken.generation !== this.controller.documentGeneration;
	}
	get scope(): TextDialogScope {
		const at = this.#taken?.at;
		return !at ? 'shapes' : at.end > at.start ? 'characters' : 'paragraph';
	}
	/** Take the target and read its values; throws when text typed so far cannot be stored. */
	take(page: VisioPage, shapes: VisioShape[]): VisioTextDialogValues {
		const at = editedTextSelection(this.text(), shapes);
		const part = at && editedTextPart(this.text(), page, shapes[0]!, at);
		this.#taken = {
			page,
			shapes,
			generation: this.controller.documentGeneration,
			...(at && { at }),
		};
		return part
			? part.start === part.end
				? visioTextDialogValues(visioCaretShape(part.shape, part.start, this.text()?.caretFormat))
				: visioTextRangeDialogValues(part.shape, part.start, part.end)
			: visioTextDialogValues(shapes.at(-1)!);
	}
	/**
	 * At a collapsed insertion point, split out character properties so they format the text typed
	 * next instead of overwriting the whole shape's existing characters.
	 */
	splitCaretPatch(patch: VisioTextDialogPatch): {
		caret?: VisioFormattedSpan['patch'];
		rest: VisioTextDialogPatch;
	} {
		const at = this.#taken?.at;
		if (!at || at.end > at.start) return { rest: patch };
		const { character, rest } = splitVisioCharacterPatch(patch);
		return Object.keys(character).length ? { caret: character, rest } : { rest };
	}
	/** The edits that apply `patch`, or `undefined` when the target is gone. */
	edits(patch: VisioTextDialogPatch): VisioEdit[] | undefined {
		const taken = this.#taken;
		if (!taken || this.stale) return undefined;
		const { page, shapes, at } = taken;
		if (!at)
			return shapes.map((shape) => ({
				type: 'format-text' as const,
				pageId: page.id,
				shapeId: shape.id,
				...patch,
			}));
		const part = editedTextPart(this.text(), page, shapes[0]!, at);
		// What was typed and its format are one edit, and one undo step.
		return (
			part && [
				...(part.typed ?? []),
				...visioTextRangeEdits(page.id, part.shape, part.start, part.end, patch),
			]
		);
	}
}
