// What the editor shades for Word's Field shading option, and the ranges a host decorates by the
// targets `reveal()` takes. Display only: nothing here reaches the document. DOM-free.
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { editorFields } from './editor-fields';
import { revealRange, type DocxRevealTarget } from './reveal-range';

/** Word's Field shading option (Options, Advanced): never, when selected, or always. */
export type DocxFieldShading = 'never' | 'selected' | 'always';

/** A class a host gives the text of one target, named as `reveal()` names it. */
export interface DocxDecoration {
	target: DocxRevealTarget;
	className: string;
	/**
	 * `inline` (default): one box per line, from its first character to its last. `block`: one box
	 * over all the target's lines, from the left to the right edge of their text area.
	 */
	box?: 'inline' | 'block';
}

/**
 * The fields `mode` shades, each from its `begin` to its `end` (a simple field over its result).
 * A nested field is shaded with the field holding it. `selected` keeps the fields the selection
 * `from..to` overlaps, or holds the caret of.
 */
export function fieldShadingRanges(
	doc: ProseMirrorNode,
	mode: DocxFieldShading,
	selection: { from: number; to: number },
): { from: number; to: number }[] {
	if (mode !== 'always' && mode !== 'selected') return [];
	const { from, to } = selection;
	return editorFields(doc)
		.filter((field) => field.parent === undefined)
		.filter(
			(field) =>
				mode === 'always' ||
				(from === to ? field.from < from && from < field.to : field.from < to && from < field.to),
		)
		.map((field) => ({ from: field.from, to: field.to }));
}

/**
 * The range and class of each decoration whose target the document still holds, in order, with
 * `box: 'block'` when it asks for one.
 */
export function decorationRanges(
	doc: ProseMirrorNode,
	decorations: readonly DocxDecoration[],
): { from: number; to: number; className: string; box?: 'block' }[] {
	// A host's list is checked here, since it is read on every draw: an entry or a target that is
	// not an object is skipped rather than thrown on (`'paragraphId' in 'text'` throws).
	return decorations.flatMap((decoration) => {
		if (!decoration || typeof decoration !== 'object') return [];
		const { target, className, box } = decoration;
		const name = typeof className === 'string' ? className.trim() : '';
		const range =
			name && target && typeof target === 'object' ? revealRange(doc, target) : undefined;
		if (!range || range.from >= range.to) return [];
		return [{ ...range, className: name, ...(box === 'block' ? { box } : {}) }];
	});
}
