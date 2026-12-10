import { decorationRanges, fieldShadingRanges } from 'ooxml-core/docx/ui';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { EditorCore } from './editor-core';

/** A range Print Layout draws over the text: its box class, and the CSS part a host styles. */
export interface ShadedRange {
	from: number;
	to: number;
	className: string;
	part?: string;
	/** `block`: one box over the range's lines, edge to edge of their text area. */
	box?: 'block';
}

/**
 * The ranges Print Layout shades for `fieldShading`, computed again only when the document, the
 * option or (for `'selected'`) the selection changes, since the pages are drawn again on every
 * scroll.
 */
export function fieldShading(core: EditorCore): () => readonly ShadedRange[] {
	let last: { doc: ProseMirrorNode; key: string; ranges: ShadedRange[] } | undefined;
	return () => {
		const state = core.view?.state;
		const mode = core.fieldShading;
		if (!state || mode === 'never') return [];
		const { from, to } = state.selection;
		const key = mode === 'selected' ? `${mode}:${from}:${to}` : mode;
		if (last?.doc !== state.doc || last.key !== key)
			last = {
				doc: state.doc,
				key,
				ranges: fieldShadingRanges(state.doc, mode, { from, to }).map((range) => ({
					...range,
					className: 'dve-print-field-shading',
				})),
			};
		return last.ranges;
	};
}

/** The ranges of the host's `decorations`, computed again when the document or the list changes. */
export function decorationShading(core: EditorCore): () => readonly ShadedRange[] {
	let last:
		| { doc: ProseMirrorNode; decorations: EditorCore['decorations']; ranges: ShadedRange[] }
		| undefined;
	return () => {
		const doc = core.view?.state.doc;
		const { decorations } = core;
		if (!doc || !decorations.length) return [];
		if (last?.doc !== doc || last.decorations !== decorations)
			last = {
				doc,
				decorations,
				ranges: decorationRanges(doc, decorations).map(({ className, ...range }) => ({
					...range,
					className: `dve-print-decoration ${className}`,
					part: className,
				})),
			};
		return last.ranges;
	};
}
