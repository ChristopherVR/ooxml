/**
 * notes-utils.ts: what the rich speaker-notes editors of every binding share besides the DOM
 * helpers of `notes-editor`. The segment maths live in core (`editor/render/notes-segments`) and
 * are re-exported here; this module keeps the constants of the view and the cursor-to-paragraph
 * lookup, which reads the DOM.
 *
 * NOTE: `escapeHtml` is exported for sibling notes modules but intentionally not
 * re-exported through the notes barrel: the shared `export/print-document`
 * module already exports a symbol of the same name.
 */

import type { TextSegment } from 'ooxml-core/pptx';

export {
	INDENT_PX,
	MAX_INDENT_LEVEL,
	PX_TO_PT,
	createPlainNotesSegments,
	editPlainNotes,
	normalizeSegments,
	paragraphBreak,
	paragraphFields,
	paragraphMargin,
	paragraphsToSegments,
	parsePt,
	plainEditEnd,
	segmentsToParagraphs,
	segmentsToPlainText,
	withoutEquation,
	withoutParagraphFields,
} from 'ooxml-core/pptx/editor/render/notes-segments';
export type { NotesParagraph } from 'ooxml-core/pptx/editor/render/notes-segments';

/** Which editor surface is active. */
export type NotesEditorMode = 'rich' | 'plain';

/** Inline character-formatting commands handled via `document.execCommand`. */
export type NotesInlineCommand = 'bold' | 'italic' | 'underline' | 'strikeThrough';

export const DEBOUNCE_MS = 600;
export const EXPANDED_MAX_HEIGHT = 200;

export function escapeHtml(value: string): string {
	return value
		.replace(/&/gu, '&amp;')
		.replace(/</gu, '&lt;')
		.replace(/>/gu, '&gt;')
		.replace(/"/gu, '&quot;')
		.replace(/'/gu, '&#39;');
}

/* ------------------------------------------------------------------ */
/*  Current paragraph index from cursor position                       */
/* ------------------------------------------------------------------ */

export function getCurrentParagraphIndex(editorEl: HTMLElement, segments: TextSegment[]): number {
	const sel = window.getSelection();
	if (!sel || sel.rangeCount === 0) {
		return 0;
	}
	const range = sel.getRangeAt(0);
	// Each paragraph is a block of the editor.
	let block: Node | null = range.startContainer;
	while (block && block.parentNode !== editorEl) {
		block = block.parentNode;
	}
	if (block instanceof HTMLElement) {
		return Math.min(
			Array.prototype.indexOf.call(editorEl.children, block),
			segments.filter((segment) => segment.isParagraphBreak).length,
		);
	}

	let charOffset = 0;
	const walker = document.createTreeWalker(editorEl, NodeFilter.SHOW_TEXT);
	let node = walker.nextNode();
	while (node) {
		if (range.startContainer === node) {
			charOffset += range.startOffset;
			break;
		}
		charOffset += (node.textContent ?? '').length;
		node = walker.nextNode();
	}

	let paraIdx = 0;
	let pos = 0;
	for (const seg of segments) {
		if (seg.isParagraphBreak) {
			paraIdx++;
			pos++;
			continue;
		}
		const segLen = seg.text.length;
		if (pos + segLen > charOffset) {
			return paraIdx;
		}
		pos += segLen;
	}
	return paraIdx;
}
