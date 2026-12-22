/**
 * notes-utils.ts: framework-agnostic pure helpers for the rich speaker-notes
 * editor, shared by the React, Vue, and Angular bindings.
 *
 * Ported from React's `viewer/components/notes/notes-utils.ts`. Pure TypeScript
 * (no DOM, no framework imports beyond the core `TextSegment` model), so each
 * binding consumes one copy: paragraph/segment conversions, plain-text seeding,
 * normalisation, and the cursor->paragraph index lookup used by list/indent
 * toolbar actions.
 *
 * NOTE: `escapeHtml` is exported for sibling notes modules but intentionally not
 * re-exported through the notes barrel: the shared `export/print-document`
 * module already exports a symbol of the same name.
 */

import type { TextSegment, XmlObject } from 'ooxml-core/pptx';
import { editSegmentsText } from 'ooxml-core/pptx/editor/render/segments-text-edit';

/* ------------------------------------------------------------------ */
/*  Types                                                             */
/* ------------------------------------------------------------------ */

/** Paragraph metadata derived from segments. */
export interface NotesParagraph {
	segments: TextSegment[];
	bulletType: 'none' | 'bullet' | 'numbered';
	indentLevel: number;
}

/** Which editor surface is active. */
export type NotesEditorMode = 'rich' | 'plain';

/** Inline character-formatting commands handled via `document.execCommand`. */
export type NotesInlineCommand = 'bold' | 'italic' | 'underline' | 'strikeThrough';

/* ------------------------------------------------------------------ */
/*  Constants                                                         */
/* ------------------------------------------------------------------ */

export const DEBOUNCE_MS = 600;
export const EXPANDED_MAX_HEIGHT = 200;
export const PX_TO_PT = 0.75;
export const MAX_INDENT_LEVEL = 4;
export const INDENT_PX = 24;

/* ------------------------------------------------------------------ */
/*  Utility helpers                                                    */
/* ------------------------------------------------------------------ */

export function escapeHtml(value: string): string {
	return value
		.replace(/&/gu, '&amp;')
		.replace(/</gu, '&lt;')
		.replace(/>/gu, '&gt;')
		.replace(/"/gu, '&quot;')
		.replace(/'/gu, '&#39;');
}

/** A paragraph break. It spells its newline, as loaded ones do, so joined text matches the notes. */
export function paragraphBreak(): TextSegment {
	return { text: '\n', style: {}, isParagraphBreak: true };
}

export function createPlainNotesSegments(text: string): TextSegment[] {
	const lines = text.split('\n');
	const segments: TextSegment[] = [];
	lines.forEach((line, index) => {
		segments.push({ text: line, style: {} });
		if (index < lines.length - 1) {
			segments.push(paragraphBreak());
		}
	});
	if (segments.length === 0) {
		segments.push({ text: '', style: {} });
	}
	return segments;
}

export function segmentsToPlainText(segments: TextSegment[]): string {
	return segments.map((segment) => (segment.isParagraphBreak ? '\n' : segment.text)).join('');
}

/** What a paragraph's first segment says about the paragraph. */
const PARAGRAPH_FIELDS = [
	'tableParagraph',
	'bulletInfo',
	'paragraphLevel',
	'paragraphProperties',
	'endParaRunProperties',
] as const;

/** The paragraph fields of the segment that starts a paragraph. */
export function paragraphFields(segment: TextSegment | undefined): Partial<TextSegment> {
	const fields: Partial<TextSegment> = {};
	for (const key of PARAGRAPH_FIELDS) {
		if (segment?.[key] !== undefined) {
			Object.assign(fields, { [key]: segment[key] });
		}
	}
	return fields;
}

/** A segment without paragraph fields, for one that no longer starts its paragraph. */
export function withoutParagraphFields(segment: TextSegment): TextSegment {
	const run = { ...segment, style: { ...segment.style } };
	for (const key of PARAGRAPH_FIELDS) {
		delete run[key];
	}
	delete run.style.paragraphMarginLeft;
	return run;
}

/**
 * Drop empty runs and trailing breaks. An empty paragraph keeps its own fields on its break, and a
 * newline inside a run is a paragraph break, as it is when the notes are saved.
 */
export function normalizeSegments(segments: TextSegment[]): TextSegment[] {
	const cleaned: TextSegment[] = [];
	let empty: Partial<TextSegment> | undefined;
	let started = false;
	const push = (segment: TextSegment): void => {
		if (!segment.isParagraphBreak && segment.text.length === 0) {
			if (!started) {
				empty ??= paragraphFields(segment);
			}
			return;
		}
		cleaned.push(started ? segment : { ...empty, ...segment });
		started = !segment.isParagraphBreak;
		if (!started) {
			empty = undefined;
		}
	};
	for (const segment of segments) {
		if (segment.isParagraphBreak || segment.isLineBreak || !segment.text.includes('\n')) {
			push(segment);
			continue;
		}
		segment.text.split('\n').forEach((text, index) => {
			if (index > 0) {
				push(paragraphBreak());
			}
			push({ ...segment, text });
		});
	}
	while (cleaned.length > 0 && cleaned[cleaned.length - 1].isParagraphBreak) {
		cleaned.pop();
	}
	return cleaned.length > 0 ? cleaned : [{ ...empty, text: '', style: {} }];
}

/** The runs after the notes were edited as plain text: text that was not edited keeps its format. */
export function editPlainNotes(segments: TextSegment[], text: string): TextSegment[] {
	return normalizeSegments(editSegmentsText(segments, text));
}

export function parsePt(value: string | undefined): number | undefined {
	if (!value) {
		return undefined;
	}
	const numeric = Number.parseFloat(value);
	if (Number.isNaN(numeric) || !Number.isFinite(numeric)) {
		return undefined;
	}
	if (value.endsWith('px')) {
		return numeric * PX_TO_PT;
	}
	return numeric;
}

/* ------------------------------------------------------------------ */
/*  Paragraph helpers (split segments into paragraphs and back)       */
/* ------------------------------------------------------------------ */

const EMU_PER_PX = 9525;

/** The source `a:pPr` of the paragraph a segment starts. */
function sourceProperties(segment: TextSegment | undefined): XmlObject | undefined {
	const pPr = segment?.tableParagraph?.['a:pPr'];
	return pPr && typeof pPr === 'object' ? (pPr as XmlObject) : undefined;
}

/** A paragraph's left indent in CSS pixels: the one set in the editor, else the file's own. */
export function paragraphMargin(segment: TextSegment | undefined): number | undefined {
	const authored = Number(sourceProperties(segment)?.['@_marL'] ?? Number.NaN);
	return (
		segment?.style.paragraphMarginLeft ??
		(Number.isFinite(authored) ? authored / EMU_PER_PX : undefined)
	);
}

function bulletTypeOf(segment: TextSegment | undefined): NotesParagraph['bulletType'] {
	const bullet = segment?.bulletInfo;
	const source = bullet ? undefined : sourceProperties(segment);
	if (bullet?.char || source?.['a:buChar'] !== undefined || source?.['a:buBlip'] !== undefined) {
		return 'bullet';
	}
	return bullet?.autoNumType || source?.['a:buAutoNum'] !== undefined ? 'numbered' : 'none';
}

function indentLevelOf(segment: TextSegment | undefined): number {
	const level = Math.round((paragraphMargin(segment) ?? 0) / INDENT_PX);
	return Math.min(MAX_INDENT_LEVEL, Math.max(0, level));
}

/** @param carrier The segment that holds the paragraph's fields: its first run, or its break. */
function buildParagraph(segments: TextSegment[], carrier: TextSegment | undefined): NotesParagraph {
	return {
		segments:
			segments.length > 0 ? segments : [{ ...paragraphFields(carrier), text: '', style: {} }],
		bulletType: bulletTypeOf(carrier),
		indentLevel: indentLevelOf(carrier),
	};
}

export function segmentsToParagraphs(segments: TextSegment[]): NotesParagraph[] {
	const normalized = normalizeSegments(segments);
	const paragraphs: NotesParagraph[] = [];
	let current: TextSegment[] = [];

	for (const seg of normalized) {
		if (seg.isParagraphBreak) {
			paragraphs.push(buildParagraph(current, current[0] ?? seg));
			current = [];
		} else {
			current.push(seg);
		}
	}
	if (current.length > 0) {
		paragraphs.push(buildParagraph(current, current[0]));
	}
	if (paragraphs.length === 0) {
		paragraphs.push({
			segments: [{ text: '', style: {} }],
			bulletType: 'none',
			indentLevel: 0,
		});
	}
	return paragraphs;
}

/**
 * The segments of `paragraphs`. A bullet or indent is written only where it differs from what the
 * paragraph's first segment already says, so an untouched paragraph keeps its own.
 */
export function paragraphsToSegments(paragraphs: NotesParagraph[]): TextSegment[] {
	const result: TextSegment[] = [];
	let numbered = 0;

	paragraphs.forEach((para, index) => {
		numbered = para.bulletType === 'numbered' ? numbered + 1 : 0;
		const [first] = para.segments;
		const indented = indentLevelOf(first) !== para.indentLevel;
		const relisted = bulletTypeOf(first) !== para.bulletType;
		para.segments.forEach((segment, position) => {
			const updated: TextSegment = { ...segment, style: { ...segment.style } };
			if (indented) {
				updated.style.paragraphMarginLeft = para.indentLevel * INDENT_PX;
			}
			if (position === 0 && relisted) {
				updated.bulletInfo =
					para.bulletType === 'bullet'
						? { char: '•' }
						: para.bulletType === 'numbered'
							? { autoNumType: 'arabicPeriod', paragraphIndex: numbered - 1 }
							: { none: true };
			}
			result.push(updated);
		});
		if (index < paragraphs.length - 1) {
			result.push(paragraphBreak());
		}
	});

	return result;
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
