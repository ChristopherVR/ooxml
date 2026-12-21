/**
 * Formatting while text is being typed.
 *
 * The inline text editors are uncontrolled: what is on screen reaches the model only when the edit
 * ends. A formatting command built from the model therefore carries the text from before the edit,
 * and writing it loses what was typed. {@link liveTextFormatPatch} makes the same change again
 * over the text in the open editor, on the selected characters when there are any, and shows the
 * result there. Every binding passes its formatting patches through it before it writes them.
 *
 * @module render/live-text-format
 */
import type { PptxElement, PptxElementWithText, TextSegment, TextStyle } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { INLINE_EDITOR_SELECTOR } from './context-menu-target';
import { placeCaretAtTextOffset } from './inline-caret-offset';
import { getInlineEditorSelectionResult } from './inline-editor-selection';
import { readListActivationSelection } from './inline-list-activation';
import { getActiveInlineListSelection } from './inline-list-controller';
import { buildInlineListStylePatch } from './inline-list-style';
import type { InlineTextEditSnapshot } from './inline-list-types';
import {
	activeInlineListParagraphs,
	editorTextLength,
	paragraphsInTextRange,
} from './inline-paragraph-range';
import { restoreSegmentSelection } from './inline-selection-utils';
import type { InlineTextSelection } from './inline-selection-utils';
import { readEditableText } from './inline-text-extract';
import { formatChangeOf, keepFormatChange } from './inspector/format-change';
import { formatChangeFromPatch } from './inspector/format-fan-out';
import { drawLiveText, noteLiveTextDrawn } from './live-text-session';
import { remapTextToSegments } from './remap-text';
import { remapParagraphIndents } from './remap-text-indents';
import { contentSegmentsInSelection } from './selection-format-state';
import type { ParagraphRange } from './text-style-scope';
import { isParagraphSeparatorSegment } from './text-segment-paragraph-break';
import { applyTextStyleUpdate } from './text-style-update';

/** What an open plain (not list) inline editor holds for the element being edited. */
interface LivePlainText {
	surface: HTMLElement;
	/** The element with the text on screen, its runs remapped as a commit would. */
	element: PptxElement & PptxElementWithText;
	text: string;
	/** Selected characters of `element.textSegments`; null for a bare caret or no selection. */
	selection: InlineTextSelection | null;
	/** Where the caret or selection starts in `text`, if it is in the editor. */
	caret: number | undefined;
	/** The paragraphs the caret or selection touches. */
	paragraphs: ParagraphRange | undefined;
}

/**
 * The range `start`..`end` of the editor's text as positions in `segments`. Counted in characters,
 * not through the rendered run indexes, which no longer match the runs once text was typed.
 */
export function selectionFromTextRange(
	segments: readonly TextSegment[],
	start: number,
	end: number,
): InlineTextSelection | null {
	let position = 0;
	let selection: InlineTextSelection | null = null;
	segments.forEach((segment, index) => {
		const from = position;
		position += editorTextLength(segment);
		const isText = position > from && segment.text !== '\n' && !segment.isParagraphBreak;
		if (!isText || end <= start || position <= start || from >= end) {
			return;
		}
		selection = {
			startSegIdx: selection?.startSegIdx ?? index,
			startOffset: selection?.startOffset ?? Math.max(0, start - from),
			endSegIdx: index,
			endOffset: Math.min(segment.text.length, end - from),
		};
	});
	return selection;
}

/**
 * The characters selected in the open plain editor, as positions in `segments`, its live runs;
 * undefined when no plain editor holds the selection.
 */
export function readLiveTextSelection(
	segments: readonly TextSegment[] | undefined,
): InlineTextSelection | null | undefined {
	const surface =
		typeof document === 'undefined'
			? null
			: document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	const range = surface && !getActiveInlineListSelection() && liveTextRange(surface);
	return range ? selectionFromTextRange(segments ?? [], range.start, range.end) : undefined;
}

/** The selection or caret in `surface`, in characters of its text. */
const liveTextRange = (surface: HTMLElement): { start: number; end: number } | undefined =>
	readListActivationSelection(surface, readEditableText(surface));

function readLivePlainText(element: PptxElement): LivePlainText | undefined {
	if (typeof document === 'undefined' || !hasTextProperties(element)) {
		return undefined;
	}
	const surface = document.querySelector<HTMLElement>(INLINE_EDITOR_SELECTOR);
	if (!surface || getActiveInlineListSelection()) {
		return undefined;
	}
	const text = readEditableText(surface);
	const textSegments = remapTextToSegments(text, element.textSegments, element.textStyle);
	const range = liveTextRange(surface);
	const { paragraphIndents } = element;
	return {
		surface,
		element: {
			...element,
			text,
			textSegments,
			...(paragraphIndents
				? {
						paragraphIndents: remapParagraphIndents(
							text,
							element.textSegments,
							paragraphIndents,
							textSegments,
						),
					}
				: {}),
		},
		text,
		selection: range ? selectionFromTextRange(textSegments, range.start, range.end) : null,
		caret: range?.start,
		paragraphs: range && paragraphsInTextRange(textSegments, range.start, range.end),
	};
}

/** Redraw the open editor with the formatted runs, keeping the selection or caret. */
function showFormattedText(
	{ surface, text, caret }: LivePlainText,
	element: PptxElement,
	selection: InlineTextSelection | null,
): void {
	if (!hasTextProperties(element)) {
		return;
	}
	drawLiveText(surface, element, text);
	noteLiveTextDrawn(surface, element);
	if (selection) {
		restoreSegmentSelection(
			surface,
			selection.startSegIdx,
			selection.startOffset,
			selection.endSegIdx,
			selection.endOffset,
		);
	} else if (caret !== undefined) {
		placeCaretAtTextOffset(surface, caret);
	}
}

/**
 * Show `element`, already changed over the live text, in its open plain editor. For a command that
 * rewrites the runs itself, such as Change Case, in a binding that does not redraw the editor.
 */
export function showLiveText(element: PptxElement, selection: InlineTextSelection | null): void {
	const live = readLivePlainText(element);
	if (live && hasTextProperties(element)) {
		showFormattedText({ ...live, text: element.text ?? live.text }, element, selection);
	}
}

/** The text-style change `patch` makes on `element`: as it was described, else what differs. */
export function textChangeOf(
	element: PptxElement,
	patch: Partial<PptxElement>,
): Partial<TextStyle> | undefined {
	return formatChangeOf(patch)?.textStyle ?? formatChangeFromPatch(element, patch)?.textStyle;
}

/**
 * `patch`, a formatting patch for `element`, made over the text being typed into it instead of the
 * text in the model. `snapshot` is the rich draft of an open list editor; the caller shows the
 * returned runs in it. With no editor open, or a patch that brings its own text or no text
 * formatting, `patch` comes back as it is.
 */
export function liveTextFormatPatch(
	element: PptxElement,
	patch: Partial<PptxElement>,
	snapshot?: InlineTextEditSnapshot,
): Partial<PptxElement> {
	if (
		!hasTextProperties(element) ||
		'text' in patch ||
		!('textStyle' in patch || 'textSegments' in patch)
	) {
		return patch;
	}
	const changes = textChangeOf(element, patch);
	if (!changes) {
		return patch;
	}
	let formatted: Partial<PptxElement> | undefined;
	if (snapshot) {
		const draft = { ...element, text: snapshot.text, textSegments: snapshot.textSegments };
		const selected = getInlineEditorSelectionResult(snapshot.textSegments);
		const runs = buildInlineListStylePatch(
			draft,
			changes,
			selected.kind === 'supported' ? selected.selection : null,
		);
		formatted = runs && { text: snapshot.text, ...runs };
	} else {
		const live = readLivePlainText(element);
		if (live) {
			const update = applyTextStyleUpdate(
				live.element,
				changes,
				live.selection,
				undefined,
				live.paragraphs,
			);
			formatted = { text: live.text, ...update.patch };
			showFormattedText(
				live,
				{ ...live.element, ...update.patch } as PptxElement,
				update.newSelection,
			);
		}
	}
	if (!formatted) {
		return patch;
	}
	const rest = { ...patch } as Record<string, unknown>;
	delete rest.textStyle;
	delete rest.textSegments;
	delete rest.paragraphIndents;
	return keepFormatChange(patch, { ...rest, ...formatted } as Partial<PptxElement>);
}

/** An open list editor's rich draft, as its binding exposes it. */
export interface LiveListSession {
	/** The current draft of the element, if its list editor is open. */
	read: () => InlineTextEditSnapshot | undefined;
	/** Show a formatted draft in the editor; false when it cannot take it. */
	format: (snapshot: InlineTextEditSnapshot) => boolean;
}

/**
 * {@link liveTextFormatPatch} with an open list editor's draft read and redrawn through `session`.
 * Undefined when that editor cannot take the change now, so nothing may be written.
 */
export function formatLiveText(
	element: PptxElement,
	patch: Partial<PptxElement>,
	session?: LiveListSession,
): Partial<PptxElement> | undefined {
	const draft = session?.read();
	const snapshot = draft?.elementId === element.id && draft.textSegments ? draft : undefined;
	const live = liveTextFormatPatch(element, patch, snapshot);
	if (!session || !snapshot || live === patch) {
		return live;
	}
	const textSegments = 'textSegments' in live ? live.textSegments : undefined;
	return textSegments && session.format({ ...snapshot, textSegments }) ? live : undefined;
}

/**
 * The text style of the paragraph that holds the caret or the start of the selection in the open
 * inline editor of `element`: the body's with what that paragraph declares. The body's own when
 * nothing is being edited. For reading only.
 */
export function paragraphStyleAtLiveSelection(element: PptxElement): TextStyle | undefined {
	if (!hasTextProperties(element)) {
		return undefined;
	}
	const { textStyle } = element;
	let segments: readonly TextSegment[] | undefined;
	let first: number | undefined;
	let indents = element.paragraphIndents;
	const list = getActiveInlineListSelection();
	if (list) {
		if (list.kind === 'supported' && list.snapshot.elementId === element.id) {
			segments = list.snapshot.textSegments;
			first =
				segments && activeInlineListParagraphs({ ...element, textSegments: [...segments] })?.first;
		}
	} else {
		const live = readLivePlainText(element);
		segments = live?.element.textSegments;
		first = live?.paragraphs?.first;
		indents = live?.element.paragraphIndents ?? indents;
	}
	if (!segments || first === undefined) {
		return textStyle;
	}
	const indent = indents?.[segments.slice(0, first).filter(isParagraphSeparatorSegment).length];
	const own = segments[first]?.paragraphProperties;
	return {
		...textStyle,
		...(indent ? { paragraphMarginLeft: indent.marginLeft, paragraphIndent: indent.indent } : {}),
		...own,
	};
}

/**
 * The change Increase or Decrease Indent makes, `delta` pixels from the indent of the paragraph
 * being edited. `shown` is the style to step from where `element` has no text of its own (a table).
 */
export function steppedParagraphIndent(
	element: PptxElement | null | undefined,
	delta: number,
	shown?: Partial<TextStyle>,
): Partial<TextStyle> {
	const current = (element && paragraphStyleAtLiveSelection(element)) ?? shown;
	return { paragraphMarginLeft: Math.max(0, (current?.paragraphMarginLeft ?? 0) + delta) };
}

/**
 * `element` as a formatting control should read it: while characters are selected in its open
 * inline editor, only those runs, with the first one's style as the text style. A toggle or a size
 * step starts from that. For reading only: never write what comes back.
 */
export function elementAtLiveSelection<E extends PptxElement>(element: E): E;
export function elementAtLiveSelection(element: PptxElement): PptxElement {
	if (typeof document === 'undefined' || !hasTextProperties(element)) {
		return element;
	}
	const list = getActiveInlineListSelection();
	let textSegments: readonly TextSegment[] | undefined;
	let selection: InlineTextSelection | null = null;
	if (list) {
		if (list.kind !== 'supported' || list.snapshot.elementId !== element.id) {
			return element;
		}
		textSegments = list.snapshot.textSegments;
		const selected = getInlineEditorSelectionResult(textSegments && [...textSegments]);
		selection = selected.kind === 'supported' ? selected.selection : null;
	} else {
		const live = readLivePlainText(element);
		textSegments = live?.element.textSegments;
		selection = live?.selection ?? null;
	}
	const selected = selection ? contentSegmentsInSelection(textSegments, selection) : [];
	return selected[0]
		? {
				...element,
				textStyle: { ...element.textStyle, ...selected[0].style },
				textSegments: selected,
			}
		: element;
}
