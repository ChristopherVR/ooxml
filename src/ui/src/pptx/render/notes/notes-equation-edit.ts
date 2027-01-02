/**
 * Equations of the speaker notes that are changed, added or pasted in the rich notes field. The
 * equation dialog belongs to the binding, which hears of it through an event of the field: a double
 * click on an equation or F2 next to it asks for that one, Alt+= for a new one at the caret. What
 * the dialog answers goes into the notes, as one edit.
 *
 * @module render/notes/notes-equation-edit
 */
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';

import { clipboardMath } from '../../../files/clipboard-math';
import { htmlToPasteSegments } from '../html-text-paste';
import { isEquationOnlyText } from '../text-run-meta';
import { segmentsToEditorHtml, shownEquation } from './notes-html';
import { rememberEquations, rememberedEquation } from './pasted-equations';

type Omml = Record<string, unknown>;

/** The equation that the dialog is to show, and where its answer goes. */
export interface NotesEquationRequest {
	/** The equation to change; absent for a new one. */
	omml?: Omml;
	/** False when the equation, or the slide whose notes had it, is gone by now. */
	apply(omml: Omml): boolean;
}

const REQUEST_EVENT = 'pptx-notes-equation';

/**
 * The equation dialog of a viewer, as far as it serves the notes. `submit` comes first when the
 * dialog is answered; without a request of the notes the answer is for the slide.
 */
export class NotesEquationDialog {
	#request: NotesEquationRequest | undefined;
	#asked: Element | undefined;

	/** Listen on the viewer's root; `open` shows the dialog. Returns the end of that. */
	attach(root: EventTarget, open: (omml: Omml | undefined) => void): () => void {
		const onRequest = (event: Event): void => {
			event.stopPropagation();
			this.clear();
			this.#request = (event as CustomEvent<NotesEquationRequest>).detail;
			// The Notes Page covers the viewer, and its stylesheet lets the dialog above it.
			this.#asked = event.target instanceof Element ? event.target : undefined;
			this.#asked?.setAttribute('data-under-dialog', '');
			open(this.#request.omml);
		};
		root.addEventListener(REQUEST_EVENT, onRequest);
		return () => root.removeEventListener(REQUEST_EVENT, onRequest);
	}

	/** Whether the answer was for the notes. */
	submit(omml: Omml): boolean {
		const request = this.#request;
		this.clear();
		request?.apply(omml);
		return request !== undefined;
	}

	/** The dialog was closed, or opened for the slide. */
	clear(): void {
		this.#request = undefined;
		this.#asked?.removeAttribute('data-under-dialog');
		this.#asked = undefined;
	}
}

/** `segments` with `omml` in the place of the equation at `index`: in the text if that was. */
export function replaceEquation(
	segments: readonly TextSegment[],
	omml: Omml,
	index = segments.findIndex(({ equationXml }) => equationXml),
): TextSegment[] {
	const display = omml['m:oMathPara'] as Omml | undefined;
	return segments.map((segment, at) => {
		if (at !== index) return segment;
		// The source markup is what a save writes, so it goes with the equation it was of.
		const { equationSourceXml: _source, ...rest } = segment;
		const isInText = !segment.equationXml?.['m:oMathPara'] && !isEquationOnlyText(segments);
		const math = isInText ? display?.['m:oMath'] : undefined;
		return { ...rest, equationXml: (math ? { 'm:oMath': math } : omml) as Omml } as TextSegment;
	});
}

/** The notes that a field shows, for the edits below. */
export interface EquationNotes {
	segments(): TextSegment[];
	slideId(): string | undefined;
	/** Take over what the field holds now. */
	read(): void;
	/** Change the notes, show them and commit that. */
	replace(segments: TextSegment[]): void;
	/** Commit what the field holds. */
	commit(): void;
}

const LOCKED = '[contenteditable="false"]';
const isEditable = (field: HTMLElement): boolean =>
	field.getAttribute('contenteditable') !== 'false' && field.hasAttribute('contenteditable');

const key = (segment: TextSegment): string => JSON.stringify(segment.equationXml);

/** The equations a field shows, in order. */
function shownEquations(field: HTMLElement): { piece: HTMLElement; equation: TextSegment }[] {
	return Array.from(field.querySelectorAll<HTMLElement>(LOCKED)).flatMap((piece) => {
		const equation = shownEquation(field, piece);
		return equation ? [{ piece, equation }] : [];
	});
}

/** A browser that tells the selection inside a shadow root does so there. */
const selectionOf = (field: HTMLElement): Selection | null =>
	(field.getRootNode() as Document).getSelection?.() ?? field.ownerDocument.getSelection();

function selectionIn(field: HTMLElement): Range | undefined {
	const selection = selectionOf(field);
	const range = selection?.rangeCount ? selection.getRangeAt(0) : undefined;
	return range && field.contains(range.commonAncestorContainer) ? range : undefined;
}

/** The equation that is selected, or has the caret at one of its sides. */
function equationAtCaret(field: HTMLElement): HTMLElement | undefined {
	const selected = selectionIn(field);
	if (!selected) return undefined;
	const gap = field.ownerDocument.createRange();
	/** Whether nothing stands between two places of one line. */
	const isNextTo = (from: [Node, number], to: [Node, number]): boolean => {
		gap.setStart(...from);
		gap.setEnd(...to);
		return gap.toString() === '' && gap.cloneContents().querySelector('div, br') === null;
	};
	return shownEquations(field).find(({ piece }) => {
		if (!selected.collapsed) return selected.intersectsNode(piece);
		const parent = piece.parentNode!;
		const at = Array.prototype.indexOf.call(parent.childNodes, piece);
		const { startContainer: node, startOffset: offset } = selected;
		return selected.comparePoint(parent, at) >= 0
			? isNextTo([node, offset], [parent, at])
			: isNextTo([parent, at + 1], [node, offset]);
	})?.piece;
}

/** Put `segments` in the field at `place`, as the person typing could. */
function insertAt(field: HTMLElement, place: Range, segments: TextSegment[]): void {
	const doc = field.ownerDocument;
	const token = crypto.getRandomValues(new Uint32Array(2)).join('-');
	rememberEquations(token, segments);
	const holder = doc.createElement('div');
	// The serialiser escapes text and allow-lists links and CSS values.
	holder.innerHTML = segmentsToEditorHtml(segments, token);
	const [line] = holder.children;
	const html = holder.children.length === 1 ? line!.innerHTML : holder.innerHTML;
	field.focus({ preventScroll: true });
	const { startContainer, startOffset, endContainer, endOffset } = place;
	selectionOf(field)?.setBaseAndExtent(startContainer, startOffset, endContainer, endOffset);
	if (selectionIn(field) && doc.execCommand?.('insertHTML', false, html)) return;
	place.deleteContents();
	const content = doc.createRange().createContextualFragment(html);
	const last = content.lastChild;
	place.insertNode(content);
	if (last) place.setStartAfter(last);
	place.collapse(true);
	field.dispatchEvent(new Event('input', { bubbles: true }));
}

/** Watch a rich notes field for everything above. Once for each field. */
export function watchNotesEquations(field: HTMLElement, notes: EquationNotes): void {
	const ask = (request: NotesEquationRequest): void => {
		field.dispatchEvent(
			new CustomEvent(REQUEST_EVENT, { bubbles: true, composed: true, detail: request }),
		);
	};

	const change = (piece: HTMLElement): void => {
		notes.read();
		const shown = shownEquations(field);
		const at = shown.findIndex((each) => each.piece === piece);
		const equation = shown[at]?.equation;
		if (!equation) return;
		const wanted = key(equation);
		/** Equations can be equal: it is the one with as many of them before it. */
		const before = shown.slice(0, at).filter((each) => key(each.equation) === wanted).length;
		const slide = notes.slideId();
		ask({
			omml: equation.equationXml as Omml,
			apply: (omml) => {
				if (notes.slideId() !== slide) return false;
				notes.read();
				const segments = notes.segments();
				const equal = segments.flatMap((segment, index) =>
					segment.equationXml && key(segment) === wanted ? [index] : [],
				);
				const index = equal[before] ?? equal.at(-1);
				if (index === undefined) return false;
				notes.replace(replaceEquation(segments, omml, index));
				field.focus({ preventScroll: true });
				return true;
			},
		});
	};

	const add = (): void => {
		const place = selectionIn(field)?.cloneRange();
		if (!place) return;
		const slide = notes.slideId();
		const { firstChild } = field;
		ask({
			apply: (omml) => {
				if (notes.slideId() !== slide) return false;
				// Filled again meanwhile, the field no longer has that place: the end is left.
				if (field.firstChild !== firstChild) {
					place.selectNodeContents(field.lastElementChild ?? field);
					place.collapse(false);
				}
				const [inline] = replaceEquation(
					[
						{ text: '[Equation]', style: {}, equationXml: {} },
						{ text: 'x', style: {} },
					],
					omml,
					0,
				);
				insertAt(field, place, [inline!]);
				notes.commit();
				return true;
			},
		});
	};

	field.addEventListener('dblclick', (event) => {
		const piece = (event.target as Element | null)?.closest<HTMLElement>(LOCKED);
		if (!piece || !isEditable(field) || !shownEquation(field, piece)) return;
		event.preventDefault();
		change(piece);
	});

	let isTextOnly = false;
	field.addEventListener('keydown', (event) => {
		const isCommand = event.ctrlKey || event.metaKey;
		isTextOnly = isCommand && event.shiftKey && event.key.toLowerCase() === 'v';
		if (event.isComposing || isCommand || !isEditable(field)) return;
		// Option and = type another sign on a Mac.
		const isNew = event.altKey && (event.key === '=' || event.key === '\u2260');
		if (!isNew && (event.key !== 'F2' || event.altKey || event.shiftKey)) return;
		const piece = equationAtCaret(field);
		if (!piece && !isNew) return;
		event.preventDefault();
		event.stopPropagation();
		if (piece) change(piece);
		else add();
	});

	field.addEventListener('paste', (event) => {
		const textOnly = isTextOnly;
		isTextOnly = false;
		const { clipboardData: data } = event;
		const place = selectionIn(field)?.cloneRange();
		if (!data || !place || event.defaultPrevented || !isEditable(field)) return;
		const html = data.getData('text/html');
		// A piece of the notes names its equations, and they come back as they were.
		for (const [, name] of html.matchAll(/\sdata-run="([\d:-]{1,64})"/gu))
			if (rememberedEquation(name)) return;
		const read = clipboardMath(data, html, data.getData('text/plain'), textOnly);
		if (!read) return;
		event.preventDefault();
		const slide = notes.slideId();
		const { firstChild } = field;
		void read.then((content) => {
			// Never into other notes, or to a place that is no longer there.
			if (notes.slideId() !== slide || !field.isConnected || field.firstChild !== firstChild)
				return;
			const segments = content.math && pastedSegments(content.html, content.math);
			if (segments) insertAt(field, place, segments);
			else if (content.text) insertAt(field, place, [{ text: content.text, style: {} }]);
		});
	});
}

/** The look of pasted notes: what the notes field has buttons for. */
function notesStyle({ bold, italic, underline, strikethrough, hyperlink }: TextStyle): TextStyle {
	return {
		...(bold && { bold }),
		...(italic && { italic }),
		...(underline && { underline }),
		...(strikethrough && { strikethrough }),
		...(hyperlink && { hyperlink }),
	};
}

const pastedSegments = (
	html: string,
	math: NonNullable<Parameters<typeof htmlToPasteSegments>[6]>,
): TextSegment[] | undefined =>
	htmlToPasteSegments(
		html,
		{},
		'keep-source-formatting',
		undefined,
		'inline',
		undefined,
		math,
	)?.segments.map((segment) => ({ ...segment, style: notesStyle(segment.style) }));
