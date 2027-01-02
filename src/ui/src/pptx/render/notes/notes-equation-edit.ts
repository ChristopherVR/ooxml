/**
 * Equations of the speaker notes that are changed, added or pasted in the rich notes field. The
 * equation dialog belongs to the binding, which hears of it through an event of the field: a double
 * click on an equation or F2 next to it asks for that one, Alt+= for a new one at the caret. What
 * the dialog answers goes into the notes, as one edit.
 *
 * @module render/notes/notes-equation-edit
 */
import { convertLatexToOmml, convertOmmlToLatex } from 'ooxml-core/math';
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
import { drawingFormatOf, withDrawingFormat } from 'ooxml-core/pptx';

import { clipboardMath } from '../../../files/clipboard-math';
import { htmlToPasteSegments } from '../html-text-paste';
import { isEquationOnlyText } from '../text-run-meta';
import { type NotesEquationRequest, REQUEST_EVENT } from './notes-equation-dialog';
import { parseSegmentsFromRichEditor, shownEquation } from './notes-html';
import {
	LOCKED,
	type NotesPlace,
	insertSegments,
	notesPlace,
	placeIn,
	pointIn,
} from './notes-place';
import { segmentsToPlainText } from './notes-utils';
import { rememberedEquation } from './pasted-equations';

type Omml = Record<string, unknown>;

/** Whether `omml` is what the dialog makes of `equation` when nothing is changed in it. */
function isUnchanged(equation: Omml, omml: Omml): boolean {
	const latex = convertOmmlToLatex(equation).trim();
	return latex !== '' && JSON.stringify(convertLatexToOmml(latex)) === JSON.stringify(omml);
}

/**
 * `segments` with `omml` in the place of the equation at `index`: in the text if that was, and with
 * its size, colour and font. The dialog has no way to show everything an equation can hold, so one
 * that was not changed there stays as it is.
 */
export function replaceEquation(
	segments: readonly TextSegment[],
	omml: Omml,
	index = segments.findIndex(({ equationXml }) => equationXml),
): TextSegment[] {
	const display = omml['m:oMathPara'] as Omml | undefined;
	return segments.map((segment, at) => {
		if (at !== index) return segment;
		const before = segment.equationXml as Omml | undefined;
		if (before && isUnchanged(before, omml)) return segment;
		// The source markup is what a save writes, so it goes with the equation it was of.
		const { equationSourceXml: _source, ...rest } = segment;
		const isInText = !segment.equationXml?.['m:oMathPara'] && !isEquationOnlyText(segments);
		const math = isInText ? display?.['m:oMath'] : undefined;
		const equationXml = (math ? { 'm:oMath': math } : omml) as Omml;
		const format = before && drawingFormatOf(before);
		return {
			...rest,
			equationXml: format ? withDrawingFormat(equationXml, format) : equationXml,
		} as TextSegment;
	});
}

/** `omml` as an equation in the text. */
const inText = (omml: Omml): TextSegment =>
	replaceEquation(
		[
			{ text: '[Equation]', style: {}, equationXml: {} },
			{ text: 'x', style: {} },
		],
		omml,
		0,
	)[0]!;

/** The notes that a field shows, for the edits below. */
export interface EquationNotes {
	segments(): TextSegment[];
	slideId(): string | undefined;
	/** Take over what the field holds now. */
	read(): void;
	/** Change the notes and show them. */
	replace(segments: TextSegment[]): void;
	/** Commit what the field holds. */
	commit(): void;
}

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

/**
 * The equation that the selection has to do with: that is all of it (`only`), or else is in it or
 * beside the caret.
 */
function equationAtCaret(field: HTMLElement, only: boolean): HTMLElement | undefined {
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
		const parent = piece.parentNode!;
		const at = Array.prototype.indexOf.call(parent.childNodes, piece);
		const { startContainer, startOffset, endContainer, endOffset, collapsed } = selected;
		if (collapsed) {
			if (only) return false;
			return selected.comparePoint(parent, at) >= 0
				? isNextTo([startContainer, startOffset], [parent, at])
				: isNextTo([parent, at + 1], [startContainer, startOffset]);
		}
		if (!selected.intersectsNode(piece)) return false;
		return (
			!only ||
			(isNextTo([startContainer, startOffset], [parent, at]) &&
				isNextTo([parent, at + 1], [endContainer, endOffset]))
		);
	})?.piece;
}

/** Watch a rich notes field for everything above. Once for each field. */
export function watchNotesEquations(field: HTMLElement, notes: EquationNotes): void {
	const ask = (request: NotesEquationRequest): void => {
		field.dispatchEvent(
			new CustomEvent(REQUEST_EVENT, {
				bubbles: true,
				composed: true,
				cancelable: true,
				detail: request,
			}),
		);
	};
	const textNow = (): string => segmentsToPlainText(notes.segments());

	const select = (from: [Node, number], to = from): void => {
		field.focus({ preventScroll: true });
		selectionOf(field)?.setBaseAndExtent(...from, ...to);
	};

	/** Show `segments` with the caret at `offset`, as one edit. */
	const show = (segments: TextSegment[], offset: number): void => {
		notes.replace(segments);
		select(pointIn(field, notes.segments(), offset));
		notes.commit();
	};

	/** Put `inserted` where the reader was, also when the notes have changed since. */
	const insert = (place: NotesPlace, inserted: TextSegment[]): void => {
		notes.read();
		const { segments, end } = insertSegments(notes.segments(), placeIn(place, textNow()), inserted);
		show(segments, end);
	};

	/** The selection, for after the dialog, and how to come back to it. */
	const leave = (): { place: NotesPlace; back(): void } | undefined => {
		const range = selectionIn(field)?.cloneRange();
		if (!range) return undefined;
		notes.read();
		const place = notesPlace(field, range, textNow());
		const { firstChild } = field;
		const back = (): void => {
			if (!field.isConnected) return;
			const { startContainer, startOffset, endContainer, endOffset } = range;
			if (field.firstChild === firstChild) {
				select([startContainer, startOffset], [endContainer, endOffset]);
				return;
			}
			// Filled again meanwhile.
			select(pointIn(field, notes.segments(), placeIn(place, textNow()).end));
		};
		return { place, back };
	};

	const change = (piece: HTMLElement): void => {
		const parent = piece.parentNode!;
		const at = Array.prototype.indexOf.call(parent.childNodes, piece);
		select([parent, at + 1]);
		const left = leave();
		const shown = shownEquations(field);
		const ordinal = shown.findIndex((each) => each.piece === piece);
		const equation = shown[ordinal]?.equation;
		if (!left || !equation) return;
		const wanted = key(equation);
		/** Equations can be equal: it is the one with as many of them before it. */
		const before = shown.slice(0, ordinal).filter((each) => key(each.equation) === wanted).length;
		const { place, back } = left;
		place.start = place.end - equation.text.length;
		const slide = notes.slideId();
		ask({
			omml: equation.equationXml as Omml,
			closed: back,
			apply: (omml) => {
				if (notes.slideId() !== slide) return false;
				notes.read();
				const segments = notes.segments();
				const offsets: number[] = [];
				let length = 0;
				for (const { text } of segments) offsets.push((length += text.length));
				const equal = segments.flatMap((segment, index) =>
					segment.equationXml && key(segment) === wanted ? [index] : [],
				);
				const { end } = placeIn(place, textNow());
				// Someone else changed it meanwhile: the answer is for the one that is there now.
				const there = offsets.findIndex(
					(offset, index) => offset === end && segments[index]!.equationXml,
				);
				const index = equal[before] ?? equal.at(-1) ?? there;
				if (index >= 0) show(replaceEquation(segments, omml, index), offsets[index]!);
				else insert({ ...place, start: place.end }, [inText(omml)]);
				return true;
			},
		});
	};

	const add = (): void => {
		const left = leave();
		if (!left) return;
		const slide = notes.slideId();
		ask({
			closed: left.back,
			apply: (omml) => {
				if (notes.slideId() !== slide) return false;
				insert(left.place, [inText(omml)]);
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
		const piece = equationAtCaret(field, isNew);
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
		if (!data || event.defaultPrevented || !isEditable(field)) return;
		const html = data.getData('text/html');
		// A piece of the notes names its equations, and they come back as they were.
		const names = Array.from(html.matchAll(/\sdata-run="([\d:-]{1,64})"/gu), ([, name]) => name);
		if (!textOnly && names.some((name) => rememberedEquation(name))) {
			const here = leave();
			if (!here) return;
			event.preventDefault();
			insert(here.place, copiedSegments(field, html));
			return;
		}
		const read = clipboardMath(data, html, data.getData('text/plain'), textOnly);
		const left = read && leave();
		if (!left) return;
		event.preventDefault();
		const slide = notes.slideId();
		void read.then(({ html: markup, math, text }) => {
			// Never into the notes of another slide.
			if (notes.slideId() !== slide || !field.isConnected) return;
			const segments = math && pastedSegments(markup, math);
			if (segments) insert(left.place, segments);
			else if (text) insert(left.place, [{ text, style: {} }]);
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

/** What `html`, a piece of a notes field, shows; runs of `field` are the ones they were. */
function copiedSegments(field: HTMLElement, html: string): TextSegment[] {
	const fragment = /<!--StartFragment-->([^]*)<!--EndFragment-->/u.exec(html)?.[1] ?? html;
	// A document of its own, in which nothing loads or runs.
	const { body } = new DOMParser().parseFromString(fragment, 'text/html');
	return parseSegmentsFromRichEditor(body, field, notesStyle);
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
