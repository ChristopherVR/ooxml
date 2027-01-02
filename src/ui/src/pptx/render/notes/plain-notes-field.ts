/**
 * The notes of a plain notes field, where an equation is only the characters `[Equation]`. The field
 * has its own undo and clipboard, and both bring back no more than characters: what the field has
 * shown since it was filled, and what was copied in it, say which of them are an equation. The same
 * characters typed by the reader are text.
 *
 * @module render/notes/plain-notes-field
 */
import type { TextSegment } from 'ooxml-core/pptx';
import { plainEquation } from 'ooxml-core/pptx';

import { commonPrefixLength, commonSuffixLength } from '../collaboration-text-merge';
import { insertSegments, segmentsAt } from './notes-place';
import { editPlainNotes, plainEditEnd, segmentsToPlainText } from './notes-utils';

/** How many steps back an equation can still be found; the oldest are forgotten first. */
const MAX_STATES = 100;

/** What the field showed once. */
interface Shown {
	text: string;
	segments: TextSegment[];
	/** Where it was typed, when it was: a browser undoes what is typed right after it with it. */
	caret?: number | undefined;
}

/** A piece copied in the field, with its equations. */
interface Copied {
	text: string;
	segments: TextSegment[];
	slideId: string | undefined;
}

/** An edit that the field is about to make or has made. */
interface PlainNotes {
	segments(): TextSegment[];
	slideId(): string | undefined;
}

/** How many characters differ between `a` and `b` when one piece of text was replaced. */
function difference(a: string, b: string): number {
	const start = commonPrefixLength(a, b);
	return Math.max(a.length, b.length) - start - commonSuffixLength(a, b, start);
}

/** An equation as other notes can have it, perhaps those of another file. */
function transferred(segment: TextSegment): TextSegment {
	const { equationSourceXml: _source, ...rest } = segment;
	const equationXml = plainEquation(segment.equationXml);
	return (
		equationXml ? { ...rest, equationXml } : { text: segment.text, style: {} }
	) as TextSegment;
}

export class PlainNotesField {
	#shown: Shown[] = [];
	/** Which of them the field shows now. */
	#at = 0;
	#copied: Copied | undefined;
	/** How the field was edited last, as the browser names it. */
	#input = '';
	/** The notes that a composition began with. The field is not filled until it ends. */
	#composed: TextSegment[] | undefined;

	constructor(private readonly notes: PlainNotes) {}

	/** The field was filled with `segments`, and its own undo no longer goes further back. */
	filled(text: string, segments: TextSegment[]): void {
		this.#composed = undefined;
		this.#shown = [{ text, segments }];
		this.#at = 0;
	}

	watch(field: HTMLTextAreaElement): void {
		field.addEventListener('beforeinput', (event) => this.#keepWhole(field, event));
		field.addEventListener(
			'input',
			(event) => {
				this.#input ||= (event as InputEvent).inputType ?? '';
			},
			true,
		);
		for (const type of ['copy', 'cut', 'dragstart'] as const)
			field.addEventListener(type, () => this.#copy(field));
	}

	compositionStarted(): void {
		this.#composed = this.notes.segments();
	}

	/**
	 * The notes now that the field says `text`, where the edit ended at `caret`; `end` is where it
	 * ended in the text of those.
	 */
	read(
		text: string,
		caret: number | undefined,
		isComposing: boolean,
	): { segments: TextSegment[]; end: number } {
		const input = this.#input;
		this.#input = '';
		// Until the field is filled again, it shows what it did when the composition began.
		const base = this.#composed ?? this.notes.segments();
		if (!isComposing) this.#composed = undefined;
		const found = /^history/u.test(input)
			? this.#restored(text, caret, input === 'historyRedo')
			: /^insertFrom/u.test(input)
				? this.#pasted(base, text, caret)
				: undefined;
		const segments = found ?? editPlainNotes(base, text, caret);
		if (!isComposing && !/^history/u.test(input)) {
			const isTyped = /^insert(?:Text|Comp)/u.test(input);
			this.#remember({ text, segments, caret: isTyped ? caret : undefined });
		}
		return { segments, end: found ? (caret ?? 0) : plainEditEnd(base, text, caret) };
	}

	#remember(shown: Shown): void {
		const last = this.#shown[this.#at];
		const from = last?.caret;
		const { text, caret } = shown;
		const isMore =
			from !== undefined &&
			caret !== undefined &&
			caret > from &&
			text.slice(0, from) + text.slice(caret) === last?.text;
		this.#shown.splice(this.#at + (isMore ? 0 : 1), Number.POSITIVE_INFINITY, shown);
		if (this.#shown.length > MAX_STATES) this.#shown.shift();
		this.#at = this.#shown.length - 1;
	}

	/** The notes as they were when the field said `text`, or something near it. */
	#restored(text: string, caret: number | undefined, isRedo: boolean): TextSegment[] | undefined {
		const step = isRedo ? 1 : -1;
		const ahead: Shown[] = [];
		for (let at = this.#at + step; this.#shown[at]; at += step) {
			if (this.#shown[at]!.text === text) {
				this.#at = at;
				return this.#shown[at]!.segments;
			}
			ahead.push(this.#shown[at]!);
		}
		// A browser undoes typing in pieces of its own. What it shows between two of these states gets a
		// place there, for the steps that follow.
		const now = this.#shown[this.#at];
		if (!now) return undefined;
		const near = [now, ...ahead].sort(
			(a, b) => difference(a.text, text) - difference(b.text, text),
		);
		let segments: TextSegment[] | undefined;
		for (const shown of near) {
			const edited = editPlainNotes(shown.segments, text, caret);
			segments ??= edited;
			if (segmentsToPlainText(edited) !== text) continue;
			segments = edited;
			break;
		}
		if (isRedo) this.#at += 1;
		this.#shown.splice(this.#at, 0, { text, segments: segments! });
		return segments;
	}

	/** `base` with what was copied in this field, when that is what was pasted. */
	#pasted(base: TextSegment[], text: string, caret: number | undefined): TextSegment[] | undefined {
		const copied = this.#copied;
		if (!copied || caret === undefined) return undefined;
		const start = caret - copied.text.length;
		const old = segmentsToPlainText(base);
		const end = old.length - (text.length - caret);
		const isIt =
			start >= 0 &&
			end >= start &&
			text.slice(start, caret) === copied.text &&
			text.slice(0, start) === old.slice(0, start) &&
			text.slice(caret) === old.slice(end);
		if (!isIt) return undefined;
		const isHere = copied.slideId === this.notes.slideId();
		const segments = copied.segments.map((segment) =>
			segment.equationXml && !isHere ? transferred(segment) : segment,
		);
		return insertSegments(base, { start, end }, segments).segments;
	}

	#copy(field: HTMLTextAreaElement): void {
		const [start, end] = this.#whole(field.selectionStart, field.selectionEnd);
		if (start === end || !this.#isShown(field)) return;
		if (start !== field.selectionStart || end !== field.selectionEnd)
			field.setSelectionRange(start, end);
		const segments = segmentsAt(this.notes.segments(), { start, end });
		this.#copied = segments.some(({ equationXml }) => equationXml)
			? { text: field.value.slice(start, end), segments, slideId: this.notes.slideId() }
			: undefined;
	}

	/** Whether the offsets of the field are those of the notes. */
	#isShown(field: HTMLTextAreaElement): boolean {
		return field.value.startsWith(segmentsToPlainText(this.notes.segments()));
	}

	/** A selection with the equations that it cuts; a caret in one goes after it. */
	#whole(start: number, end: number): [start: number, end: number] {
		let [from, to] = [start, end];
		let at = 0;
		for (const { equationXml, text } of this.notes.segments()) {
			const next = at + text.length;
			if (equationXml) {
				if (start === end) {
					if (at < start && start < next) return [next, next];
				} else {
					if (at < from && from < next) from = at;
					if (at < to && to < next) to = next;
				}
			}
			at = next;
		}
		return [from, to];
	}

	/** Edit around an equation, or take all of it, before the browser takes a part of it. */
	#keepWhole(field: HTMLTextAreaElement, event: InputEvent): void {
		const { inputType } = event;
		const isBackward = /^delete(?:Content|Word)Backward$/u.test(inputType);
		const isForward = /^delete(?:Content|Word)Forward$/u.test(inputType);
		const isInsert = /^insert(?!Composition|FromDrop)/u.test(inputType);
		const hasPart = isBackward || isForward || isInsert || inputType === 'deleteByCut';
		if (!event.cancelable || event.isComposing || !hasPart || !this.#isShown(field)) return;
		const { selectionStart, selectionEnd } = field;
		let [start, end] = [selectionStart, selectionEnd];
		if (start === end && isBackward) start = Math.max(0, start - 1);
		if (start === end && isForward) end += 1;
		const [from, to] = this.#whole(start, end);
		if (from === start && to === end) return;
		const text = isInsert
			? (event.data ??
				event.dataTransfer?.getData('text/plain') ??
				(/^insert(?:LineBreak|Paragraph)$/u.test(inputType) ? '\n' : undefined))
			: '';
		if (text === undefined) return;
		event.preventDefault();
		field.setSelectionRange(from, to);
		this.#input = inputType;
		// The browser's own command, so its undo knows of it.
		const { ownerDocument: doc } = field;
		const isDone = text
			? doc.execCommand?.('insertText', false, text)
			: doc.execCommand?.('delete');
		if (isDone) return;
		field.setRangeText(text, from, to);
		field.setSelectionRange(from + text.length, from + text.length);
		field.dispatchEvent(new Event('input', { bubbles: true }));
	}
}
