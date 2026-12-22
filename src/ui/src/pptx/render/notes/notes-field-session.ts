/**
 * What a speaker-notes field holds against what its slide holds, one rule for the docked pane of
 * every binding and the Notes Page: when to fill the field again, and whether there is an edit to
 * commit.
 *
 * The field is uncontrolled. It is filled again when the slide's notes are no longer the ones it
 * was filled with or reported (another slide, an undo, an edit on the Notes Page), and never while
 * it holds an edit that was not reported. An edit is what the field holds now compared with what
 * it was given, so a blur, a second event for the same edit and a change that was typed back
 * report nothing.
 */
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'ooxml-core/pptx';

import { applyParagraphCommand, readEditorSegments, resolveNotesSegments } from './notes-editor';
import type { NotesEditState, NotesParagraphCommand } from './notes-editor';
import { seedNotesEditor } from './notes-html';
import { editPlainNotes, normalizeSegments, segmentsToPlainText } from './notes-utils';

/** The notes as text that does not depend on the order of an object's keys. */
function notesKey(segments: TextSegment[]): string {
	return JSON.stringify(segments, (_key, value: unknown) =>
		value && typeof value === 'object' && !Array.isArray(value)
			? Object.fromEntries(Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1)))
			: value,
	);
}

function isPlain(field: HTMLElement): field is HTMLTextAreaElement {
	return field.tagName === 'TEXTAREA';
}

function contents(field: HTMLElement): string {
	return isPlain(field) ? field.value : notesKey(readEditorSegments(field).segments);
}

/** An edit to commit, with the slide it was typed on: the deck can show another one by now. */
export interface NotesEdit extends NotesEditState {
	slideId: string | undefined;
}

/**
 * Ids that a save replaced, by the id it gave: the first save of a slide added in the editor names
 * it after its package part. An undo, or a change made during that save, brings the first id back.
 */
const renamed = new Map<string, string>();

function sameSlide(a: string | undefined, b: string | undefined): boolean {
	return (
		a === b ||
		(a !== undefined && b !== undefined && (renamed.get(a) === b || renamed.get(b) === a))
	);
}

/**
 * The index of the slide an edit belongs to: `slide` is an id (-1 when that slide is gone), an index,
 * or nothing for the active slide.
 */
export function notesSlideIndex(
	slides: readonly { id: string }[],
	slide: number | string | undefined,
	active: number,
): number {
	if (typeof slide !== 'string') return slide ?? active;
	const index = slides.findIndex(({ id }) => id === slide);
	return index < 0 ? slides.findIndex(({ id }) => sameSlide(id, slide)) : index;
}

export class NotesFieldSession {
	/** The notes as the reader left them, reported or not. */
	segments: TextSegment[] = resolveNotesSegments(undefined);
	text = '';
	/** The slide the notes belong to. The object, not its id: a save renames a new slide in place. */
	#slide: PptxSlide | undefined;
	/** The id it had when it was taken over. */
	#id: string | undefined;
	/** The presentation load the slide comes from. */
	#deck: unknown;
	/** The notes the slide has, as far as this field knows. */
	#known: string | undefined;
	#edited = false;
	/** What each field held when it was last filled or read. */
	readonly #held = new WeakMap<HTMLElement, string>();

	/** The id of the slide the notes belong to, as it is now. */
	get slideId(): string | undefined {
		const id = this.#slide?.id;
		if (id !== this.#id && id !== undefined && this.#id !== undefined) renamed.set(id, this.#id);
		return id;
	}

	/** Take over the slide's notes if they changed elsewhere. True: fill the field again. */
	sync(slide: PptxSlide | undefined): boolean {
		const segments = resolveNotesSegments(slide);
		const key = notesKey(segments);
		const same = sameSlide(this.slideId, slide?.id);
		this.#slide = slide;
		this.#id = slide?.id;
		if (same && (this.#edited || this.#known === key)) return false;
		this.#known = key;
		this.#edited = false;
		this.#set(segments);
		return true;
	}

	/** Show the notes in a textarea or a contentEditable; `notesStyle` only affects how they look. */
	fill(field: HTMLElement, notesStyle?: PptxTextStyleLevels): void {
		if (isPlain(field)) {
			field.value = this.text;
		} else {
			seedNotesEditor(field, this.segments, notesStyle);
		}
		this.#held.set(field, contents(field));
	}

	/** Read what the reader did in a field that was filled. True when its contents changed. */
	read(field: HTMLElement): boolean {
		const now = contents(field);
		if ((this.#held.get(field) ?? now) === now) {
			return false;
		}
		this.#held.set(field, now);
		this.edit(isPlain(field) ? now : readEditorSegments(field).segments);
		return true;
	}

	/** Change the notes: plain text keeps the format of the runs it did not touch. */
	edit(next: string | TextSegment[]): void {
		this.#set(
			typeof next === 'string' ? editPlainNotes(this.segments, next) : normalizeSegments(next),
		);
		this.#edited = notesKey(this.segments) !== this.#known;
	}

	/** Apply a list or indent command at the caret, and show the result. */
	command(
		field: HTMLElement,
		command: NotesParagraphCommand,
		notesStyle?: PptxTextStyleLevels,
	): void {
		this.read(field);
		this.edit(applyParagraphCommand(field, this.segments, command).segments);
		this.fill(field, notesStyle);
	}

	/**
	 * The edit still pending on the slide before, when `slide` is another one. Goes before `sync`.
	 * `deck` names the presentation load: slides of two files share their ids, so an edit pending
	 * when another presentation replaces this one goes with it.
	 */
	leave(slide: PptxSlide | undefined, deck?: unknown): NotesEdit | undefined {
		if (deck !== this.#deck) {
			this.#deck = deck;
			this.#edited = false;
			this.#known = undefined;
			return undefined;
		}
		return sameSlide(this.slideId, slide?.id) ? undefined : this.take();
	}

	/** The edit to commit, once. */
	take(): NotesEdit | undefined {
		if (!this.#edited) {
			return undefined;
		}
		this.#edited = false;
		this.#known = notesKey(this.segments);
		return { text: this.text, segments: this.segments, slideId: this.slideId };
	}

	#set(segments: TextSegment[]): void {
		this.segments = segments;
		this.text = segmentsToPlainText(segments);
	}
}
