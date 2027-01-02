/**
 * What a speaker-notes field holds against what its slide holds, one rule for the docked pane of
 * every binding and the Notes Page: when to fill the field again, and whether there is an edit to
 * commit.
 *
 * The field is uncontrolled. It is filled again when the slide's notes are no longer the ones it
 * was filled with or reported (another slide, an undo, an edit on the Notes Page), and never while
 * it holds an edit that was not reported. What a collaborator does to the notes meanwhile is merged
 * into that edit when it is reported, and the field shows both after that. An edit is what the
 * field holds now compared with what it was given, so a blur, a second event for the same edit and
 * a change that was typed back report nothing. While an input method composes a word, the edit is
 * neither reported nor the field filled: both wait for the end of the composition.
 */
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'ooxml-core/pptx';

import { rebaseTextSegments } from '../collaboration-reconcile';
import { keepNotesCaret } from './notes-caret';
import { applyParagraphCommand, readEditorSegments, resolveNotesSegments } from './notes-editor';
import type { NotesEditState, NotesParagraphCommand } from './notes-editor';
import { watchNotesEquations } from './notes-equation-edit';
import { seedNotesEditor } from './notes-html';
import { showsNotesOf } from './pending-notes';
import { PlainNotesField } from './plain-notes-field';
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
 * The index of the slide an edit belongs to: `slide` is an id (-1 when that slide is gone), an index,
 * or nothing for the active slide.
 */
export function notesSlideIndex(
	slides: readonly { id: string }[],
	slide: number | string | undefined,
	active: number,
): number {
	if (typeof slide !== 'string') return slide ?? active;
	return slides.findIndex(({ id }) => id === slide);
}

export class NotesFieldSession {
	/** The notes as the reader left them, reported or not. */
	segments: TextSegment[] = resolveNotesSegments(undefined);
	text = '';
	/** The slide the notes belong to. */
	#slideId: string | undefined;
	/** That slide as the editor has it now. */
	#slide: PptxSlide | undefined;
	/** The field that was read last. */
	#typedIn: HTMLElement | undefined;
	/** The presentation load the slide comes from. */
	#deck: unknown;
	/** The notes the slide has, as far as this field knows. */
	#known: string | undefined;
	#base: TextSegment[] = [];
	/** The slide's notes now, when they changed elsewhere since the edit in the field began. */
	#theirs: TextSegment[] | undefined;
	#edited = false;
	/** The field an input method is composing in. */
	#composing: HTMLElement | undefined;
	/** A field whose composition began on the slide before: what it still types is not for this one. */
	#left: HTMLElement | undefined;
	/** `take` was asked for the edit during the composition, for example by a blur. */
	#asked = false;
	#style: PptxTextStyleLevels | undefined;
	/** What each field held when it was last filled or read. */
	readonly #held = new WeakMap<HTMLElement, string>();
	readonly #watched = new WeakSet<HTMLElement>();
	readonly #plain = new PlainNotesField({
		segments: () => this.segments,
		slideId: () => this.#slideId,
	});

	/**
	 * `settled` runs when a composition is over and read. `asked`: the edit was to be committed
	 * meanwhile, so now is the time; otherwise a caller that saves while typing goes on with that.
	 */
	constructor(private readonly settled: (asked: boolean) => void) {}

	/** Take over the slide's notes if they changed elsewhere. True: fill the field again. */
	sync(slide: PptxSlide | undefined): boolean {
		const segments = resolveNotesSegments(slide);
		const key = notesKey(segments);
		const same = this.#slideId === slide?.id;
		this.#slideId = slide?.id;
		this.#slide = slide;
		if (slide) showsNotesOf(slide, this);
		if (!same) this.#abandon();
		if (same && (this.#edited || this.#isComposing() || this.#known === key)) {
			this.#theirs = this.#known === key ? undefined : segments;
			return false;
		}
		this.#adopt(segments, key);
		return true;
	}

	/** Show the notes in a textarea or a contentEditable; `notesStyle` only affects how they look. */
	fill(field: HTMLElement, notesStyle?: PptxTextStyleLevels): void {
		this.#style = notesStyle;
		this.#watch(field);
		if (this.#isComposing() && this.#composing === field) return;
		if (isPlain(field)) this.#plain.filled(this.text, this.segments);
		keepNotesCaret(field, () => {
			if (isPlain(field)) {
				field.value = this.text;
			} else {
				seedNotesEditor(field, this.segments, notesStyle);
			}
		});
		this.#held.set(field, contents(field));
	}

	/** Read what the reader did in a field that was filled. True when its contents changed. */
	read(field: HTMLElement): boolean {
		if (this.#left === field) return false;
		const now = contents(field);
		if ((this.#held.get(field) ?? now) === now) {
			return false;
		}
		this.#held.set(field, now);
		this.#typedIn = field;
		if (!isPlain(field)) {
			this.edit(readEditorSegments(field).segments);
			return true;
		}
		const isActive = (field.getRootNode() as Document).activeElement === field;
		const caret = isActive ? field.selectionEnd : undefined;
		const isComposing = this.#isComposing();
		const { segments, end } = this.#plain.read(now, caret, isComposing);
		this.edit(segments);
		// An equation goes as a whole, and is not typed into: show what is left of the edit.
		if (!isComposing && this.text.trimEnd() !== now.trimEnd()) {
			this.fill(field, this.#style);
			if (isActive) field.setSelectionRange(end, end);
		}
		return true;
	}

	/**
	 * Change the notes: plain text keeps the format of the runs it did not touch. `caret` is where
	 * the edit of that text ended, when that is known.
	 */
	edit(next: string | TextSegment[], caret?: number): void {
		this.#set(
			typeof next === 'string'
				? editPlainNotes(this.segments, next, caret)
				: normalizeSegments(next),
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
			this.#abandon();
			this.#edited = false;
			this.#known = undefined;
			return undefined;
		}
		if (this.#slideId === slide?.id) return undefined;
		// The composition ends with the slide it was on.
		this.#abandon();
		return this.take();
	}

	/** The edit to commit, once; nothing while a word is being composed. */
	take(): NotesEdit | undefined {
		if (this.#isComposing()) {
			this.#asked = true;
			return undefined;
		}
		if (!this.#edited) return undefined;
		const segments = this.#merged();
		this.#edited = false;
		this.#theirs = undefined;
		// What the field holds: when the slide has more than that, `sync` fills it again.
		this.#known = notesKey(this.segments);
		this.#base = this.segments;
		return { text: segmentsToPlainText(segments), segments, slideId: this.#slideId };
	}

	/**
	 * The edit as it stands, for a save that cannot wait until it is reported: with a word that is
	 * still composed, and without counting as reported. Nothing once the slide or the field is gone.
	 */
	pending(slide: PptxSlide): NotesEditState | undefined {
		if (!this.#edited || this.#slide !== slide || this.#typedIn?.isConnected === false) {
			return undefined;
		}
		const segments = this.#merged();
		return { text: segmentsToPlainText(segments), segments };
	}

	/** The edit with what a collaborator did to the notes meanwhile. */
	#merged(): TextSegment[] {
		return this.#theirs
			? normalizeSegments(rebaseTextSegments(this.#base, this.segments, this.#theirs))
			: this.segments;
	}

	/** A field that is gone never tells the end of its composition. */
	#isComposing(): boolean {
		return this.#composing?.isConnected === true;
	}

	/** The composition ends with the slide it was on, whatever the input method still does. */
	#abandon(): void {
		if (this.#isComposing()) this.#left = this.#composing;
		this.#composing = undefined;
		this.#asked = false;
	}

	#watch(field: HTMLElement): void {
		if (this.#watched.has(field)) return;
		this.#watched.add(field);
		if (!isPlain(field)) {
			watchNotesEquations(field, {
				segments: () => this.segments,
				slideId: () => this.#slideId,
				read: () => this.read(field),
				commit: () => {
					this.read(field);
					this.settled(true);
				},
				replace: (segments) => {
					this.edit(segments);
					this.fill(field, this.#style);
				},
			});
		} else {
			this.#plain.watch(field);
		}
		field.addEventListener('compositionstart', () => {
			this.#composing = field;
			if (isPlain(field)) this.#plain.compositionStarted();
			this.#left = undefined;
			this.#asked = false;
		});
		// Ordinary typing: the composition is over, whether or not its end was told. A browser may put
		// the composed word in with an event that is not composing any more, just before that end.
		field.addEventListener(
			'input',
			(event) => {
				const { isComposing, inputType } = event as InputEvent;
				const isWord = isComposing || /composition/iu.test(inputType ?? '');
				if (this.#left === field && !isWord) this.#left = undefined;
			},
			true,
		);
		field.addEventListener('compositionend', () => {
			const asked = this.#asked;
			this.#composing = undefined;
			this.#asked = false;
			if (this.#left === field) {
				// The input method may have put its word into the notes of the slide that is up now.
				this.#left = undefined;
				this.fill(field, this.#style);
				return;
			}
			// Read again in any case: the word may have gone into an equation, which is shown whole now.
			if (isPlain(field)) this.#held.set(field, '\0');
			this.read(field);
			if (!this.#edited && this.#theirs) {
				this.#adopt(this.#theirs, notesKey(this.#theirs));
				this.fill(field, this.#style);
			}
			this.settled(asked);
		});
	}

	#adopt(segments: TextSegment[], key: string): void {
		this.#theirs = undefined;
		this.#known = key;
		this.#base = segments;
		this.#edited = false;
		this.#set(segments);
	}

	#set(segments: TextSegment[]): void {
		this.segments = segments;
		this.text = segmentsToPlainText(segments);
	}
}
