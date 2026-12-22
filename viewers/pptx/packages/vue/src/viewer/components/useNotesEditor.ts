import type { NotesInlineCommand, NotesParagraphCommand } from 'ooxml-ui/pptx';
import {
	DEBOUNCE_MS,
	NotesFieldSession,
	applyInlineCommand,
	buildNotesPrintHtml,
	printHtmlDocument,
	defaultRichEnabled,
	handleEditorAnchorClick,
	handleNotesFieldKey,
	insertHyperlinkAtSelection,
	normalizeNotesLinkUrl,
} from 'ooxml-ui/pptx';
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'pptx-viewer-core';
import type { Ref } from 'vue';
import { nextTick, onBeforeUnmount, onMounted, ref, watch } from 'vue';

/**
 * useNotesEditor: the reactive wiring behind `NotesPanel.vue`'s rich speaker-
 * notes editor. All framework-agnostic logic (segment maths, contentEditable
 * HTML serialise/parse, caret-aware toolbar commands, print document) lives in
 * `pptx-viewer-shared`; this composable owns only the Vue refs, the seeding
 * lifecycle, and the debounce.
 *
 * Every commit hands the host the plain text and the rich segments together,
 * so formatting survives a slide change and a save (React, Svelte and Vanilla
 * already did this; Vue and Angular used to commit plain text only).
 *
 * @param getNotesStyle Returns the deck's notes master `<p:notesStyle>`
 *   (`PptxData.notesMaster.notesStyle`), when the host has it. Threaded
 *   through to `seedNotesEditor`/`buildNotesPrintHtml` so an authored deck's
 *   notes-text defaults (font size/family/colour/indent) show where a run has
 *   no value of its own. They are never saved.
 */
export function useNotesEditor(
	getSlide: () => PptxSlide | undefined,
	emitUpdate: (notes: string, segments: TextSegment[], slideId: string | undefined) => void,
	getNotesStyle: () => PptxTextStyleLevels | undefined = () => undefined,
	getDeckLoad: () => number | undefined = () => undefined,
) {
	const richEditorRef = ref<HTMLDivElement | null>(null);
	const textareaRef = ref<HTMLTextAreaElement | null>(null);

	const isRichEnabled = ref<boolean>(defaultRichEnabled());

	// The notes as typed, when to fill the field again and what to commit.
	const session = new NotesFieldSession((asked) => {
		if (asked) commit();
		else if (isRichEnabled.value) scheduleSave();
	});
	session.leave(undefined, getDeckLoad());
	session.sync(getSlide());

	let debounceId: ReturnType<typeof setTimeout> | null = null;

	const activeField = (): HTMLElement | null =>
		isRichEnabled.value ? richEditorRef.value : textareaRef.value;

	/** Report an edit, if there is one. */
	function commit(edit = session.take()): void {
		if (debounceId) {
			clearTimeout(debounceId);
			debounceId = null;
		}
		if (edit) {
			emitUpdate(edit.text, edit.segments, edit.slideId);
		}
	}

	function scheduleSave(): void {
		if (debounceId) {
			clearTimeout(debounceId);
		}
		debounceId = setTimeout(() => commit(), DEBOUNCE_MS);
	}

	/** Show the notes in the surface in use. */
	function seedActiveSurface(): void {
		const field = activeField();
		if (field) {
			session.fill(field, getNotesStyle());
		}
	}

	onMounted(() => {
		void nextTick(seedActiveSurface);
	});

	// A surface that comes into use shows the notes as they are now.
	watch(activeField, seedActiveSurface, { flush: 'post' });

	// Uncontrolled: filled again only when the slide's notes changed elsewhere, never while
	// typing (which on touch dismisses the keyboard and jumps the caret).
	watch([getSlide, getDeckLoad], ([slide, deckLoad]) => {
		// Another slide came up without a blur: what was typed belongs to the one before.
		const left = session.leave(slide, deckLoad);
		if (left) commit(left);
		if (session.sync(slide)) {
			void nextTick(seedActiveSurface);
		}
	});

	onBeforeUnmount(() => {
		if (debounceId) {
			clearTimeout(debounceId);
		}
	});

	/* --- Rich editor handlers --- */

	function onRichInput(): void {
		if (richEditorRef.value) {
			session.read(richEditorRef.value);
			scheduleSave();
		}
	}

	/** Commit now: leaving the editor (for example to another slide) must not wait for the debounce. */
	function onRichBlur(): void {
		if (richEditorRef.value) {
			session.read(richEditorRef.value);
			commit();
		}
	}

	function inlineCommand(command: NotesInlineCommand): void {
		applyInlineCommand(command);
		onRichInput();
		richEditorRef.value?.focus();
	}

	function paragraphCommand(command: NotesParagraphCommand): void {
		const editor = richEditorRef.value;
		if (!editor) {
			return;
		}
		session.command(editor, command, getNotesStyle());
		scheduleSave();
		editor.focus();
	}

	function onRichKeydown(event: KeyboardEvent): void {
		handleNotesFieldKey(event, () => commit());
	}

	function onEditorClick(event: MouseEvent): void {
		if (handleEditorAnchorClick(event.target, event.ctrlKey || event.metaKey)) {
			event.preventDefault();
		}
	}

	/* --- Hyperlink (the shared toolbar owns the popover) --- */

	function insertLink(url: string, displayText: string): void {
		const editor = richEditorRef.value;
		if (!editor) {
			return;
		}
		editor.focus();
		const finalUrl = normalizeNotesLinkUrl(url);
		insertHyperlinkAtSelection(finalUrl, displayText || finalUrl);
		onRichInput();
	}

	/* --- Plain textarea handlers --- */

	/** Keep what is typed, so an undo elsewhere cannot replace it before it is committed. */
	function onPlainInput(event: Event): void {
		session.read(event.target as HTMLTextAreaElement);
	}

	function onPlainCommit(event: Event): void {
		session.read(event.target as HTMLTextAreaElement);
		commit();
	}

	/* --- Toggle + print --- */

	function toggleRich(): void {
		// Keep the live content of the surface we are leaving.
		const field = activeField();
		if (field) {
			session.read(field);
		}
		isRichEnabled.value = !isRichEnabled.value;
	}

	function printNotes(): void {
		const slide = getSlide();
		if (!slide || typeof document === 'undefined') {
			return;
		}
		const html = buildNotesPrintHtml([slide], (n) => `Slide ${n}`, getNotesStyle());
		// A hidden iframe, or a window on iOS (which prints the parent page for an iframe).
		printHtmlDocument(html);
	}

	return {
		richEditorRef: richEditorRef as Ref<HTMLDivElement | null>,
		textareaRef: textareaRef as Ref<HTMLTextAreaElement | null>,
		isRichEnabled,
		onRichInput,
		onRichBlur,
		inlineCommand,
		paragraphCommand,
		onRichKeydown,
		onEditorClick,
		insertLink,
		onPlainInput,
		onPlainCommit,
		toggleRich,
		printNotes,
	};
}
