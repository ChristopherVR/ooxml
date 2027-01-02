import {
	NOTES_EQUATION_HINT_ID,
	NotesFieldSession,
	applyInlineCommand,
	buildNotesPrintHtml,
	printHtmlDocument,
	defaultRichEnabled,
	handleNotesFieldKey,
	insertHyperlinkAtSelection,
	notesEquationHintKey,
	notesFieldPlaceholderKey,
	registerPptxWebControls,
} from 'ooxml-ui/pptx';
import type { NotesToolbarRequestEvent } from 'ooxml-ui/pptx';
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'pptx-viewer-core';

import type { Translator } from '../i18n';
import { createEl } from '../render';

/** State the panel needs to reflect: the slide to read notes from, and whether edits are allowed. */
export interface NotesPanelUpdate {
	slide: PptxSlide | undefined;
	editable: boolean;
	/** The presentation load the slide comes from (the store's `deckLoad`). */
	deckLoad?: number;
	/** Notes-master per-level text defaults (font size, indent, etc.) to fall back to when a segment omits them. */
	notesStyle?: PptxTextStyleLevels;
}

export interface NotesPanel {
	el: HTMLElement;
	/**
	 * Sync the panel to the given slide/editable state. The field is filled again
	 * only when the slide's notes changed elsewhere (never on every render), so an
	 * in-progress edit is never interrupted mid-typing.
	 */
	update(update: NotesPanelUpdate): void;
	/** Expand or collapse the notes body (header stays visible either way). */
	setExpanded(expanded: boolean): void;
}

/**
 * The speaker-notes panel: a collapsible strip docked below the
 * slide stage. Vanilla counterpart of the Vue binding's `NotesPanel.vue`
 * plain `<textarea>` surface only; there is no rich contentEditable chrome
 * here (that is out of scope for this binding).
 *
 * Both surfaces are uncontrolled: the shared `NotesFieldSession` says when to fill
 * them again and whether there is an edit to commit. Edits commit on `change` /
 * `blur`, never per keystroke.
 */
export function createNotesPanel(
	doc: Document,
	t: Translator,
	onToggle: () => void,
	onCommit: (notes: string, notesSegments?: TextSegment[], slideId?: string) => void,
	hasEquationDialog: () => boolean = () => true,
): NotesPanel {
	const el = createEl(doc, 'div', 'pptxv-notes');
	el.dataset.pptxChrome = 'notes';

	const header = createEl(doc, 'button', 'pptxv-notes-header');
	header.dataset.pptxChrome = 'notes-header';
	header.type = 'button';
	header.setAttribute('aria-expanded', 'false');
	// `slide-notes-content` matches the id/aria-controls pair the React/Vue
	// notes panels emit (see e.g. `SlideNotesPanel.tsx`), part of the
	// framework-neutral e2e DOM contract documented in `playwright.config.ts`.
	header.setAttribute('aria-controls', 'slide-notes-content');
	header.addEventListener('click', onToggle);
	el.appendChild(header);

	const title = createEl(doc, 'span', 'pptxv-notes-title');
	title.textContent = t('pptx.notes.title');
	header.appendChild(title);

	const chevron = createEl(doc, 'span', 'pptxv-notes-chevron');
	chevron.setAttribute('aria-hidden', 'true');
	header.appendChild(chevron);

	const body = createEl(doc, 'div', 'pptxv-notes-body');
	body.id = 'slide-notes-content';
	el.appendChild(body);

	// The shared toolbar owns the buttons, link popover, roving focus and gating.
	registerPptxWebControls();
	const toolbar = doc.createElement('pptx-ui-notes-toolbar');
	toolbar.className = 'pptxv-notes-toolbar';
	body.appendChild(toolbar);

	const richEditor = createEl(doc, 'div', 'pptxv-notes-rich-editor');
	richEditor.contentEditable = 'true';
	richEditor.setAttribute('role', 'textbox');
	richEditor.setAttribute('aria-multiline', 'true');
	richEditor.setAttribute('aria-label', t('pptx.presenter.speakerNotes'));
	body.appendChild(richEditor);

	const textarea = doc.createElement('textarea');
	textarea.className = 'pptxv-notes-textarea';
	textarea.name = 'slide-notes';
	textarea.spellcheck = true;
	textarea.setAttribute('aria-label', t('pptx.presenter.speakerNotes'));
	body.appendChild(textarea);

	const equationHint = createEl(doc, 'p', 'pptxv-notes-hint');
	equationHint.id = NOTES_EQUATION_HINT_ID;
	body.appendChild(equationHint);

	let expanded = false;
	let editable = false;
	let richEnabled = defaultRichEnabled();
	// A blur during a composition could not commit yet.
	const session = new NotesFieldSession((asked) => {
		if (asked) commit(richEnabled ? richEditor : textarea);
	});
	let currentSlide: PptxSlide | undefined;
	let currentNotesStyle: PptxTextStyleLevels | undefined;

	const syncToolbar = (): void => {
		toolbar.hidden = !editable;
		toolbar.state = {
			rich: richEnabled,
			canFormat: richEnabled && editable && currentSlide !== undefined,
			showPrint: currentSlide !== undefined,
			disabled: currentSlide === undefined,
			translate: t,
		};
	};
	const syncHint = (): void => {
		const key = notesEquationHintKey(
			currentSlide?.notesSegments,
			richEnabled,
			editable,
			hasEquationDialog(),
		);
		equationHint.hidden = key === undefined;
		equationHint.textContent = key ? t(key) : '';
		for (const field of [richEditor, textarea]) {
			if (key) {
				field.setAttribute('aria-describedby', NOTES_EQUATION_HINT_ID);
			} else {
				field.removeAttribute('aria-describedby');
			}
		}
	};
	const setMode = (nextRichEnabled: boolean): void => {
		richEnabled = nextRichEnabled;
		richEditor.hidden = !richEnabled;
		textarea.hidden = richEnabled;
		syncToolbar();
		syncHint();
	};

	/** Report an edit made in `field`, if there is one. */
	const commit = (field: HTMLElement): void => {
		if (!editable) {
			return;
		}
		session.read(field);
		const edit = session.take();
		if (edit) {
			onCommit(edit.text, edit.segments, edit.slideId);
		}
	};
	const commitRich = (): void => commit(richEditor);
	const commitPlain = (): void => commit(textarea);
	/**
	 * Print the current slide's speaker notes via the browser's native print
	 * dialog. Builds the document with the shared `buildNotesPrintHtml`
	 * (framework-neutral, honours `notesStyle`) and writes it into a hidden
	 * iframe, mirroring the Vue (`useNotesEditor.printNotes`) and Angular
	 * (`NotesPanelComponent.printNotes`) implementations exactly, so all logic
	 * stays in `pptx-viewer-shared` and no binding re-derives the print HTML.
	 */
	const printNotes = (): void => {
		if (!currentSlide) {
			return;
		}
		const html = buildNotesPrintHtml(
			[currentSlide],
			(n) => t('pptx.notes.slideN', { n }),
			currentNotesStyle,
		);
		// A hidden iframe, or a window on iOS (which prints the parent page for an iframe).
		printHtmlDocument(html, { doc });
	};
	toolbar.addEventListener('notes-request', (event) => {
		const intent = (event as NotesToolbarRequestEvent).detail;
		if (intent.kind === 'print') {
			printNotes();
			return;
		}
		if (intent.kind === 'toggle-rich') {
			const [from, to] = richEnabled ? [richEditor, textarea] : [textarea, richEditor];
			commit(from);
			session.fill(to, currentNotesStyle);
			setMode(!richEnabled);
			return;
		}
		if (!richEnabled || !editable) {
			return;
		}
		richEditor.focus();
		if (intent.kind === 'inline') {
			applyInlineCommand(intent.command);
		} else if (intent.kind === 'paragraph') {
			session.command(richEditor, intent.command, currentNotesStyle);
		} else {
			insertHyperlinkAtSelection(intent.url, intent.text);
		}
		commitRich();
	});

	// Keep what is typed, so an undo elsewhere cannot replace it before it is committed.
	richEditor.addEventListener('input', () => session.read(richEditor));
	textarea.addEventListener('input', () => session.read(textarea));
	textarea.addEventListener('change', commitPlain);
	textarea.addEventListener('blur', commitPlain);
	richEditor.addEventListener('blur', commitRich);
	textarea.addEventListener('keydown', (event) => handleNotesFieldKey(event));
	richEditor.addEventListener('keydown', (event) => handleNotesFieldKey(event, commitRich));

	const applyExpanded = (): void => {
		el.dataset.collapsed = expanded ? 'false' : 'true';
		header.setAttribute('aria-expanded', String(expanded));
		body.hidden = !expanded;
		chevron.textContent = expanded ? '▾' : '▸';
	};
	applyExpanded();
	setMode(richEnabled);

	return {
		el,
		update({ slide, editable: nextEditable, deckLoad, notesStyle }) {
			// Another slide came up without a blur: what was typed belongs to the one before. This
			// runs inside a render of the store, so the commit waits until that is over.
			const left = session.leave(slide, deckLoad);
			if (left && editable) {
				queueMicrotask(() => onCommit(left.text, left.segments, left.slideId));
			}
			editable = nextEditable;
			currentSlide = slide;
			currentNotesStyle = notesStyle;
			syncToolbar();
			syncHint();
			const hasSlide = slide !== undefined;
			textarea.disabled = !hasSlide;
			textarea.readOnly = !editable;
			richEditor.contentEditable = String(editable && hasSlide);
			textarea.placeholder = t(notesFieldPlaceholderKey(hasSlide, editable));

			if (session.sync(slide)) {
				session.fill(textarea);
				session.fill(richEditor, currentNotesStyle);
			}
		},
		setExpanded(next) {
			expanded = next;
			applyExpanded();
		},
	};
}
