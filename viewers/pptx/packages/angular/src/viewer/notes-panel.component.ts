/**
 * notes-panel.component.ts: collapsible, editable speaker-notes panel.
 *
 * Ported from: packages/react/src/viewer/components/notes (rich editor) and the
 * earlier Vue/Angular plain-textarea panel.
 *
 * Renders the active slide's speaker notes. The default surface is a
 * contentEditable RICH editor (bold/italic/underline/strikethrough, bullet and
 * numbered lists, indent, hyperlinks, print), mirroring the React viewer. On a
 * mobile viewport it defaults to a plain `<textarea>` so the on-screen keyboard
 * and caret behave (the documented mobile rationale); the toolbar's rich/plain
 * toggle flips between the two on any device. All framework-agnostic logic lives
 * in `pptx-viewer-shared`; this component is the view layer + signal wiring.
 *
 * Framework-neutral e2e contract
 * ------------------------------
 * The body wrapper carries `id="slide-notes-content"` and the plain editor is a
 * `textarea[name="slide-notes"]` (kept in the DOM via `[hidden]`, not `@if`),
 * matching the React/Vue viewers so the shared Playwright specs run unchanged.
 *
 * Touch / focus correctness
 * -------------------------
 * Both surfaces are UNCONTROLLED: content is seeded imperatively (when the slide's
 * notes changed elsewhere) and never re-bound while the user types. Rich edits
 * are debounced; plain edits commit on `change` / `blur`. This keeps the host's
 * per-keystroke history-aware update from remounting the field mid-typing.
 */

import {
	ChangeDetectionStrategy,
	Component,
	computed,
	effect,
	ElementRef,
	inject,
	input,
	output,
	signal,
	untracked,
	viewChild,
} from '@angular/core';
import { LucideChevronDown, LucideChevronRight } from '@lucide/angular';
import { TranslatePipe, TranslateService } from '@ngx-translate/core';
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
	NOTES_EQUATION_HINT_ID,
	normalizeNotesLinkUrl,
	notesEquationHintKey,
	notesFieldPlaceholderKey,
} from 'ooxml-ui/pptx';
import type { PptxSlide, PptxTextStyleLevels, TextSegment } from 'pptx-viewer-core';

import { NotesToolbarComponent } from './notes-toolbar.component';
import { ViewerCustomizationService } from './viewer-customization.service';

@Component({
	selector: 'pptx-notes-panel',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [NotesToolbarComponent, TranslatePipe, LucideChevronRight, LucideChevronDown],
	templateUrl: './notes-panel.component.html',
	styleUrl: './notes-panel.component.css',
})
export class NotesPanelComponent {
	private readonly translate = inject(TranslateService);

	/** The active slide whose notes are shown / edited. */
	readonly slide = input<PptxSlide | undefined>(undefined);

	/**
	 * Whether the notes body is expanded. When false the panel collapses to just
	 * its header strip (React parity: the notes footer is always present below
	 * the canvas, the body toggles). Host-controlled so the status-bar Notes
	 * button and the header chevron stay in sync.
	 */
	readonly expanded = input<boolean>(false);

	/**
	 * The deck's notes master `<p:notesStyle>` level defaults (`PptxData.
	 * notesMaster.notesStyle`), when the host has it. Fills in a notes
	 * segment's missing font/colour/indent from the authored defaults instead
	 * of a hardcoded look; see `resolveNotesSegments` / `buildNotesPrintHtml`.
	 */
	readonly notesStyle = input<PptxTextStyleLevels | undefined>(undefined);

	/** The presentation load the slide comes from: notes still typed are not carried into another. */
	readonly deckLoad = input<number>(0);

	/** Whether the notes can be changed; false shows them without the toolbar. */
	readonly editable = input<boolean>(true);

	/** Emits the new plain-text notes on commit. */
	readonly update = output<string>();

	/** Emits the plain text together with the rich segments that carry its formatting. */
	readonly notesCommit = output<{
		notes: string;
		segments: TextSegment[];
		/** The slide the notes were typed on, which may no longer be the active one. */
		slideId?: string;
	}>();

	/** Emits when the header strip is clicked to expand / collapse the body. */
	readonly notesToggle = output<void>();

	readonly collapsed = computed<boolean>(() => !this.expanded());
	protected readonly isRichEnabled = signal<boolean>(defaultRichEnabled());

	private readonly richEditor = viewChild<ElementRef<HTMLDivElement>>('richEditor');
	private readonly textarea = viewChild<ElementRef<HTMLTextAreaElement>>('textarea');

	protected readonly placeholderKey = computed(() =>
		notesFieldPlaceholderKey(this.slide() !== undefined, this.editable()),
	);

	private readonly customization = inject(ViewerCustomizationService, { optional: true });
	protected readonly equationHintId = NOTES_EQUATION_HINT_ID;
	protected readonly equationHint = computed(() =>
		notesEquationHintKey(
			this.slide()?.notesSegments,
			this.showRich(),
			this.editable(),
			this.customization?.dialogAvailable('equation') !== false,
		),
	);

	/** Show the rich surface only when a slide is selected. */
	protected showRich(): boolean {
		return this.isRichEnabled() && this.slide() !== undefined;
	}

	/** The notes as typed, when to fill the field again and what to commit. */
	private readonly session = new NotesFieldSession((asked) => {
		if (asked) this.commit();
		else if (this.isRichEnabled()) this.scheduleSave();
	});
	private filled: HTMLElement | undefined;
	private debounceId: ReturnType<typeof setTimeout> | null = null;

	constructor() {
		// Uncontrolled: filled again only when the slide's notes changed elsewhere, never while
		// typing. Expanding the panel or switching the surface brings an empty field.
		effect(() => {
			const field = this.activeField();
			const slide = this.slide();
			// Another slide came up without a blur: what was typed belongs to the one before.
			const left = this.session.leave(slide, this.deckLoad());
			if (left) untracked(() => this.commit(left));
			const changed = this.session.sync(slide);
			if (field && (changed || field !== this.filled)) {
				this.filled = field;
				this.session.fill(field, untracked(this.notesStyle));
			}
		});
	}

	private activeField(): HTMLElement | undefined {
		return (this.isRichEnabled() ? this.richEditor() : this.textarea())?.nativeElement;
	}

	/** Report an edit, if there is one. */
	private readonly commit = (edit = this.session.take()): void => {
		if (this.debounceId) {
			clearTimeout(this.debounceId);
			this.debounceId = null;
		}
		if (edit && this.editable()) {
			this.update.emit(edit.text);
			this.notesCommit.emit({
				notes: edit.text,
				segments: edit.segments,
				...(edit.slideId !== undefined && { slideId: edit.slideId }),
			});
		}
	};

	private scheduleSave(): void {
		if (this.debounceId) {
			clearTimeout(this.debounceId);
		}
		this.debounceId = setTimeout(() => this.commit(), DEBOUNCE_MS);
	}

	toggle(): void {
		this.notesToggle.emit();
	}

	/* --- Rich editor --- */

	onRichInput(): void {
		const el = this.richEditor()?.nativeElement;
		if (el) {
			this.session.read(el);
			this.scheduleSave();
		}
	}

	/** Commit now: leaving the editor (for example to another slide) must not wait for the debounce. */
	onRichBlur(): void {
		const el = this.richEditor()?.nativeElement;
		if (el) {
			this.session.read(el);
			this.commit();
		}
	}

	inlineCommand(command: NotesInlineCommand): void {
		applyInlineCommand(command);
		this.onRichInput();
		this.richEditor()?.nativeElement.focus();
	}

	paragraphCommand(command: NotesParagraphCommand): void {
		const el = this.richEditor()?.nativeElement;
		if (!el) {
			return;
		}
		this.session.command(el, command, this.notesStyle());
		this.scheduleSave();
		el.focus();
	}

	onRichKeydown(event: KeyboardEvent): void {
		handleNotesFieldKey(event, () => this.commit());
	}

	onEditorClick(event: MouseEvent): void {
		if (handleEditorAnchorClick(event.target, event.ctrlKey || event.metaKey)) {
			event.preventDefault();
		}
	}

	/* --- Hyperlink (the shared toolbar owns the popover) --- */

	insertLink(link: { url: string; displayText: string }): void {
		const el = this.richEditor()?.nativeElement;
		if (!el) {
			return;
		}
		el.focus();
		const finalUrl = normalizeNotesLinkUrl(link.url);
		insertHyperlinkAtSelection(finalUrl, link.displayText || finalUrl);
		this.onRichInput();
	}

	/* --- Plain textarea --- */

	onPlainKeydown(event: KeyboardEvent): void {
		handleNotesFieldKey(event);
	}

	/** Keep what is typed, so an undo elsewhere cannot replace it before it is committed. */
	onPlainInput(event: Event): void {
		this.session.read(event.target as HTMLTextAreaElement);
	}

	onPlainCommit(event: Event): void {
		this.onPlainInput(event);
		this.commit();
	}

	/* --- Toggle + print --- */

	toggleRich(): void {
		const field = this.activeField();
		if (field) {
			this.session.read(field);
		}
		this.isRichEnabled.update((v) => !v);
	}

	printNotes(): void {
		const slide = this.slide();
		if (!slide || typeof document === 'undefined') {
			return;
		}
		const html = buildNotesPrintHtml(
			[slide],
			(n) => this.translate.instant('pptx.notes.slideN', { n }),
			this.notesStyle(),
		);
		// A hidden iframe, or a window on iOS (which prints the parent page for an iframe).
		printHtmlDocument(html);
	}
}
