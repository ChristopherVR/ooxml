<script lang="ts">
	/**
	 * NotesPanel: collapsible speaker-notes panel, docked below the slide
	 * stage. It supports plain text on compact screens plus a desktop-oriented
	 * rich contentEditable surface with a compact formatting toolbar.
	 *
	 * Reads the current slide's notes via the shared `resolveNotesSegments` /
	 * `segmentsToPlainText` helpers (falls back to plain `slide.notes` when the
	 * deck has no rich `notesSegments`). When the host passes `notesStyle` (the
	 * deck's notes master `<p:notesStyle>` defaults), a run without its own font,
	 * colour or indent is shown with it; those defaults are never saved. This binding has no
	 * built-in slide-mutation channel, so writes go through the `onupdate`
	 * callback prop; omitting it renders a read-only textarea.
	 *
	 * Touch / focus correctness
	 * --------------------------
	 * Both surfaces are UNCONTROLLED: the shared `NotesFieldSession` says when the
	 * slide's notes changed elsewhere and the field must be filled again, never
	 * while an edit is in progress. Plain edits commit on `change` / `blur`.
	 */
	import {
		NOTES_EQUATION_HINT_ID,
		NotesFieldSession,
		applyInlineCommand,
		buildNotesPrintHtml,
		printHtmlDocument,
		defaultRichEnabled,
		handleEditorAnchorClick,
		handleNotesFieldKey,
		insertHyperlinkAtSelection,
		notesEquationHintKey,
		notesFieldPlaceholderKey,
		observeElementHeight,
	} from 'ooxml-ui/pptx';
	import { untrack } from 'svelte';

	import { useTranslator } from '../../i18n/context';
	import { useNotesBarHeightSink } from '../state/notes-bar-height.svelte';
	import { useViewerCustomization } from '../state/viewer-customization.svelte';
	import NotesFormattingToolbar from './NotesFormattingToolbar.svelte';
	import type { NotesPanelProps } from './props';

	const {
		slide,
		deckLoad,
		expanded = false,
		onupdate,
		ontoggle,
		notesStyle,
	}: NotesPanelProps = $props();

	const t = useTranslator();

	const hasSlide = $derived(slide !== undefined);
	const collapsed = $derived(!expanded);
	/** No `onupdate` handler wired up: render a read-only surface. */
	const readonly = $derived(!onupdate);

	const session = new NotesFieldSession((asked) => {
		if (rich || asked) {
			report();
		}
	});
	/** The surface that shows the notes; a new one starts empty. */
	let filledEl: HTMLElement | undefined;
	let rich = $state(defaultRichEnabled());
	const customization = useViewerCustomization();
	const equationHint = $derived(
		notesEquationHintKey(
			slide?.notesSegments,
			rich && !readonly,
			!readonly,
			customization.isDialogAvailable('equation'),
		),
	);
	const describedBy = $derived(equationHint ? NOTES_EQUATION_HINT_ID : undefined);
	// eslint-disable-next-line prefer-const
	let editorEl: HTMLDivElement | undefined = $state();
	// eslint-disable-next-line prefer-const
	let textareaEl: HTMLTextAreaElement | undefined = $state();
	// eslint-disable-next-line prefer-const
	let rootEl: HTMLElement | undefined = $state();
	const notesBarSink = useNotesBarHeightSink();

	// Report this strip's live height so the compat-toast stack can clear it;
	// resets to 0 on unmount.
	$effect(() => {
		const el = rootEl;
		if (!el || !notesBarSink) {
			return undefined;
		}
		const stop = observeElementHeight(el, (height) => notesBarSink.report(height));
		return () => {
			stop();
			notesBarSink.report(0);
		};
	});

	$effect(() => {
		const field = rich && !readonly ? editorEl : textareaEl;
		// Another slide came up without a blur: what was typed belongs to the one before.
		const next = slide;
		const deck = deckLoad;
		untrack(() => {
			const left = session.leave(next, deck);
			if (left) {
				report(left);
			}
		});
		const changed = session.sync(next);
		if (field && (changed || field !== filledEl)) {
			filledEl = field;
			session.fill(field, notesStyle);
		}
	});

	/** Keep what is typed, so an undo elsewhere cannot replace it before it is committed. */
	function keep(event: Event): void {
		session.read(event.currentTarget as HTMLTextAreaElement);
	}

	function report(edit = session.take()): void {
		if (edit) {
			onupdate?.(edit.text, edit.segments, edit.slideId);
		}
	}

	function commit(event: Event): void {
		keep(event);
		report();
	}

	function commitRich(): void {
		if (!editorEl) {
			return;
		}
		session.read(editorEl);
		report();
	}

	function inline(command: 'bold' | 'italic' | 'underline' | 'strikeThrough'): void {
		applyInlineCommand(command);
		commitRich();
		editorEl?.focus();
	}

	function paragraph(command: 'bullet' | 'numbered' | 'indent' | 'outdent'): void {
		if (!editorEl) {
			return;
		}
		session.command(editorEl, command, notesStyle);
		report();
		editorEl.focus();
	}

	function link(url: string, label: string): void {
		if (!editorEl) {
			return;
		}
		editorEl.focus();
		insertHyperlinkAtSelection(url, label);
		commitRich();
	}

	function toggleMode(): void {
		if (filledEl) {
			session.read(filledEl);
		}
		rich = !rich;
	}

	/**
	 * Print the current slide's speaker notes via the browser's native print
	 * dialog. Builds the document with the shared `buildNotesPrintHtml`
	 * (framework-neutral, honours `notesStyle`) and writes it into a hidden
	 * iframe, mirroring the Vue (`useNotesEditor.printNotes`) and Angular
	 * (`NotesPanelComponent.printNotes`) implementations exactly, so all logic
	 * stays in `pptx-viewer-shared` and no binding re-derives the print HTML.
	 */
	function printNotes(): void {
		if (!slide || typeof document === 'undefined') {
			return;
		}
		const html = buildNotesPrintHtml([slide], (n) => t('pptx.notes.slideN', { n }), notesStyle);
		// A hidden iframe, or a window on iOS (which prints the parent page for an iframe).
		printHtmlDocument(html);
	}
</script>

<section
	class="pptx-svelte-notes-panel"
	data-pptx-chrome="notes"
	data-collapsed={collapsed}
	bind:this={rootEl}
>
	<button
		type="button"
		class="pptx-svelte-notes-header"
		data-pptx-chrome="notes-header"
		aria-expanded={!collapsed}
		aria-controls="slide-notes-content"
		onclick={() => ontoggle?.()}
	>
		<span class="pptx-svelte-notes-title">{t('pptx.notes.title')}</span>
	</button>

	<!-- `slide-notes-content` matches the id/aria-controls pair the React/Vue
	     notes panels emit (see e.g. `SlideNotesPanel.tsx`), part of the
	     framework-neutral e2e DOM contract documented in `playwright.config.ts`. -->
	<div id="slide-notes-content" class="pptx-svelte-notes-body" hidden={collapsed}>
		{#if !readonly}
			<NotesFormattingToolbar
				{rich}
				disabled={!hasSlide}
				oninline={inline}
				onparagraph={paragraph}
				onlink={link}
				onprint={printNotes}
				ontogglemode={toggleMode}
			/>
		{/if}
		{#if rich && !readonly}
			<div
				class="pptx-svelte-notes-rich"
				bind:this={editorEl}
				contenteditable={hasSlide}
				role="textbox"
				tabindex="0"
				aria-multiline="true"
				aria-label={t('pptx.presenter.speakerNotes')}
				aria-describedby={describedBy}
				spellcheck="true"
				oninput={commitRich}
				onblur={commitRich}
				onclick={(event) => handleEditorAnchorClick(event.target, event.ctrlKey || event.metaKey)}
				onkeydown={(event) => handleNotesFieldKey(event, commitRich)}
			></div>
		{:else}
			<textarea
				class="pptx-svelte-notes-textarea"
				name="slide-notes"
				bind:this={textareaEl}
				disabled={!hasSlide}
				{readonly}
				placeholder={t(notesFieldPlaceholderKey(hasSlide, !readonly))}
				aria-label={t('pptx.presenter.speakerNotes')}
				aria-describedby={describedBy}
				spellcheck="true"
				oninput={keep}
				onchange={commit}
				onblur={commit}
				onkeydown={(event) => handleNotesFieldKey(event)}
			></textarea>
		{/if}
		{#if equationHint}
			<p id={describedBy} class="pptx-svelte-notes-hint">{t(equationHint)}</p>
		{/if}
	</div>
</section>

<style>
	.pptx-svelte-notes-panel {
		display: flex;
		flex-direction: column;
		flex: none;
		border-top: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		background: var(--pptx-card, var(--office-surface, #f3f4f6));
		color: var(--pptx-card-foreground, var(--office-foreground, #1f2937));
		font-family: system-ui, sans-serif;
	}

	.pptx-svelte-notes-header {
		display: flex;
		align-items: center;
		justify-content: space-between;
		width: 100%;
		padding: 6px 10px;
		border: none;
		background: transparent;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font: inherit;
		font-size: 13px;
		font-weight: 600;
		text-align: left;
		cursor: pointer;
	}

	.pptx-svelte-notes-header:hover {
		background: var(--pptx-accent, var(--office-selected, #e5e7eb));
		color: var(--pptx-accent-foreground, var(--office-foreground, #1f2937));
	}

	.pptx-svelte-notes-body {
		padding: 0 10px 10px;
	}

	.pptx-svelte-notes-textarea {
		box-sizing: border-box;
		width: 100%;
		min-height: 80px;
		resize: vertical;
		padding: 8px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
		background: var(--pptx-background, var(--office-background, #ffffff));
		color: var(--pptx-foreground, var(--office-foreground, #1f2937));
		font: inherit;
		font-size: 13px;
		line-height: 1.5;
	}

	.pptx-svelte-notes-textarea:focus {
		outline: 2px solid var(--pptx-ring, var(--office-ring, #2563eb));
		outline-offset: -1px;
	}

	.pptx-svelte-notes-hint {
		margin: 4px 0 0;
		color: var(--pptx-muted-foreground, var(--office-muted-foreground, #6b7280));
		font-size: 11px;
	}

	.pptx-svelte-notes-textarea:disabled {
		cursor: not-allowed;
		opacity: 0.6;
	}

	.pptx-svelte-notes-rich {
		box-sizing: border-box;
		min-height: 80px;
		max-height: 240px;
		overflow-y: auto;
		padding: 8px;
		border: 1px solid var(--pptx-border, var(--office-border, #d1d5db));
		border-radius: var(--pptx-radius, var(--office-radius, 4px));
		background: var(--pptx-background, var(--office-background, #ffffff));
		color: var(--pptx-foreground, var(--office-foreground, #1f2937));
		font:
			13px/1.5 system-ui,
			sans-serif;
		white-space: pre-wrap;
	}
	.pptx-svelte-notes-rich:focus {
		outline: 2px solid var(--pptx-ring, var(--office-ring, #2563eb));
		outline-offset: -1px;
	}
	.pptx-svelte-notes-rich :global(a) {
		color: #4a9eff;
		text-decoration: underline;
		cursor: pointer;
	}
</style>
