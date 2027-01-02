import type {
	Block,
	DocumentModel,
	Note,
	NoteSelection,
	ReviewDisplayMode,
	StyleCatalogs,
} from 'ooxml-core/docx';
import type { FindStory } from 'ooxml-core/docx/ui';
import { NodeSelection, TextSelection, type Plugin, type Transaction } from 'prosemirror-state';
import { closeHistory } from 'prosemirror-history';
import { editorRedo, editorUndo } from './editor-commands';
import { runStylesPlugin } from './run-styles';
import { paragraphStylesPlugin } from './paragraph-styles';
import { reviewDisplayPlugin } from './review-display';
import { reviewRunMarksPlugin } from './review-run-marks';
import type { EditorView } from 'prosemirror-view';
import type { EditorHost } from './editor-host';
import { buildFooterElement, buildHeaderElement } from './header-footer-view';
import { refreshStoryPreviews } from './review-story-previews';
import {
	attachHeaderFooterEditing,
	openBlocksEditor,
	type HeaderFooterSlotName,
	type InlineEditorOptions,
} from './header-footer-editor';
import { imageNodeView, type ImageMediaCache, type ImageNodeViewOptions } from './image-media';
import type { PictureSource } from './picture-paint';
import { buildNotesElement } from './notes-view';
import { bookmarkAnchorsPlugin } from './bookmark-anchors';
import { attachNoteEditing, withMark, withoutMark } from './note-editor';
import { noteStoryPlugin } from './note-story';
import { storyDrawingsPlugin } from './story-drawing-objects';
import { convertNotesInView, insertNote, type NoteKind } from './note-commands';
import {
	hasEditableText,
	HEADER_FOOTER_INPUT,
	isSharedDocument,
	rangeAllows,
	setSections,
	type EditingUser,
	wordYjsPluginKey,
} from 'ooxml-core/docx/ui';
import { trackChangesPlugin } from './track-changes-mode';
import { effectiveHeaderFooter, withHeaderFooterLink } from './header-footer-link';
import type { HeaderFooterContext } from './header-footer-ribbon';
import { storyPreview, selectSectionStart } from './header-footer-navigation';
import { protectionPlugin } from './protection-controls';
import {
	headerFooterStoryKey,
	headerFooterTransaction,
	notesTransaction,
} from './parts-story-writes';

export interface PartsControllerHost extends EditorHost {
	images(): ImageMediaCache;
	/** Signing on a signature line in a header or footer, as in the body. */
	signatureLines?: Pick<ImageNodeViewOptions, 'signedLine' | 'signLine'>;
	/** Plugins shared with in-place editors (e.g. Ctrl+K). */
	plugins(): Plugin[];
	/** Where focus may go without closing an in-place editor: the ribbon and dialogs. */
	keepOpenWithin(): (Element | undefined)[];
	sectionIndex?(): number;
	refreshControls?(): void;
	reviewDisplayMode?(): ReviewDisplayMode;
	/** The model as last loaded or saved, whose note ids a conversion must not reuse. */
	savedModel?(): DocumentModel | undefined;
	/** Whether edits are recorded as tracked changes, in headers, footers and notes as in the body. */
	tracksChanges?(): boolean;
	/** `customization.forceTrackChanges`: formatting is recorded too, whatever the document says. */
	forcesTracking?(): boolean;
	/** The author tracked changes are recorded under. */
	reviewAuthor?(): string;
	/** Who the host says is editing, whose exceptions open in a protected document. */
	protectionUser?(): EditingUser | undefined;
	/** Whether the exceptions of a protected document's headers, footers and notes can be edited. */
	canEditExceptions?(): boolean;
	/** Collision-resistant ids for recorded revisions (shared with a collaboration session). */
	revisionIds?(): ((kind: string) => string) | undefined;
}

/** Headers, footers, footnotes and endnotes around the continuous editing surface. */
export class PartsController {
	private headerEl?: HTMLElement | undefined;
	private footerEl?: HTMLElement | undefined;
	private notesEl?: HTMLElement | undefined;
	private active?: EditorView | undefined;
	private activeNote?: { kind: NoteKind; id: string } | undefined;
	/** The open note's number is drawn beside its editor, not in it. */
	private noteMarkApart = false;
	private closeActive?: (() => void) | undefined;
	private showInActive?: ((blocks: Block[]) => void) | undefined;
	/** The block that the section of the open header or footer ends at; undefined for the last. */
	private shownEnd?: string | undefined;
	/** The previews lack what a co-author did while a story was open. */
	private outdated = false;
	private headerContext?: { kind: 'headers' | 'footers'; slot: HeaderFooterSlotName } | undefined;
	private shownSection = 0;
	private renderingContext?: HeaderFooterContext | undefined;

	constructor(private readonly host: PartsControllerHost) {}
	private readonly reviewMode = (): ReviewDisplayMode => this.host.reviewDisplayMode?.() ?? 'all';
	/** Story previews show pictures from the body's media cache, so they share its URLs. */
	private get pictureUrl(): PictureSource {
		return this.host.images().source;
	}

	/** Styles a paste in the open story brought, until its text is stored in the same edit. */
	private pastedStyles?: StyleCatalogs | undefined;

	/** Whether the previews repaint when the media cache refreshes (pictures arriving late). */
	private watchingMedia = false;

	/** Refresh appearance in place, retaining the active story's selection and history. */
	refreshReviewDisplay(): void {
		this.active?.dispatch(this.active.state.tr.setMeta('addToHistory', false));
		this.repaintPreviews();
	}

	/** Re-renders the read-only previews (not an open story editor) from the current document. */
	private repaintPreviews(): void {
		refreshStoryPreviews(
			this.host.model(),
			this.shownSection,
			{ headers: this.headerEl, footers: this.footerEl, notes: this.notesEl },
			this.reviewMode(),
			this.pictureUrl,
		);
	}

	/** The in-place header/footer/note editor currently open, which the ribbon then targets. */
	activeView(): EditorView | undefined {
		return this.active;
	}
	/** Page-number insertion follows the first/even/default story currently being edited. */
	activeHeaderFooterSlot(): HeaderFooterSlotName | undefined {
		return this.headerContext?.slot;
	}
	headerFooterContext(): HeaderFooterContext | undefined {
		return this.headerContext
			? { ...this.headerContext, index: this.shownSection }
			: this.renderingContext;
	}
	/**
	 * Edits a header or footer in place on a Print Layout page: `container` is that page's element.
	 * The ribbon then targets it (Header & Footer tab) until it closes, which calls `closed`.
	 */
	editOnPage(story: {
		container: HTMLElement;
		kind: 'headers' | 'footers';
		slot: HeaderFooterSlotName;
		sectionIndex: number;
		blocks: Block[];
		closed(): void;
	}): boolean {
		if (!this.canEditStory(story.blocks)) return false;
		this.closeActive?.();
		this.shownSection = story.sectionIndex;
		this.openStory(
			story.container,
			story.blocks,
			(blocks) => this.updateHeaderFooter(story.kind, story.slot, blocks),
			{
				opened: () => {
					this.headerContext = { kind: story.kind, slot: story.slot };
					this.host.refreshControls?.();
				},
				closed: story.closed,
			},
			'header',
		);
		return true;
	}
	/**
	 * Edits a footnote or endnote in place on a Print Layout page: `container` is the element the
	 * note is drawn in. The ribbon targets the note until it closes (Escape, or focus leaving), which
	 * calls `closed`. `opened` receives the editor so the caller can place the caret.
	 */
	editNoteOnPage(story: {
		container: HTMLElement;
		kind: NoteKind;
		id: string;
		opened?(view: EditorView): void;
		closed(): void;
	}): boolean {
		const model = this.host.model();
		const notes = story.kind === 'footnote' ? model.footnotes : model.endnotes;
		const note = notes?.find((item) => item.id === story.id);
		if (!note || !this.canEditStory(note.blocks)) return false;
		this.closeActive?.();
		const { editable, mark } = withoutMark(note.blocks);
		this.openStory(
			story.container,
			editable,
			(blocks) => this.updateNote(story.kind, story.id, withMark(blocks, mark)),
			{
				opened: (view) => {
					this.activeNote = { kind: story.kind, id: story.id };
					this.noteMarkApart = true;
					story.opened?.(view);
				},
				closed: story.closed,
			},
			'note',
		);
		return true;
	}
	/**
	 * Edits `blocks` in place in `container`; `change` stores what they become. A text box is opened
	 * with it too (`text-box-story-open.ts`). The open story has to be closed first.
	 */
	openStory(
		container: HTMLElement,
		blocks: Block[],
		change: (blocks: Block[]) => void,
		story: { opened(view: EditorView): void; closed(): void },
		kind?: 'header' | 'note',
	): void {
		const base = this.editorOptions(kind);
		openBlocksEditor(container, container, blocks, change, {
			...base,
			activate: (view) => {
				base.activate?.(view);
				story.opened(view);
			},
			deactivate: (view) => {
				base.deactivate?.(view);
				story.closed();
			},
		});
	}
	/** Closes the open header, footer or note editor, leaving the body focused unless told not to. */
	closeOpenStory(focusBody = true): void {
		this.closeActive?.();
		if (focusBody) this.host.view()?.focus();
	}
	closeHeaderFooter(canvas?: HTMLElement, paper?: HTMLElement): void {
		this.closeActive?.();
		this.render(canvas, paper);
		this.host.view()?.focus();
	}
	navigate(
		target: 'header' | 'footer' | 'previous' | 'next',
		canvas?: HTMLElement,
		paper?: HTMLElement,
	): void {
		const context = this.headerContext;
		const view = this.host.view();
		if (!context || !view) return;
		const index = this.shownSection + (target === 'previous' ? -1 : target === 'next' ? 1 : 0);
		if (index < 0 || index >= (this.host.model().sections?.length ?? 0)) return;
		this.shownSection = index;
		this.headerContext = {
			...context,
			kind: target === 'header' ? 'headers' : target === 'footer' ? 'footers' : context.kind,
		};
		selectSectionStart(view, this.host.model(), index);
		this.render(canvas, paper, true);
	}
	toggleLink(): void {
		const context = this.headerContext;
		const view = this.host.view();
		if (!context || !view?.editable || !this.host.canEditOutsideBody()) return;
		const model = this.host.model();
		const linked = !model.sections?.[this.shownSection]?.[context.kind]?.[context.slot];
		const next = withHeaderFooterLink(
			model,
			this.shownSection,
			context.kind,
			context.slot,
			!linked,
		);
		if (next === model) return;
		const tr = closeHistory(view.state.tr);
		setSections(tr, next.sections, isSharedDocument(view.state));
		view.dispatch(tr);
	}

	/**
	 * Whether a header, footer or note can be edited: in a protected document only one that has text
	 * this person may edit, and only that text (`protectionPlugin`).
	 */
	private canEditStory(blocks: readonly Block[]): boolean {
		if (!this.host.view()?.editable) return false;
		return (
			this.host.canEditOutsideBody() ||
			(this.host.canEditExceptions?.() === true &&
				hasEditableText(blocks, (range) => rangeAllows(range, this.host.protectionUser?.())))
		);
	}

	private editorOptions(kind?: 'header' | 'note'): InlineEditorOptions {
		const header = kind === 'header';
		return {
			contextModel: () => this.host.model(),
			addStyles: (catalogs) => {
				this.pastedStyles = catalogs;
			},
			reviewDisplayMode: this.reviewMode,
			pictureUrl: this.pictureUrl,
			nodeViews: {
				image: imageNodeView(this.host.images(), {
					theme: () => this.host.model().theme,
					model: () => this.host.model(),
					locale: () => this.host.locale(),
					...(header ? this.host.signatureLines : {}),
				}),
			},
			plugins: [
				...(kind === 'note' ? [noteStoryPlugin()] : []),
				...(header ? [] : [storyDrawingsPlugin(this.host)]),
				...this.host.plugins(),
				protectionPlugin(this.host),
				// Typing in a header, footer or note is recorded like typing in the body, as in Word.
				trackChangesPlugin(
					() => this.host.reviewAuthor?.() ?? 'Author',
					() => this.host.tracksChanges?.() ?? false,
					this.host.revisionIds?.(),
					() => this.host.forcesTracking?.() ?? false,
				),
				// After tracked changes, as in the body.
				bookmarkAnchorsPlugin(),
				reviewDisplayPlugin(this.reviewMode),
				reviewRunMarksPlugin(this.reviewMode),
				runStylesPlugin(() => this.host.model(), this.reviewMode),
				paragraphStylesPlugin(
					() => this.host.model(),
					this.reviewMode,
					(partName, contentType) => this.host.images().urlFor(partName, contentType),
				),
			],
			keepOpenWithin: () => this.host.keepOpenWithin(),
			selectionChanged: () => this.host.refreshControls?.(),
			activate: (view) => {
				this.active = view;
				this.shownEnd = this.host.model().sections?.slice(0, -1)[this.shownSection]?.endsAtBlockId;
				if (header) this.host.view()?.dispatch(closeHistory(this.host.view()!.state.tr));
			},
			deactivate: (view) => {
				if (this.active === view) {
					this.active = undefined;
					this.activeNote = undefined;
					this.noteMarkApart = false;
					this.closeActive = undefined;
				}
				if (header) {
					this.headerContext = undefined;
					this.host.view()?.dispatch(closeHistory(this.host.view()!.state.tr));
					this.host.refreshControls?.();
				}
			},
			registerClose: (close, show) => {
				this.closeActive = close;
				this.showInActive = show;
			},
			...(header ? { history: (key: 'undo' | 'redo') => this.runHistory(key) } : {}),
		};
	}

	/** Header/footer typing and insertion use the body history; notes retain their local stack. */
	runHistory(key: 'undo' | 'redo'): boolean {
		const view = this.host.view();
		return (
			!!view?.editable &&
			(key === 'undo' ? editorUndo : editorRedo)(view.state, view.dispatch, view)
		);
	}
	usesBodyHistory(): boolean {
		return !!this.headerContext;
	}

	syncSection(canvas?: HTMLElement, paper?: HTMLElement): void {
		if (!this.active && (this.outdated || this.shownSection !== (this.host.sectionIndex?.() ?? 0)))
			this.render(canvas, paper);
	}

	/** Whether a story is open on its Print Layout page, where a new preview would close it. */
	get openOnPage(): boolean {
		return Boolean(this.active?.dom.closest('.dve-print-page'));
	}

	/** The content of the open story as the document now has it, undefined when it has none. */
	private activeBlocks(): Block[] | undefined {
		const model = this.host.model();
		if (this.headerContext) {
			const sections = model.sections ?? [];
			const index =
				this.shownEnd === undefined
					? sections.length - 1
					: sections.findIndex((section) => section.endsAtBlockId === this.shownEnd);
			if (index < 0) return undefined;
			this.shownSection = index;
			const { kind, slot } = this.headerContext;
			return effectiveHeaderFooter(model, index, kind, slot)?.blocks;
		}
		const note = this.activeNote;
		return model[note?.kind === 'endnote' ? 'endnotes' : 'footnotes']?.find(
			({ id }) => id === note?.id,
		)?.blocks;
	}

	/**
	 * Shows headers, footers and notes that a co-author, or Undo while one is open on its page,
	 * changed. An open one stays open, with the change in it; the previews that came or went are built once it closes.
	 */
	showChanges(canvas: HTMLElement | undefined, paper: HTMLElement | undefined): void {
		const blocks = this.active && this.activeBlocks();
		if (!blocks) return this.render(canvas, paper);
		this.showInActive?.(this.noteMarkApart ? withoutMark(blocks).editable : blocks);
		this.repaintPreviews();
		this.outdated = true;
	}

	/** Rebuilds the header/footer/note previews and wires in-place editing. */
	render(
		canvas: HTMLElement | undefined,
		paper: HTMLElement | undefined,
		keepEditor = false,
	): void {
		if (!canvas || !paper) return;
		this.outdated = false;
		// Collaborative pictures can arrive after the previews: the cache then revokes its URLs and
		// every picture repaints, these previews too (one subscription for the editor's cache).
		if (!this.watchingMedia) {
			this.watchingMedia = true;
			this.host.images().onChange(() => this.repaintPreviews());
		}
		const context = keepEditor ? this.headerContext : undefined;
		const selection = context ? this.active?.state.selection : undefined;
		if (!context) this.shownSection = this.host.sectionIndex?.() ?? 0;
		this.renderingContext = context ? { ...context, index: this.shownSection } : undefined;
		this.closeActive?.();
		this.headerEl?.remove();
		this.footerEl?.remove();
		this.notesEl?.remove();
		const model = storyPreview(this.host.model(), this.renderingContext);
		const locale = this.host.locale();
		this.headerEl =
			buildHeaderElement(model, locale, this.shownSection, this.pictureUrl) ?? undefined;
		this.footerEl =
			buildFooterElement(model, locale, this.shownSection, this.pictureUrl) ?? undefined;
		this.notesEl = buildNotesElement(model, locale, this.pictureUrl) ?? undefined;
		const editable = (blocks: readonly Block[]) => this.canEditStory(blocks);
		for (const [element, kind] of [
			[this.headerEl, 'headers'],
			[this.footerEl, 'footers'],
		] as const)
			if (element)
				attachHeaderFooterEditing(element, {
					content: (slot) =>
						effectiveHeaderFooter(this.host.model(), this.shownSection, kind, slot) ??
						effectiveHeaderFooter(model, this.shownSection, kind, slot),
					change: (slot, blocks) => this.updateHeaderFooter(kind, slot, blocks),
					editable,
					editor: {
						...this.editorOptions('header'),
						activate: (view) => {
							this.editorOptions('header').activate?.(view);
							const slot = view.dom.closest<HTMLElement>('[data-slot]')?.dataset
								.slot as HeaderFooterSlotName;
							this.headerContext = { kind, slot };
							this.host.refreshControls?.();
						},
					},
				});
		if (this.notesEl)
			attachNoteEditing(this.notesEl, {
				note: (kind, id) => {
					const current = this.host.model();
					return current[kind === 'footnote' ? 'footnotes' : 'endnotes']?.find(
						(note) => note.id === id,
					);
				},
				change: (kind, id, blocks) => this.updateNote(kind, id, blocks),
				editable,
				editor: {
					...this.editorOptions('note'),
					activate: (view) => {
						this.editorOptions('note').activate?.(view);
						const item = view.dom.closest<HTMLElement>('li[data-docx-note-id]');
						const kind = item?.dataset.docxNoteKind;
						if (item && (kind === 'footnote' || kind === 'endnote'))
							this.activeNote = { kind, id: item.dataset.docxNoteId ?? '' };
					},
				},
			});
		if (this.headerEl) canvas.insertBefore(this.headerEl, paper);
		if (this.footerEl) canvas.insertBefore(this.footerEl, paper.nextSibling);
		if (this.notesEl) canvas.insertBefore(this.notesEl, (this.footerEl ?? paper).nextSibling);
		if (context) {
			const root = context.kind === 'headers' ? this.headerEl : this.footerEl;
			root
				?.querySelector<HTMLElement>(`[data-slot="${context.slot}"]`)
				?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
			if (this.active && selection) {
				const size = this.active.state.doc.content.size;
				this.active.dispatch(
					this.active.state.tr.setSelection(
						selection instanceof NodeSelection &&
							this.active.state.doc.nodeAt(selection.from)?.type === selection.node.type
							? NodeSelection.create(this.active.state.doc, selection.from)
							: TextSelection.near(this.active.state.doc.resolve(Math.min(selection.from, size))),
					),
				);
			} else this.host.view()?.focus();
		}
		this.refreshReviewDisplay();
		this.renderingContext = undefined;
		this.host.refreshControls?.();
	}

	/** Inserts a footnote or endnote reference at the selection and opens the new note for typing. */
	insertNote(kind: NoteKind, canvas?: HTMLElement, paper?: HTMLElement): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		const { id } = insertNote(view, this.host.model(), kind);
		this.render(canvas, paper);
		const item = this.notesEl?.querySelector<HTMLElement>(
			`.dve-notes-${kind} li[data-docx-note-id="${id}"]`,
		);
		item?.scrollIntoView?.({ block: 'center' });
		item?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		this.host.edited();
	}

	/** References > Convert Notes, or Convert to Endnote/Footnote on one note's reference. */
	convertNotes(selection: NoteSelection): void {
		const view = this.host.view();
		if (!view?.editable || !this.host.canEditOutsideBody()) return;
		this.closeActive?.();
		const saved = this.host.savedModel?.();
		const ids = (notes: Note[] | undefined) => (notes ?? []).map((note) => note.id);
		const plan = convertNotesInView(view, this.host.model(), selection, {
			footnote: ids(saved?.footnotes),
			endnote: ids(saved?.endnotes),
		});
		if (plan.moved.size) this.host.edited();
		if (plan.skipped.length)
			this.host.reportError(
				new Error(
					`${plan.skipped.length} note(s) hold SmartArt, or drawings that the opened file does not have, and were not converted.`,
				),
			);
	}

	/** Adds the styles the story's last paste brought to the edit that stores the pasted text. */
	private withPastedStyles(tr: Transaction): Transaction {
		const styles = this.pastedStyles;
		this.pastedStyles = undefined;
		return styles ? tr.setDocAttribute('styleCatalogs', styles) : tr;
	}

	/** Replaces one footnote's or endnote's blocks. */
	private updateNote(kind: NoteKind, id: string, blocks: Block[]): void {
		const view = this.host.view();
		if (!view || !this.canEditStory(blocks)) return;
		const tr = notesTransaction(view.state, this.host.model(), kind, new Map([[id, blocks]]));
		view.dispatch(this.withPastedStyles(tr).setMeta(HEADER_FOOTER_INPUT, true));
	}

	/** Applies header/footer edits to every section slot that shares the edited part. */
	private updateHeaderFooter(
		kind: 'headers' | 'footers',
		slot: HeaderFooterSlotName,
		blocks: Block[],
	): void {
		const view = this.host.view();
		if (!view || !this.canEditStory(blocks)) return;
		const model = this.host.model();
		const tr = headerFooterTransaction(view.state, model, kind, slot, this.shownSection, blocks);
		// Each change of a selected drawing is undone by itself, as in the body; typing is grouped.
		const alone = this.active?.state.selection instanceof NodeSelection;
		const room = alone ? wordYjsPluginKey.getState(view.state) : undefined;
		room?.stopCapturing();
		if (alone) closeHistory(tr);
		view.dispatch(this.withPastedStyles(tr).setMeta(HEADER_FOOTER_INPUT, true));
		room?.stopCapturing();
	}

	/** The footnote or endnote whose text editor is open, or undefined. */
	activeNoteStory(): { kind: NoteKind; id: string } | undefined {
		if (!this.active || this.headerContext) return undefined;
		return this.activeNote;
	}

	/** The story key (`findStoryKey`) of the open header, footer or note editor. */
	activeStoryKey(): string | undefined {
		if (!this.active) return undefined;
		const context = this.headerContext;
		if (context)
			return headerFooterStoryKey(this.host.model(), context.kind, context.slot, this.shownSection);
		return this.activeNote && `${this.activeNote.kind}:${this.activeNote.id}`;
	}

	/**
	 * Find's way into a story on the continuous surface: shows the header or footer's section (or
	 * the note), opens its editor when editing is allowed and selects `from`..`to` in it.
	 */
	showStory(
		story: FindStory,
		from: number,
		to: number,
		canvas?: HTMLElement,
		paper?: HTMLElement,
	): void {
		const active = this.openFoundStory(story, canvas, paper);
		if (!active) return;
		const size = active.state.doc.content.size;
		const selection = TextSelection.create(
			active.state.doc,
			Math.min(from, size),
			Math.min(to, size),
		);
		active.dispatch(active.state.tr.setSelection(selection).scrollIntoView());
	}

	/** Shows a header, footer or note and opens its editor, which is returned when editing is allowed. */
	openFoundStory(
		story: FindStory,
		canvas?: HTMLElement,
		paper?: HTMLElement,
	): EditorView | undefined {
		const view = this.host.view();
		if (!view) return undefined;
		this.closeActive?.();
		let target: HTMLElement | null | undefined;
		if (story.kind === 'header' || story.kind === 'footer') {
			if (this.shownSection !== story.sectionIndex || !this.headerEl)
				selectSectionStart(view, this.host.model(), story.sectionIndex);
			this.render(canvas, paper);
			const root = story.kind === 'header' ? this.headerEl : this.footerEl;
			target = root?.querySelector<HTMLElement>(`[data-slot="${story.slot}"]`);
		} else if (story.kind === 'footnote' || story.kind === 'endnote')
			target = [
				...(this.notesEl?.querySelectorAll<HTMLElement>(
					`li[data-docx-note-kind="${story.kind}"]`,
				) ?? []),
			].find((item) => item.dataset.docxNoteId === story.id);
		target?.scrollIntoView?.({ block: 'center' });
		target?.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		return this.active;
	}
}
