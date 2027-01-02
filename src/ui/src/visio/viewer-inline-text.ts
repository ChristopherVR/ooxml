import { markEditedText } from './edited-text';
import { canShowFormats, hasOwnFormats } from './formatted-text-look';
import { InlineTextClipboard, typeInField } from './inline-text-clipboard';
import { correctEditedText, type TextReplacementOptions } from 'ooxml-core/text';
import { canEditDiagram } from './controller';
import { visioFontStack } from './font-stack';
import { mixedFontRise } from './paragraph-layout';
import type { VisioEdit, VisioPage, VisioShape } from 'ooxml-core/visio';
import {
	editErrorMessage,
	isEditCancellation,
	isEditLimit,
	isEditTimeout,
	VISIO_MAX_FORMAT_SPANS,
	visioDraftShape,
	visioFormatChanges,
	visioFormatRange,
	visioFormattedSpansShape,
	visioMaxFormatChanges,
	type VisioFormattedSpan,
	visioTextDraftEdit,
	visioTextShape,
} from 'ooxml-core/visio/ui';
import type { ViewerController, ViewerState } from './controller';
import { canvasMayTakeFocus, KeptText, TYPED_TEXT_KEPT } from './kept-text';
import type { TextEditOutcome } from './text-edit-outcome';
import { type FormattedInsert, TypedTextFormat, type TypedPatch } from './typed-text-format';
import type { FormattedTextBox } from './viewer-formatted-text';

/** The box for text with several formats, once it was needed. */
let FormattedText: typeof FormattedTextBox | undefined;

export const TYPED_FORMAT_MESSAGE = 'The text you type next takes this format.';
export const TYPED_FORMAT_REFUSED = 'The text was saved without the format chosen while typing.';

export interface InlineTextSelection {
	shapeId: string;
	start: number;
	end: number;
	saved: boolean;
}
const FORMAT_KEYS: Readonly<Record<string, 'bold' | 'italic' | 'underline'>> = {
	b: 'bold',
	i: 'italic',
	u: 'underline',
};

/** Text with several formats, a stencil shape's inherited text too, keeps them when it is edited. */
const keepsRuns = (shape: VisioShape) => shape.text.runs.length > 1;

interface Session {
	pageId: string;
	shapeId: string;
	selected: NonNullable<ViewerState['selectedShape']>;
	initial: string;
	/** The loaded source; a different file ends the session without saving. */
	generation: number;
	document: ViewerState['document'];
	group: SVGGElement | null;
	/** Set while the edits that store the typed formats run, to the text they were made for. */
	storing?: string;
	/** Opened again with text the drawing's size refused; after a second refusal it is kept. */
	reopened?: boolean;
}

/**
 * Visio's in-place text editing: double-click a shape, press F2 or start typing with one shape
 * selected, and its text becomes editable where it is drawn. Esc, clicking elsewhere on the canvas
 * or selecting something else saves the change as one undoable edit (as in Visio, Esc keeps what
 * you typed); Enter starts a new line. Ribbon commands leave the editor open, and the draft
 * survives other edits to the same drawing. Character and paragraph commands format the selected
 * text, and a character command at the insertion point the text typed next. The editor is a plain
 * textarea (`#edit-text`), so Insert Symbol, Field and Spelling work on it. It shows text of one style
 * itself; text with several formats is shown and typed in a box in front of it
 * (`viewer-formatted-text.ts`), which is loaded for the first such text.
 */
export class ViewerInlineText {
	readonly input: HTMLTextAreaElement;
	#session: Session | undefined;
	#format: TypedTextFormat;
	#selected: () => void = () => {};
	/** In front of the textarea while the text has several formats. */
	#formatted: FormattedTextBox | undefined;
	/** A character is being composed in the textarea, which stays until that is done. */
	#composing = false;
	#request = 0;
	#inflight: Promise<TextEditOutcome> | undefined;
	/**
	 * A draft dropped by a source change or by the drawing turning read-only, reported once by the
	 * next commit and never applied.
	 */
	#stale: { session: Session; text: string; reason: 'stale-document' | 'read-only' } | undefined;
	/** Copy, cut and paste of the text being edited. */
	readonly clipboard: InlineTextClipboard;
	/** Text refused for the drawing's size that could not go back in its box. */
	readonly #kept = new KeptText();
	constructor(
		private readonly viewport: HTMLElement,
		private readonly controller: ViewerController,
		private readonly announce: (message: string) => void,
	) {
		const doc = viewport.ownerDocument;
		this.input = doc.createElement('textarea');
		this.input.id = 'edit-text';
		this.input.className = 'inline-text';
		this.input.spellcheck = true;
		this.input.hidden = true;
		this.input.setAttribute('aria-label', 'Shape text');
		this.#format = new TypedTextFormat(this.input);
		this.clipboard = new InlineTextClipboard({
			input: this.input,
			session: () => this.#session,
			shape: () => {
				const stored = this.#stored();
				return stored && this.draftShape(stored);
			},
			prepare: () => this.#loadBox(),
			insert: (pasted) => this.#insert(pasted),
			announce,
		});
	}
	/** The browser's spell checker underlines mistakes while editing (Options > Proofing). */
	set spellcheck(value: boolean) {
		this.input.spellcheck = value;
		if (this.#formatted) this.#formatted.box.spellcheck = value;
	}
	/** What shows the text now. */
	get #view(): HTMLElement {
		return this.#formatted?.box ?? this.input;
	}
	/** Whether the editor grows with text taller than the shape (Options > Advanced). */
	autoSize = true;
	autoCorrect: TextReplacementOptions = { commonTypos: false, symbols: false };
	/**
	 * Told where the text selection is (viewport pixels, top centre of the editor) when it is
	 * non-empty, or `undefined` when it collapses: the Mini Toolbar follows it.
	 */
	onSelection: ((at: { x: number; y: number } | undefined) => void) | undefined;
	/** Ctrl+B, Ctrl+I and Ctrl+U while typing. */
	onFormat: ((property: 'bold' | 'italic' | 'underline') => void) | undefined;
	/** Shift+F7 while typing. */
	onThesaurus: (() => void) | undefined;
	/** The format of the text typed next may have changed: the insertion point moved, or a command. */
	onCaret: (() => void) | undefined;
	get editing(): boolean {
		return !!this.#session;
	}
	/** The selected part of the text being edited; `saved` is false while typing is not stored yet. */
	get selection(): InlineTextSelection | undefined {
		const session = this.#session;
		return (
			session && {
				shapeId: session.shapeId,
				start: this.input.selectionStart,
				end: this.input.selectionEnd,
				saved: !this.#dirty(session),
			}
		);
	}
	#dirty(session: Session): boolean {
		return this.input.value !== session.initial || this.#format.waiting;
	}
	/** The character format chosen for the text typed next, over that of the character before it. */
	get caretFormat(): TypedPatch | undefined {
		return this.#session && this.#format.caret;
	}
	focus(): void {
		if (this.#session) this.#view.focus({ preventScroll: true });
	}
	/** Copy or cut the selected text, as the keys for it do; false when none is selected. */
	copySelection(operation: 'copy' | 'cut'): boolean {
		const { input } = this;
		if (!this.#session || input.selectionStart === input.selectionEnd) return false;
		this.focus();
		this.clipboard.run(operation);
		return true;
	}
	/** Give the text typed next a character format, and go back to typing. */
	formatCaret(patch: TypedPatch): void {
		if (!this.#session) return;
		this.#format.choose(patch);
		this.input.focus({ preventScroll: true });
		this.announce(TYPED_FORMAT_MESSAGE);
		this.onCaret?.();
	}
	/** `stored`, the shape being edited, with what was typed so far and its formats. */
	draftShape(stored: VisioShape): VisioShape {
		return this.#draftShape(stored, this.input.value, this.#format.spans);
	}
	#draftShape(stored: VisioShape, draft: string, spans: readonly VisioFormattedSpan[]) {
		const ranges = !!stored.text.fields?.length || keepsRuns(stored);
		const typed =
			draft === stored.text.plainText
				? stored
				: visioDraftShape(
						stored,
						{ type: ranges ? 'replace-text-ranges' : 'replace-plain-text' },
						draft,
					);
		return visioFormattedSpansShape(typed, spans);
	}
	/** The edits that store what was typed so far, corrected, while the editor stays open. */
	takeDraft(page: VisioPage): VisioEdit[] | undefined {
		const { input } = this;
		const session = this.#session;
		if (!session || !this.#dirty(session)) return undefined;
		const { text, spans, at } = this.#corrected(session, input.value, this.#format.spans, [
			input.selectionStart,
			input.selectionEnd,
		]);
		if (text !== input.value) {
			input.value = text;
			input.setSelectionRange(at[0]!, at[1]!);
			this.#format.replace(spans);
		}
		const edits = this.#draftEdits(page, session.shapeId, text, spans);
		session.storing = text;
		return edits.length ? edits : undefined;
	}
	/** What was typed after AutoCorrect, with the formatted spans and `offsets` moved along. */
	#corrected(
		session: Session,
		draft: string,
		spans: readonly VisioFormattedSpan[],
		offsets: number[] = [],
	) {
		const at = [...offsets, ...spans.flatMap(({ start, end }) => [start, end])];
		const text = correctEditedText(draft, session.initial, this.autoCorrect, at);
		const moved = spans.map((span, index) => ({
			...span,
			start: at[offsets.length + index * 2]!,
			end: at[offsets.length + index * 2 + 1]!,
		}));
		return {
			text,
			at,
			spans: moved.filter(({ start, end, paragraph }) => paragraph || end > start),
		};
	}
	#draftEdits(
		page: VisioPage,
		shapeId: string,
		draft: string,
		spans: readonly VisioFormattedSpan[],
	): VisioEdit[] {
		const typed = this.#draftEdit(page, shapeId, draft);
		const edits: VisioEdit[] = typed ? [typed] : [];
		const stored = spans.length ? visioTextShape(page, shapeId) : undefined;
		if (!stored) return edits;
		const shape = this.#draftShape(stored, draft, []);
		for (const { start, end, patch } of visioFormatChanges(shape, spans))
			edits.push({
				type: 'format-text',
				pageId: page.id,
				shapeId,
				...patch,
				range: visioFormatRange(shape, start, end),
			});
		return edits;
	}
	/** Text with several formats keeps them: only the changed span is replaced. */
	#draftEdit(page: VisioPage, shapeId: string, draft: string) {
		const shape = visioTextShape(page, shapeId);
		return visioTextDraftEdit(
			page,
			shapeId,
			draft,
			shape && keepsRuns(shape) ? { ranges: true } : {},
		);
	}
	wire(): () => void {
		const Abort = this.viewport.ownerDocument.defaultView?.AbortController ?? AbortController;
		const events = new Abort();
		const options = { signal: events.signal };
		const input = this.input;
		input.addEventListener(
			'input',
			() => {
				this.#format.follow();
				caret = input.selectionStart;
				this.#showFormats();
				this.#layout();
			},
			options,
		);
		for (const name of ['compositionstart', 'compositionend'])
			input.addEventListener(
				name,
				() => {
					this.#composing = name === 'compositionstart';
					if (this.#composing) return;
					this.#showFormats();
					this.#layout();
				},
				options,
			);
		/** Where the insertion point was last seen; typing moves it without changing its format. */
		let caret = -1;
		const selection = () => {
			if (input.selectionStart !== input.selectionEnd) void this.clipboard.load();
			if (this.#session && input.selectionStart === input.selectionEnd) {
				this.#format.follow();
				if (caret !== input.selectionStart) {
					caret = input.selectionStart;
					this.onCaret?.();
				}
			}
			if (!this.onSelection) return;
			if (input.selectionStart === input.selectionEnd) return this.onSelection(undefined);
			const rect = input.getBoundingClientRect();
			this.onSelection({ x: rect.left + rect.width / 2, y: rect.top });
		};
		for (const name of ['select', 'mouseup', 'keyup'])
			input.addEventListener(name, selection, options);
		for (const name of ['copy', 'cut', 'paste'] as const)
			input.addEventListener(name, (event) => this.clipboard.handle(event), options);
		this.#selected = selection;
		input.addEventListener('keydown', (event) => this.#key(event), options);
		// A click inside the editor stays in it; a click elsewhere on the canvas saves, as in Visio.
		for (const name of ['pointerdown', 'click', 'dblclick', 'contextmenu'])
			input.addEventListener(name, (event) => event.stopPropagation(), options);
		this.viewport.addEventListener(
			'pointerdown',
			(event) => {
				if (this.#session && !this.#holds(event.target)) void this.commit(false);
			},
			{ ...options, capture: true },
		);
		const unregister = this.controller.registerTextCommitter(() => this.commitDraft(false));
		return () => {
			events.abort();
			unregister();
			++this.#request;
			this.#stale = undefined;
			this.#kept.clear();
			this.#close();
			input.remove();
		};
	}
	#holds(target: EventTarget | null): boolean {
		return target === this.input || !!this.#formatted?.box.contains(target as Node | null);
	}
	#key(event: KeyboardEvent): void {
		// The canvas shortcuts (Delete, arrows, tools) must not act while typing.
		event.stopPropagation();
		if (event.isComposing) return;
		this.clipboard.key(event);
		if (event.key === 'Escape' || (event.key === 'Enter' && (event.ctrlKey || event.metaKey))) {
			event.preventDefault();
			void this.commit(true);
		} else if ((event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey) {
			const property = FORMAT_KEYS[event.key.toLowerCase()];
			if (!property || !this.onFormat) return;
			event.preventDefault();
			this.onFormat(property);
		} else if (event.key === 'F7' && event.shiftKey && this.onThesaurus) {
			event.preventDefault();
			this.onThesaurus();
		}
	}
	/**
	 * Show the text as typed so far in its formats. A text of one format stays in the textarea; once a
	 * text had several, or is about to (`coming`), it stays in the box until the edit ends.
	 */
	#showFormats(coming = false): void {
		const session = this.#session;
		if (!session || this.#composing) return;
		const { state } = this.controller;
		const stored = this.#stored();
		if (!stored) return;
		const { value } = this.input;
		// Asking for the draft of a long text costs more than looking whether it can have formats.
		if (!this.#formatted && !coming && !this.#format.waiting && !hasOwnFormats(stored.text)) return;
		const { text } = this.#draftShape(stored, value, this.#format.spans);
		if (!this.#formatted) {
			if (coming ? !canShowFormats(text) : !hasOwnFormats(text)) return;
			if (!FormattedText) return void this.#loadFormatted(session);
			const focused = (this.input.getRootNode() as ShadowRoot).activeElement === this.input;
			this.#formatted = new FormattedText({
				source: this.input,
				spans: () => this.#format.spans,
				restored: (spans) => {
					this.#format.replace(spans);
					this.#showFormats();
					this.#layout();
					this.onCaret?.();
				},
				key: (event) => this.#key(event),
				clipboard: (event) => this.clipboard.handle(event),
				selected: () => this.#selected(),
			});
			this.#style(stored, state.zoom || 1);
			this.#formatted.show(text, this.#scale(stored, state.zoom || 1));
			this.#formatted.open(this.viewport, focused);
			return;
		}
		this.#formatted.show(text, this.#scale(stored, state.zoom || 1));
	}
	async #loadBox(): Promise<void> {
		try {
			if (!FormattedText)
				({ FormattedTextBox: FormattedText } = await import('./viewer-formatted-text'));
		} catch {
			// Offline before it was ever loaded: the textarea does the work.
		}
	}
	async #loadFormatted(session: Session): Promise<void> {
		await this.#loadBox();
		if (!FormattedText || this.#session !== session) return;
		this.#showFormats();
		this.#layout();
	}
	/** The shape being edited, as it is stored. */
	#stored(): VisioShape | undefined {
		const session = this.#session;
		const page = this.controller.state.document?.pages.find((item) => item.id === session?.pageId);
		return session && page && visioTextShape(page, session.shapeId);
	}
	/**
	 * Whether one change can store these formats with those that wait already; `none` when the text
	 * looks that way without them.
	 */
	#storable(stored: VisioShape, { start, end, text, spans }: FormattedInsert): boolean | 'none' {
		const { value } = this.input;
		const { waiting } = this.#format;
		const others = waiting ? this.#format.spans : [];
		// Counted first: working out the commands of a hostile paste would take long as well.
		const parts = [...others, ...spans].filter((span) => !span.paragraph);
		if (parts.length > VISIO_MAX_FORMAT_SPANS) return false;
		const changes = (draft: string, formats: readonly VisioFormattedSpan[]) =>
			visioFormatChanges(this.#draftShape(stored, draft, []), formats).length;
		const own = changes(value.slice(0, start) + text + value.slice(end), spans);
		if (!own && !waiting) return 'none';
		const limit = visioMaxFormatChanges(this.controller.state.document!);
		return own + (waiting ? changes(value, others) : 0) <= limit;
	}
	/**
	 * Put text in with its formats, which are stored with it. Text that looks like what is around it
	 * goes in as typed text. False when it has more formats than one change can store, and went in
	 * without them.
	 */
	#insert(pasted: FormattedInsert): boolean {
		const { input } = this;
		const stored = this.#stored();
		const kept = !pasted.spans.length || !stored || this.#storable(stored, pasted);
		const spans = kept === true ? pasted.spans : [];
		if (spans.length) this.#showFormats(true);
		const box = this.#formatted;
		this.#format.insert({ ...pasted, spans }, () => {
			if (box) box.insert(pasted.start, pasted.end, pasted.text);
			else typeInField(input, pasted);
		});
		this.focus();
		this.#selected();
		return !!kept;
	}
	/** Pixels to an inch, more than the zoom where text would be too small to type in. */
	#scale({ text }: VisioShape, zoom: number): number {
		return Math.max(96 * zoom, 8 / (text.fontSize || 12 / 72));
	}
	/**
	 * Start editing the one selected shape's text. `typed` replaces the text with a typed character,
	 * as typing on a selected shape does in Visio. Text kept for the shape (`#restore`) comes back
	 * otherwise. False when the selection has no editable text.
	 */
	start(typed?: string): boolean {
		const state = this.controller.state;
		const page = state.document?.pages[state.pageIndex];
		const selected = state.selectedShape;
		if (this.#session) {
			this.input.focus();
			return true;
		}
		this.#composing = false;
		if (!page || !selected || state.selectedShapes.length !== 1) {
			this.announce('Select one shape to edit its text.');
			return false;
		}
		if (!canEditDiagram(state) || state.edit.busy || state.loading) {
			this.announce('This drawing cannot be edited.');
			return false;
		}
		const shape = visioTextShape(page, selected.id);
		if (!shape) return false;
		const group = this.viewport.querySelector<SVGGElement>(
			`svg.paper [data-shape-id="${CSS.escape(shape.id)}"]`,
		);
		const initial = shape.text?.plainText ?? '';
		this.#stale = undefined;
		void this.clipboard.open();
		this.#session = {
			pageId: page.id,
			shapeId: shape.id,
			selected,
			initial,
			generation: this.controller.sourceGeneration,
			document: state.document,
			group,
		};
		markEditedText(group, true);
		// Selection handles step aside while typing, as in Visio.
		this.viewport.dataset.textEditing = '';
		this.#style(shape, state.zoom || 1);
		const kept =
			typed === undefined
				? this.#kept.take(this.controller.sourceGeneration, page.id, shape.id)
				: undefined;
		this.input.value = typed ?? kept?.text ?? initial;
		this.#format.reset();
		this.input.hidden = false;
		this.viewport.append(this.input);
		this.#layout();
		this.input.focus({ preventScroll: true });
		const end = this.input.value.length;
		this.input.setSelectionRange(end, end);
		if (kept) this.#format.replace(kept.spans);
		this.#showFormats();
		this.#layout();
		this.onCaret?.();
		return true;
	}
	/** Save the draft as one edit; `focusCanvas` returns keyboard focus to the drawing. */
	async commit(focusCanvas: boolean): Promise<void> {
		await this.commitDraft(focusCanvas);
	}
	/**
	 * Save the draft and resolve once its edit completed. A commit already in flight (a blur, Esc
	 * or tool change got there first) is awaited rather than repeated; with no draft the outcome is
	 * `unchanged`. The draft is bound to the document it was typed in and never applied to another.
	 */
	commitDraft(focusCanvas = false): Promise<TextEditOutcome> {
		if (!this.#session) {
			if (this.#inflight) return this.#inflight;
			const stale = this.#stale;
			this.#stale = undefined;
			return Promise.resolve(
				!stale
					? this.#outcome('unchanged')
					: stale.reason === 'read-only'
						? this.#outcome(
								'refused',
								{ reason: 'read-only', message: 'The drawing is read-only.', text: stale.text },
								stale.session,
							)
						: this.#outcome(
								'cancelled',
								{ reason: 'stale-document', text: stale.text },
								stale.session,
							),
			);
		}
		const run = this.#commit(focusCanvas);
		this.#inflight = run;
		void run.then(() => {
			if (this.#inflight === run) this.#inflight = undefined;
		});
		return run;
	}
	#outcome<S extends TextEditOutcome['status']>(
		status: S,
		extra: Record<string, unknown> = {},
		session?: Session,
	): TextEditOutcome {
		// A destroyed controller has no generations to report.
		const alive = !this.controller.destroyed;
		const generations = {
			sourceGeneration: session?.generation ?? (alive ? this.controller.sourceGeneration : -1),
			documentGeneration: alive ? this.controller.documentGeneration : -1,
			...(session ? { pageId: session.pageId, shapeId: session.shapeId } : {}),
		};
		return {
			status,
			...(status === 'unchanged' ? { reason: 'no-draft' } : {}),
			...generations,
			...extra,
		} as TextEditOutcome;
	}
	async #commit(focusCanvas: boolean): Promise<TextEditOutcome> {
		const session = this.#session!;
		const draft = this.input.value;
		const unchanged = !this.#dirty(session);
		const formats = this.#format.spans;
		if (!this.controller.canEdit) {
			this.#close();
			return this.#outcome(
				'refused',
				{ reason: 'read-only', message: 'The drawing is read-only.', text: draft },
				session,
			);
		}
		this.#close();
		if (focusCanvas) this.viewport.focus({ preventScroll: true });
		const state = this.controller.state;
		const page = state.document?.pages.find((item) => item.id === session.pageId);
		if (!page || this.controller.sourceGeneration !== session.generation)
			return this.#outcome('cancelled', { reason: 'stale-document', text: draft }, session);
		if (unchanged) return this.#outcome('unchanged', { reason: 'same-text' }, session);
		const request = ++this.#request;
		try {
			const { text: corrected, spans } = this.#corrected(session, draft, formats);
			const edits = this.#draftEdits(page, session.shapeId, corrected, spans);
			if (!edits.length) return this.#outcome('unchanged', { reason: 'same-text' }, session);
			await this.#store(edits, session);
			// Another source took over while the edit ran: report it as the old document's.
			if (this.controller.sourceGeneration !== session.generation)
				return this.#outcome('cancelled', { reason: 'stale-document', text: draft }, session);
			this.#kept.take(session.generation, session.pageId, session.shapeId);
			return this.#outcome('committed', { text: corrected }, session);
		} catch (error) {
			if (isEditCancellation(error)) {
				const reason = this.controller.destroyed ? 'destroyed' : 'superseded';
				return this.#outcome('cancelled', { reason, text: draft }, session);
			}
			const message = editErrorMessage(error);
			if (request === this.#request) {
				const kept = isEditLimit(error) && this.#restore(session, draft, formats) === 'kept';
				this.announce(kept ? `${message} ${TYPED_TEXT_KEPT}` : message);
			}
			return this.#outcome('refused', { reason: 'rejected', message, text: draft }, session);
		}
	}
	/**
	 * Keep text from being lost when the edit was too much for this drawing: it goes back in its box,
	 * or, when the user went on to something else meanwhile (another shape, page or control), waits
	 * until the text of its shape is edited again.
	 */
	#restore(
		session: Session,
		text: string,
		spans: readonly VisioFormattedSpan[],
	): 'reopened' | 'kept' | 'lost' {
		const { state, sourceGeneration } = this.controller;
		if (sourceGeneration !== session.generation) return 'lost';
		const { selectedShapes: selected } = state;
		if (
			!session.reopened &&
			!this.#session &&
			state.document?.pages[state.pageIndex]?.id === session.pageId &&
			(!selected.length || (selected.length === 1 && selected[0]!.id === session.shapeId)) &&
			canvasMayTakeFocus(this.viewport)
		) {
			if (!selected.length) this.controller.selectShape(session.selected);
			if (this.start(text)) {
				this.#session!.reopened = true;
				this.#format.replace(spans);
				return 'reopened';
			}
		}
		this.#kept.keep(session.generation, session.pageId, session.shapeId, { text, spans });
		return 'kept';
	}
	/** Store the text with its formats, or alone where the shape refuses them or they take too long. */
	async #store(edits: VisioEdit[], session: Session): Promise<void> {
		try {
			await this.controller.applyEdits(edits);
		} catch (error) {
			const text = edits.filter((edit) => edit.type !== 'format-text');
			if (
				isEditCancellation(error) ||
				(isEditLimit(error) && !isEditTimeout(error)) ||
				!text.length ||
				text.length === edits.length ||
				this.controller.sourceGeneration !== session.generation
			)
				throw error;
			await this.controller.applyEdits(text);
			this.announce(TYPED_FORMAT_REFUSED);
		}
	}
	/**
	 * Selecting something else or changing page saves; another edit to the same drawing (formatting,
	 * a move, undo) keeps the draft on the redrawn shape; a different file discards it.
	 */
	render(state: ViewerState): void {
		const session = this.#session;
		if (!session) return;
		if (!this.controller.canEdit) {
			this.#keepDraft(session, 'read-only');
			this.#close();
			return;
		}
		const page = state.document?.pages[state.pageIndex];
		const shape = page?.id === session.pageId ? visioTextShape(page, session.shapeId) : undefined;
		if (this.controller.sourceGeneration !== session.generation || !state.document) {
			// Keep what was typed so a Save racing the switch can recover it; it is never applied.
			this.#keepDraft(session, 'stale-document');
			this.#close();
			return;
		}
		if (
			!shape ||
			state.selectedShapes.length !== 1 ||
			state.selectedShape?.id !== session.shapeId
		) {
			void this.commit(false);
			return;
		}
		if (state.document !== session.document) {
			const typed = this.input.value;
			const stored = session.storing === typed && shape.text.plainText === typed;
			const dirty = !stored && this.#dirty(session);
			session.document = state.document;
			session.initial = shape.text.plainText;
			if (!dirty && session.initial !== typed) {
				this.input.value = session.initial;
				this.#format.reset();
			} else if (!dirty) this.#format.replace([]);
			session.group = this.viewport.querySelector<SVGGElement>(
				`svg.paper [data-shape-id="${CSS.escape(shape.id)}"]`,
			);
			markEditedText(session.group, true);
			this.#style(shape, state.zoom || 1);
		} else if (!session.group?.isConnected) {
			// The same drawing redrawn (webfonts arrived): hide the shape's own text again.
			session.group = this.viewport.querySelector<SVGGElement>(
				`svg.paper [data-shape-id="${CSS.escape(shape.id)}"]`,
			);
			markEditedText(session.group, true);
		}
		// Edits that were refused left the typed formats waiting.
		if (!state.edit.busy) delete session.storing;
		// Redrawing the page replaces the canvas content, the editor with it: put it back as it was.
		if (!this.input.isConnected) {
			const { selectionStart, selectionEnd } = this.input;
			this.viewport.append(this.input);
			this.#formatted?.open(this.viewport, false);
			this.viewport.dataset.textEditing = '';
			this.input.setSelectionRange(selectionStart, selectionEnd);
			this.input.focus({ preventScroll: true });
		}
		this.#showFormats();
		this.#layout();
	}
	/** Remember a typed draft that is being dropped so the next commit can hand its text back. */
	#keepDraft(session: Session, reason: 'stale-document' | 'read-only'): void {
		if (this.#dirty(session)) this.#stale = { session, text: this.input.value, reason };
	}
	#close(): void {
		const session = this.#session;
		const selected = this.input.selectionStart !== this.input.selectionEnd;
		this.#session = undefined;
		markEditedText(session?.group, false);
		delete this.viewport.dataset.textEditing;
		this.#formatted?.close();
		this.#formatted = undefined;
		this.input.hidden = true;
		this.input.remove();
		if (!session || this.controller.destroyed) return;
		if (selected) this.onSelection?.(undefined);
		this.onCaret?.();
	}
	/** Match the shape's text: family, size at this zoom, colour and alignment. */
	#style(shape: VisioShape, zoom: number): void {
		const text = shape.text;
		const style = this.input.style;
		style.fontFamily = text?.fontFamily ? visioFontStack(text.fontFamily, text.fallbackFont) : '';
		const inches = text?.fontSize || 12 / 72;
		const size = inches * this.#scale(shape, zoom);
		style.fontSize = `${size}px`;
		// The height of the drawing's own lines, scaled as the text is where that has a minimum size.
		// Lines that lie on top of each other are not edited so.
		const { lineSpacing: spacing, direction } = text?.paragraphs?.[0] ?? {};
		style.lineHeight = !spacing?.value
			? ''
			: spacing.kind === 'exact'
				? `${(spacing.value / inches) * size}px`
				: String(spacing.value * mixedFontRise(text!));
		style.color = text?.color ?? '';
		style.direction = direction ?? '';
		// Left is where a line starts: the right side of right-to-left text.
		const align = text?.horizontalAlign ?? 'center';
		style.textAlign =
			direction !== 'rtl' ? align : ({ left: 'right', right: 'left' }[align as string] ?? align);
		this.input.dataset.verticalAlign = text?.verticalAlign ?? 'middle';
		style.writingMode = text?.vertical ? 'vertical-rl' : '';
	}
	/** Cover the shape's drawn box and keep the text vertically placed as the shape aligns it. */
	#layout(): void {
		const session = this.#session;
		if (!session) return;
		if (!this.controller.canEdit) {
			this.#keepDraft(session, 'read-only');
			this.#close();
			return;
		}
		const box = this.viewport.getBoundingClientRect();
		const rect = session.group?.getBoundingClientRect();
		const width = Math.max(48, rect?.width ?? 160);
		const height = Math.max(24, rect?.height ?? 48);
		const left = (rect ? rect.left - box.left : 16) + this.viewport.scrollLeft;
		const top = (rect ? rect.top - box.top : 16) + this.viewport.scrollTop;
		const view = this.#view;
		const style = view.style;
		if (view !== this.input) style.cssText = this.input.style.cssText;
		// The lines of vertical text follow each other from the right of the box to its left.
		const vertical = !!style.writingMode;
		style.left = `${left}px`;
		style.top = `${top}px`;
		style.width = `${width}px`;
		style.height = `${height}px`;
		style.padding = vertical ? '4px 0' : '';
		style.overflowX = style.overflowY = '';
		if (!this.autoSize) {
			// Keep the shape's own frame and let longer text scroll inside it.
			style[vertical ? 'overflowX' : 'overflowY'] = 'auto';
			if (view !== this.input) this.input.style.cssText = style.cssText;
			return;
		}
		// Measure the text alone (no padding, no height), then pad it to the shape's alignment.
		const [size, room] = vertical ? (['width', width] as const) : (['height', height] as const);
		style[size] = '0px';
		const content = vertical ? view.scrollWidth : view.scrollHeight;
		const free = Math.max(0, room - content);
		style[size] = `${Math.max(room, content)}px`;
		const align = this.input.dataset.verticalAlign;
		const before = align === 'top' ? 0 : align === 'bottom' ? free : free / 2;
		style[vertical ? 'paddingRight' : 'paddingTop'] = `${before}px`;
		// Text taller than the shape grows the frame the way the shape will: around its middle,
		// or away from the edge the text is aligned to. A shape sized by its text takes that size
		// when the edit is saved.
		const extra = Math.max(0, content - room);
		const above = align === 'top' ? 0 : align === 'bottom' ? extra : extra / 2;
		if (vertical) style.left = `${left - (extra - above)}px`;
		else style.top = `${top - above}px`;
		// The textarea stays where the text is: the Mini Toolbar and dialogs stand beside it.
		if (view !== this.input) this.input.style.cssText = style.cssText;
	}
}
