import { html, nothing, type TemplateResult } from 'lit';
import { ifDefined } from 'lit/directives/if-defined.js';
import { repeat } from 'lit/directives/repeat.js';
import { OfficeElement, controlStyles, flag } from '../base';
import { definer, present } from '../registry';
import css from './comments-pane.css?raw';
import type { PeopleDirectoryProvider, PersonRecord } from 'ooxml-core/embedding';
import type { CommentFormatEdit } from './format-edit';
import { commentSegments } from './mentions';
import {
	DEFAULT_COMMENTS_LABELS,
	commentInitials,
	formatCommentTime,
	type OfficeComment,
	type OfficeCommentBlock,
	type OfficeCommentHighlight,
	type OfficeCommentRun,
	type OfficeCommentThread,
	type OfficeCommentsClassNames,
	type OfficeCommentsLabels,
} from './types';

/** Draws the next piece of a comment's text. */
type MarkText = (text: string) => unknown;
/** Counts the line break between paragraphs in the comment's plain text, which nothing draws. */
function lineEnd(next: MarkText): typeof nothing {
	next('\n');
	return nothing;
}

/** The style of an avatar: its colour, when that is one value and ends nothing in the text. */
const avatarStyle = (color = ''): string | typeof nothing =>
	/^[\w\s#%.,()/+-]+$/u.test(color) ? `background-color:${color}` : nothing;

/** The new comment and the edit; a reply is known by its thread. */
const NEW = 'new';
const EDIT = 'edit';
const replyTo = (threadId: string): string => `reply:${threadId}`;

const INTERACTIVE = new Set(['BUTTON', 'TEXTAREA', 'INPUT', 'A', 'SELECT']);

/**
 * `<office-ui-comments-pane>`: Office's comments pane, one UX for Word, Excel and PowerPoint.
 * Threads show each comment's avatar initials, author, time and text, with Reply,
 * Resolve/Reopen, Edit (own comments, by `currentAuthor`) and Delete, under a new-comment box.
 * The pane never changes its threads: every action is an event and the product sets `threads`
 * again. Arrow keys, Home and End move between threads; Enter or Space (or a click) selects one
 * (`thread-select`) so the product can go to its anchor. Escape is left to the host.
 *
 * `checkLink` gives the target a typed address stands for, or undefined when it may not be one.
 * `people` is the host's directory: with it and `labels.mentions`, `@` in a box offers its people,
 * and `mentionLink` gives the link that a picked person's name gets, if any.
 *
 * Properties: `threads`, `activeThreadId`, `readOnly` (controls shown but disabled),
 * `highlight` (a part of a comment's text to mark; `revealHighlight()` scrolls to it),
 * `listOnly` (no composer, replies or actions: a navigation list), `closable`, `addDisabled`,
 * `currentAuthor`, `canResolve` and `canDelete` (host hooks; a control they refuse is left out),
 * `checkEdit` (host hook: why an edit cannot be saved; the draft stays open),
 * `labels` (partial, English defaults), `classNames` (product hook classes),
 * `locale` (time formatting). Events (bubbling, composed): `comment-add` `{ text, runs? }`,
 * `comment-reply` `{ threadId, text, runs? }`, `comment-edit` `{ threadId, commentId, text, runs? }`,
 * `comment-delete` `{ threadId, commentId }`, `thread-resolve`, `thread-reopen` and
 * `thread-select` `{ threadId }`, `comments-close`.
 */
export class OfficeUiCommentsPane extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = {
		threads: { attribute: false },
		activeThreadId: { attribute: 'active-thread-id', type: String },
		highlight: { attribute: false },
		readOnly: { attribute: 'read-only', ...flag },
		listOnly: { attribute: 'list-only', ...flag },
		closable: flag,
		addDisabled: { attribute: 'add-disabled', ...flag },
		currentAuthor: { attribute: 'current-author', type: String },
		canResolve: { attribute: false },
		canDelete: { attribute: false },
		checkEdit: { attribute: false },
		checkLink: { attribute: false },
		people: { attribute: false },
		mentionLink: { attribute: false },
		labels: { attribute: false },
		classNames: { attribute: false },
		locale: { type: String },
	};
	declare threads: readonly OfficeCommentThread[];
	declare activeThreadId: string | null;
	declare highlight: OfficeCommentHighlight | null;
	declare readOnly: boolean;
	declare listOnly: boolean;
	declare closable: boolean;
	declare addDisabled: boolean;
	declare currentAuthor: string | null;
	/** Whether a thread offers Resolve or Reopen; omitted, every thread does. */
	declare canResolve: ((thread: OfficeCommentThread) => boolean) | null;
	/** Whether a comment offers Delete; omitted, every comment does. */
	declare canDelete: ((thread: OfficeCommentThread, comment: OfficeComment) => boolean) | null;
	/** Why `text` cannot replace that of a comment, shown under the draft; omitted, it always can. */
	declare checkEdit: ((comment: OfficeComment, text: string) => string | undefined) | null;
	declare checkLink: ((address: string) => string | undefined) | null;
	declare people: PeopleDirectoryProvider | null;
	declare mentionLink: ((person: PersonRecord) => string | undefined) | null;
	declare labels: Partial<OfficeCommentsLabels>;
	declare classNames: OfficeCommentsClassNames;
	declare locale: string | null;
	private focusedId: string | undefined;
	private editing: Pick<OfficeComment, 'id' | 'author' | 'text' | 'displayRuns'> | undefined;
	/** The formatting of what is written, by its box, once its module, `formatTools`, is there. */
	private readonly drafts = new Map<string, CommentFormatEdit>();
	private formatTools: typeof import('./format-edit') | undefined;
	private editProblem: string | undefined;

	constructor() {
		super();
		this.threads = [];
		this.activeThreadId = null;
		this.highlight = null;
		this.readOnly = false;
		this.listOnly = false;
		this.closable = false;
		this.addDisabled = false;
		this.currentAuthor = null;
		this.canResolve = null;
		this.canDelete = null;
		this.checkEdit = null;
		this.checkLink = null;
		this.people = null;
		this.mentionLink = null;
		this.labels = {};
		this.classNames = {};
		this.locale = null;
	}

	private get text(): OfficeCommentsLabels {
		return { ...DEFAULT_COMMENTS_LABELS, ...this.labels };
	}

	private get locked(): boolean {
		return present(this.readOnly);
	}

	/** The thread that takes Tab focus: the last one focused, else the active one, else the first. */
	private get rovingId(): string | undefined {
		const ids = this.threads.map((thread) => thread.id);
		if (this.focusedId && ids.includes(this.focusedId)) return this.focusedId;
		if (this.activeThreadId && ids.includes(this.activeThreadId)) return this.activeThreadId;
		return ids[0];
	}

	private card(id: string | undefined): HTMLElement | null {
		if (id === undefined) return null;
		return (
			[...this.renderRoot.querySelectorAll<HTMLElement>('.thread')].find(
				(card) => card.dataset.threadId === id,
			) ?? null
		);
	}

	/** Focus the current thread, or the new-comment box when there is none. */
	override focus(options?: FocusOptions): void {
		const target =
			this.card(this.rovingId) ?? this.renderRoot.querySelector<HTMLElement>('textarea');
		if (target) target.focus(options);
		else super.focus(options);
	}

	/** Scrolls the highlighted text into view. */
	revealHighlight(): void {
		this.renderRoot
			.querySelector<HTMLElement>('mark.match')
			?.scrollIntoView?.({ block: 'nearest' });
	}

	/** Start composing even when the pane already has a selected thread. */
	focusComposer(): void {
		this.renderRoot.querySelector<HTMLTextAreaElement>('textarea.new')?.focus();
	}

	private submitNew(): void {
		if (present(this.addDisabled)) return;
		const written = this.takeDraft(NEW);
		if (written) this.fire('comment-add', written);
	}

	private submitReply(threadId: string): void {
		const written = this.takeDraft(replyTo(threadId));
		if (written) this.fire('comment-reply', { threadId, ...written });
	}

	private box(key: string): HTMLTextAreaElement | null {
		const thread = key.startsWith(replyTo('')) ? key.slice(replyTo('').length) : undefined;
		if (thread !== undefined)
			return this.card(thread)?.querySelector<HTMLTextAreaElement>('textarea.reply-box') ?? null;
		return this.renderRoot.querySelector<HTMLTextAreaElement>(
			key === NEW ? 'textarea.new' : 'textarea.edit-box',
		);
	}

	private get editBox(): HTMLTextAreaElement | null {
		return this.box(EDIT);
	}

	/** Empties the box of a new comment or a reply, and gives what was written in it. */
	private takeDraft(key: string): { text: string; runs?: OfficeCommentRun[] } | undefined {
		const box = this.box(key);
		const text = box?.value.trim();
		if (!box || !text || this.locked) return undefined;
		const runs = this.drafts.get(key)?.trimmed;
		box.value = '';
		this.drafts.delete(key);
		// The box that is still written in keeps its buttons.
		if (this.shadowRoot?.activeElement === box) void this.openDraft(key);
		this.requestUpdate();
		return { text, ...(runs && { runs }) };
	}

	/** Keeps the formatting of a new comment or a reply once its box is used. */
	private async openDraft(key: string): Promise<void> {
		if (!this.text.formats || this.locked || this.drafts.has(key)) return;
		try {
			this.formatTools ??= await import('./format-edit');
		} catch {
			// Offline before the first use: the text can be written without its buttons.
			return;
		}
		const box = this.box(key);
		if (!box || this.drafts.has(key)) return;
		// A box that nothing was written in gives its buttons to this one.
		for (const other of this.drafts.keys())
			if (other !== EDIT && !this.box(other)?.value) this.drafts.delete(other);
		const draft = new this.formatTools.CommentFormatEdit('');
		draft.catchUp(box.value);
		this.drafts.set(key, draft);
		this.requestUpdate();
	}

	/** Offers people in the box of `key`, once the host has a directory of them. */
	private async openMentions(key: string): Promise<void> {
		if (!this.people || !this.text.mentions || this.locked) return;
		// Offline before the first use: `@` is plain text.
		const tools = await import('./pane-mentions').catch(() => undefined);
		// The link of a name goes in the draft, which so has to be there first.
		if (this.text.formats) await import('./format-edit').catch(() => undefined);
		const box = this.box(key);
		if (box)
			tools?.offerPeople(this, box, (start, end, name, link) => {
				this.drafts.get(key)?.putName(start, end, name, link);
				this.requestUpdate();
			});
	}

	private startEdit(comment: OfficeComment): void {
		const { id, author, text, displayRuns } = comment;
		const editing = { id, author, text, ...(displayRuns && { displayRuns }) };
		this.editing = editing;
		this.editProblem = undefined;
		this.drafts.delete(EDIT);
		if (this.text.formats && !comment.mentions?.length)
			void import('./format-edit').then(
				(tools) => {
					if (this.editing !== editing) return;
					this.formatTools = tools;
					const draft = new tools.CommentFormatEdit(text, displayRuns);
					this.drafts.set(EDIT, draft);
					const box = this.editBox;
					if (box) draft.catchUp(box.value);
					this.requestUpdate();
				},
				// Offline before the first use: the text can be edited without its buttons.
				() => undefined,
			);
		this.requestUpdate();
		this.editBox?.focus();
	}

	private stopEdit(): void {
		this.editing = undefined;
		this.drafts.delete(EDIT);
		this.editProblem = undefined;
		this.requestUpdate();
	}

	private editConflict(comment: OfficeComment): boolean {
		return (
			!!this.text.editConflict &&
			this.editing?.id === comment.id &&
			(this.editing.text !== comment.text ||
				(!!this.text.formats &&
					JSON.stringify(this.editing.displayRuns) !== JSON.stringify(comment.displayRuns)) ||
				this.editing.author !== comment.author ||
				comment.author !== this.currentAuthor ||
				!!comment.textReadOnly)
		);
	}

	private saveEdit(thread: OfficeCommentThread, comment: OfficeComment): void {
		if (this.editConflict(comment) || comment.textReadOnly || comment.author !== this.currentAuthor)
			return;
		const text = this.editBox?.value;
		if (!text?.trim()) return;
		const draft = this.drafts.get(EDIT);
		const runs = draft?.changed ? draft.runs : undefined;
		this.editProblem = text === comment.text ? undefined : this.checkEdit?.(comment, text);
		if (this.editProblem) return this.requestUpdate();
		this.stopEdit();
		if ((text === comment.text && !runs) || this.locked) return;
		this.fire('comment-edit', {
			threadId: thread.id,
			commentId: comment.id,
			text,
			...(runs && { runs }),
		});
	}

	/** Ctrl+Enter (Cmd+Enter) posts from any box, like Office. */
	private onBoxKey(event: KeyboardEvent, submit: () => void): void {
		if (event.key === 'Enter' && (event.ctrlKey || event.metaKey) && !event.isComposing) {
			event.preventDefault();
			submit();
		}
	}

	/** Undoes or redoes a change of a draft in its box. */
	private travel(key: string, back: boolean): void {
		const box = this.box(key);
		const state = this.drafts.get(key)?.travel(back);
		if (!box || !state) return;
		if (box.value !== state.text) box.value = state.text;
		box.setSelectionRange(state.from, state.to);
		this.requestUpdate();
	}

	/** The keys that format a draft and undo that; whether `event` was one of them. */
	private onFormatKey(event: KeyboardEvent, key: string): boolean {
		const draft = this.drafts.get(key);
		const box = this.box(key);
		if (!draft || !box || !this.formatTools) return false;
		const format = this.formatTools.formatOfKey(event);
		const back = this.formatTools.undoOfKey(event);
		if (!format && back === undefined) return false;
		event.preventDefault();
		event.stopPropagation();
		if (format) draft.toggle(format, box.selectionStart, box.selectionEnd);
		else this.travel(key, back!);
		this.requestUpdate();
		return true;
	}

	private onEditKey(event: KeyboardEvent, thread: OfficeCommentThread, comment: OfficeComment) {
		if (this.onFormatKey(event, EDIT)) return;
		if (event.key !== 'Escape') return this.onBoxKey(event, () => this.saveEdit(thread, comment));
		// Escape cancels the edit only; the host keeps its own Escape for the pane.
		event.preventDefault();
		event.stopPropagation();
		this.stopEdit();
	}

	private select(threadId: string): void {
		this.focusedId = threadId;
		this.requestUpdate();
		this.fire('thread-select', { threadId });
	}

	private onThreadClick(event: MouseEvent, threadId: string): void {
		const inner = event
			.composedPath()
			.some((node) => node instanceof HTMLElement && INTERACTIVE.has(node.tagName));
		if (!inner) this.select(threadId);
	}

	private onListKey(event: KeyboardEvent): void {
		const card = event.composedPath()[0];
		if (!(card instanceof HTMLElement) || !card.classList.contains('thread')) return;
		const ids = this.threads.map((thread) => thread.id);
		const at = ids.indexOf(card.dataset.threadId ?? '');
		if (at < 0) return;
		const moves: Record<string, number> = {
			ArrowDown: Math.min(at + 1, ids.length - 1),
			ArrowUp: Math.max(at - 1, 0),
			Home: 0,
			End: ids.length - 1,
		};
		const move = moves[event.key];
		if (move !== undefined) {
			event.preventDefault();
			this.focusedId = ids[move];
			this.requestUpdate();
			this.card(this.focusedId)?.focus();
		} else if (event.key === 'Enter' || event.key === ' ') {
			event.preventDefault();
			this.select(ids[at]!);
		}
	}

	private renderActions(thread: OfficeCommentThread, comment: OfficeComment, first: boolean) {
		if (present(this.listOnly)) return nothing;
		const l = this.text;
		const locked = this.locked;
		const own =
			Boolean(this.currentAuthor) && comment.author === this.currentAuthor && !comment.textReadOnly;
		const threadId = thread.id;
		const status = thread.resolved ? 'reopen' : 'resolve';
		const resolvable = first && (this.canResolve?.(thread) ?? true);
		const deletable = this.canDelete?.(thread, comment) ?? true;
		return html`<div class="actions"
			>${resolvable ? html`<button type="button" data-action=${status} ?disabled=${locked} @click=${() => (thread.resolved ? this.fire('thread-reopen', { threadId }) : this.fire('thread-resolve', { threadId }))}>${thread.resolved ? l.reopen : l.resolve}</button>` : nothing}${own && this.editing?.id !== comment.id ? html`<button type="button" data-action="edit" ?disabled=${locked} @click=${() => this.startEdit(comment)}>${l.edit}</button>` : nothing}${
				deletable
					? html`<button
							type="button"
							data-action="delete"
							?disabled=${locked}
							@click=${() => this.fire('comment-delete', { threadId, commentId: comment.id })}
							>${l.delete}</button
						>`
					: nothing
			}</div
		>`;
	}

	private renderRun(run: OfficeCommentRun, next: MarkText): unknown {
		let value = next(run.text);
		if (run.bold) value = html`<strong>${value}</strong>`;
		if (run.italic) value = html`<em>${value}</em>`;
		if (run.underline)
			value = html`<u class=${ifDefined(run.underlineStyle && `underline-${run.underlineStyle}`)}
				>${value}</u
			>`;
		if (run.strike) value = html`<s>${value}</s>`;
		if (run.verticalAlign === 'subscript') value = html`<sub>${value}</sub>`;
		if (run.verticalAlign === 'superscript') value = html`<sup>${value}</sup>`;
		if (run.link)
			value = html`<a href=${run.link} target="_blank" rel="noopener noreferrer">${value}</a>`;
		return value;
	}

	private renderBlocks(blocks: readonly OfficeCommentBlock[], next: MarkText): TemplateResult[] {
		return blocks.map((block) =>
			block.kind === 'table'
				? html`<table
						><tbody
							>${block.rows.map((row) => html`<tr>${row.map((cell) => html`<td>${this.renderBlocks(cell, next)}</td>`)}</tr>`)}</tbody
						></table
					>`
				: html`<p class="text"
						>${block.items.map((item) => {
							if (!('picture' in item)) return this.renderRun(item, next);
							const { url, alt, widthPx, heightPx } = item.picture;
							return url
								? html`<img src=${url} alt=${alt} width=${widthPx} height=${heightPx} />`
								: html`<span class="object" role="img" aria-label=${alt}>${alt}</span>`;
						})}${lineEnd(next)}</p
					>`,
		);
	}

	/** `text`, which starts at `offset` of the comment, with the highlighted part marked. */
	private marked(comment: OfficeComment, text: string, offset: number): unknown {
		const highlight = this.highlight;
		if (highlight?.commentId !== comment.id) return text;
		const from = Math.max(highlight.start - offset, 0);
		const to = Math.min(highlight.start + highlight.length - offset, text.length);
		if (from >= to) return text;
		return [
			text.slice(0, from),
			html`<mark class="match">${text.slice(from, to)}</mark>`,
			text.slice(to),
		];
	}

	/** Marks the highlighted part in the text of `comment`, given piece by piece from its start. */
	private marker(comment: OfficeComment): MarkText {
		let offset = 0;
		return (text) => {
			const part = this.marked(comment, text, offset);
			offset += text.length;
			return part;
		};
	}

	/** Use the plain text if the displayed runs are stale. */
	private commentBody(comment: OfficeComment): unknown {
		const next = this.marker(comment);
		if (
			!comment.mentions?.length &&
			comment.displayRuns?.map((run) => run.text).join('') === comment.text
		)
			return comment.displayRuns.map((run) => this.renderRun(run, next));
		if (!comment.mentions?.length) return next(comment.text);
		return commentSegments(comment.text, comment.mentions).map((segment) =>
			segment.kind === 'mention'
				? html`<span class="mention" data-mention="">${next(segment.text)}</span>`
				: next(segment.text),
		);
	}

	/** The buttons of a draft and how it will look, once it has them. */
	private controlsOf(key: string) {
		const { formats } = this.text;
		const draft = this.drafts.get(key);
		if (!draft || !formats || this.locked) return undefined;
		return this.formatTools?.formatControls(
			draft,
			formats,
			() => this.box(key),
			() => this.requestUpdate(),
			// Not to be followed from the draft.
			({ link, ...run }) =>
				this.renderRun(link ? { ...run, underline: true } : run, (text) => text),
			this.checkLink ?? undefined,
		);
	}

	private onDraftInput(event: InputEvent, key: string): void {
		const box = event.target as HTMLTextAreaElement;
		const draft = this.drafts.get(key);
		draft?.retype(box.value, box.selectionEnd, event.isComposing);
		this.onDraftMove(key);
	}

	/** The menu's Undo and Redo, which the box itself cannot do for a format. */
	private onDraftUndo(event: InputEvent, key: string): void {
		const undo = event.inputType === 'historyUndo';
		if (!this.drafts.has(key) || (!undo && event.inputType !== 'historyRedo')) return;
		event.preventDefault();
		this.travel(key, undo);
	}

	private onDraftMove(key: string): void {
		if (this.drafts.has(key)) this.requestUpdate();
	}

	/** The box of a new comment or a reply, with the buttons and the look of its formatting. */
	private renderDraftBox(key: string, name: string, label: string, submit: () => void) {
		const format = this.controlsOf(key);
		const moved = () => this.onDraftMove(key);
		return html`${format?.toolbar ?? nothing}<textarea
				class=${name}
				aria-label=${label}
				placeholder=${label}
				?disabled=${this.locked}
				@focus=${() => (void this.openDraft(key), this.openMentions(key))}
				@input=${(event: InputEvent) => this.onDraftInput(event, key)}
				@beforeinput=${(event: InputEvent) => this.onDraftUndo(event, key)}
				@compositionend=${() => this.drafts.get(key)?.settle()}
				@select=${moved}
				@keyup=${moved}
				@click=${moved}
				@keydown=${(event: KeyboardEvent) => this.onFormatKey(event, key) || this.onBoxKey(event, submit)}
			></textarea
			><div class="mentions"></div>${format?.preview ?? nothing}`;
	}

	private renderComment(
		thread: OfficeCommentThread,
		comment: OfficeComment,
		first: boolean,
	): TemplateResult {
		const l = this.text;
		const time = formatCommentTime(comment.created, this.locale ?? undefined);
		const format = this.editing?.id === comment.id ? this.controlsOf(EDIT) : undefined;
		const moved = () => this.onDraftMove(EDIT);
		const body =
			this.editing?.id === comment.id && !this.locked
				? html`<div class="edit"
						>${format?.toolbar ?? nothing}<textarea
							class="edit-box"
							aria-label=${l.edit}
							.value=${l.editConflict ? this.editing.text : comment.text}
							@focus=${() => this.openMentions(EDIT)}
							@input=${(event: InputEvent) => this.onDraftInput(event, EDIT)}
							@beforeinput=${(event: InputEvent) => this.onDraftUndo(event, EDIT)}
							@compositionend=${() => this.drafts.get(EDIT)?.settle()}
							@select=${moved}
							@keyup=${moved}
							@click=${moved}
							@keydown=${(event: KeyboardEvent) => this.onEditKey(event, thread, comment)}
						></textarea
						><div class="mentions"></div
						>${format?.preview ?? nothing}${this.editConflict(comment) ? html`<div role="alert">${l.editConflict}</div>` : this.editProblem ? html`<div role="alert">${this.editProblem}</div>` : nothing}<div
							class="actions"
							><button
								type="button"
								data-action="save"
								?disabled=${this.editConflict(comment)}
								@click=${() => this.saveEdit(thread, comment)}
								>${l.save}</button
							><button type="button" data-action="cancel" @click=${() => this.stopEdit()}
								>${l.cancel}</button
							></div
						></div
					>`
				: comment.content
					? html`<div class="content"
							>${this.renderBlocks(comment.content, this.marker(comment))}</div
						>`
					: html`<p class="text">${this.commentBody(comment)}</p>`;
		return html`<div
			class="comment ${first ? 'root' : 'reply'} ${this.classNames.comment ?? ''}"
			data-comment-id=${comment.id}
			data-resolved=${String(thread.resolved)}
			><div class="meta"
				><span class="avatar" aria-hidden="true" style=${avatarStyle(comment.color)}
					>${comment.initials || commentInitials(comment.author)}</span
				><span class="author">${comment.author}</span
				>${time ? html`<time datetime=${ifDefined(comment.created)}>${time}</time>` : nothing}${comment.edited ? html`<span class="edited">${l.edited}</span>` : nothing}</div
			>${body}${this.renderActions(thread, comment, first)}</div
		>`;
	}

	private renderThread(thread: OfficeCommentThread, roving: string | undefined): TemplateResult {
		const l = this.text;
		const [first, ...replies] = thread.comments;
		const badge = thread.resolved && l.resolved;
		const anchor =
			thread.anchorLabel || badge
				? html`<div class="anchor"
						>${thread.anchorLabel ? html`<span class="anchor-label">${thread.anchorLabel}</span>` : nothing}${badge ? html`<span class="badge">${l.resolved}</span>` : nothing}</div
					>`
				: nothing;
		const reply = present(this.listOnly)
			? nothing
			: html`<div class="reply">
					${this.renderDraftBox(replyTo(thread.id), 'reply-box', l.reply, () => this.submitReply(thread.id))}<button
						type="button"
						data-action="reply"
						?disabled=${this.locked}
						@click=${() => this.submitReply(thread.id)}
						>${l.reply}</button
					></div
				>`;
		return html`<article
			role="listitem"
			class="thread ${this.classNames.thread ?? ''}"
			data-thread-id=${thread.id}
			data-resolved=${String(thread.resolved)}
			aria-current=${ifDefined(thread.id === this.activeThreadId ? 'true' : undefined)}
			tabindex=${thread.id === roving ? '0' : '-1'}
			@click=${(event: MouseEvent) => this.onThreadClick(event, thread.id)}
			>${anchor}${first ? this.renderComment(thread, first, true) : nothing}${replies.map((comment) => this.renderComment(thread, comment, false))}${reply}</article
		>`;
	}

	protected override render() {
		const l = this.text;
		const closable = present(this.closable);
		const header =
			l.heading || closable
				? html`<div class="header"
						>${l.heading ? html`<h2>${l.heading}</h2>` : nothing}${closable ? html`<button type="button" class="close" data-action="close" aria-label=${l.close} @click=${() => this.fire('comments-close', {})}>${l.close}</button>` : nothing}</div
					>`
				: nothing;
		const composer = present(this.listOnly)
			? nothing
			: html`<div class="composer">
					${this.renderDraftBox(NEW, 'new', l.newComment, () => this.submitNew())}<button
						type="button"
						data-action="add"
						?disabled=${this.locked || present(this.addDisabled)}
						@click=${() => this.submitNew()}
						>${l.add}</button
					></div
				>`;
		const roving = this.rovingId;
		const list = this.threads.length
			? html`<div class="threads" role="list" aria-label=${l.list} @keydown=${this.onListKey}
					>${repeat(
						this.threads,
						(thread) => thread.id,
						(thread) => this.renderThread(thread, roving),
					)}</div
				>`
			: html`<p class="empty">${l.empty}</p>`;
		return html`${header}${composer}${list}`;
	}
}

export const defineCommentsPane = definer('office-ui-comments-pane', () => OfficeUiCommentsPane);
