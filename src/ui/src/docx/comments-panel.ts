// Word's comments pane: the shared `office-ui-comments-pane` fed from the document's comments.
import type { Comment, CommentDisplayRun, DocumentModel } from 'ooxml-core/docx';
import {
	isNavigableHref,
	shownCommentContent,
	withCommentParagraphs,
	type CommentBlock,
} from 'ooxml-core/docx/ui';
import type { PeopleDirectoryProvider, PersonRecord } from 'ooxml-core/embedding';
import { defineCommentsPane, type OfficeUiCommentsPane } from '../comments/comments-pane';
import type {
	OfficeCommentBlock,
	OfficeCommentHighlight,
	OfficeCommentThread,
	OfficeCommentsLabels,
} from '../comments/types';
import {
	normalizeEditorLocale,
	translate,
	translateTemplate,
	type EditorLocale,
} from './localization';

export interface CommentsPanelOptions {
	getModel: () => DocumentModel;
	canAdd: () => boolean;
	canEdit?: () => boolean;
	currentAuthor?: () => string;
	onEdit?: (
		id: string,
		previous: string,
		text: string,
		runs?: readonly CommentDisplayRun[],
	) => void;
	/** The host's directory of the people a comment can mention; without one `@` is plain text. */
	people?: () => PeopleDirectoryProvider | undefined;
	/** Whether a thread may be resolved or reopened, and a comment deleted (comment ids). */
	canResolve?: (id: string) => boolean;
	canDelete?: (id: string) => boolean;
	/** The URL of a picture part of the document, for the pictures in comments. */
	pictureUrl?: (partName: string, contentType: string) => string | undefined;
	/** The thread anchored at the caret, highlighted in the pane. */
	activeId?: () => string | undefined;
	onAdd: (text: string, runs?: readonly CommentDisplayRun[]) => void;
	onReply: (parentId: string, text: string, runs?: readonly CommentDisplayRun[]) => void;
	onResolve: (id: string, resolved: boolean) => void;
	onDelete: (id: string) => void;
	/** A thread was chosen in the pane: go to its anchor. */
	onSelect?: (id: string) => void;
	onClose?: () => void;
}
export interface CommentsPanelHandle {
	element: HTMLElement;
	open(compose?: boolean): void;
	close(): void;
	refresh(): void;
	/** Marks a part of one comment's text and scrolls to it; `null` takes the mark away. */
	highlight(range: OfficeCommentHighlight | null): void;
	setLocale(locale: string): void;
	readonly isOpen: boolean;
}

/**
 * Word comments as neutral threads: each top-level comment with its direct replies. A reply to a
 * comment that is gone, or to another reply, is a thread of its own: no text goes unseen.
 */
export function wordCommentThreads(
	comments: readonly Comment[],
	contentOf: (comment: Comment) => readonly OfficeCommentBlock[] | undefined = () => undefined,
): OfficeCommentThread[] {
	const contentEntry = (comment: Comment) => {
		const content = contentOf(comment);
		return content && { content };
	};
	const entry = (comment: Comment) => ({
		...contentEntry(comment),
		id: comment.id,
		author: comment.author,
		text: comment.text,
		...(comment.textReadOnly || comment.contentXml ? { textReadOnly: true } : {}),
		...(comment.displayRuns && { displayRuns: comment.displayRuns }),
		...(comment.initials ? { initials: comment.initials } : {}),
		...(comment.date ? { created: comment.date } : {}),
	});
	const ids = new Set(comments.map(({ id }) => id));
	const roots = new Set(
		comments.filter(({ parentId }) => !parentId || !ids.has(parentId)).map(({ id }) => id),
	);
	const isReply = ({ parentId }: Comment) => !!parentId && roots.has(parentId);
	return comments
		.filter((comment) => !isReply(comment))
		.map((comment) => ({
			id: comment.id,
			resolved: Boolean(comment.resolved),
			comments: [
				entry(comment),
				...comments.filter((reply) => isReply(reply) && reply.parentId === comment.id).map(entry),
			],
		}));
}

/** The pictures and tables of a Word comment as the pane draws them. */
function paneContent(
	blocks: readonly CommentBlock[],
	locale: EditorLocale,
	pictureUrl: CommentsPanelOptions['pictureUrl'],
): OfficeCommentBlock[] {
	return blocks.map((block) =>
		block.kind === 'table'
			? {
					kind: 'table',
					rows: block.rows.map((row) => row.map((cell) => paneContent(cell, locale, pictureUrl))),
				}
			: {
					kind: 'paragraph',
					items: block.items.map((item) => {
						if (!('picture' in item)) return item;
						const { partName, contentType, svg, widthPx, heightPx, altText } = item.picture;
						const part = partName && contentType ? pictureUrl?.(partName, contentType) : undefined;
						// In an image element an SVG runs no script and loads nothing.
						const url = part ?? (svg && `data:image/svg+xml,${encodeURIComponent(svg)}`);
						const alt = altText || translate(locale, 'Picture');
						return { picture: { alt, widthPx, heightPx, ...(url && { url }) } };
					}),
				},
	);
}

/** Where the address typed for a link goes: one without a scheme is a web or mail address. */
export function commentLinkTarget(address: string): string | undefined {
	const typed = address.trim();
	const target = /^[a-z][a-z\d+.-]*:/i.test(typed)
		? typed
		: /^[^\s@/]+@[^\s@/]+$/.test(typed)
			? `mailto:${typed}`
			: `https://${typed}`;
	return typed && !/\s/.test(typed) && isNavigableHref(target) ? target : undefined;
}

/** Where a mention leads: Word keeps one as a link to the person's mail address. */
export function mentionLinkTarget({ email }: Pick<PersonRecord, 'email'>): string | undefined {
	return email && /^[\w.!$'*+=^`{|}~-]+@[\w.-]+$/.test(email) ? `mailto:${email}` : undefined;
}

function labels(locale: EditorLocale): Partial<OfficeCommentsLabels> {
	const t = (key: Parameters<typeof translate>[1]) => translate(locale, key);
	return {
		heading: t('Comments'),
		list: t('Comments'),
		close: t('Close comments'),
		newComment: t('New comment'),
		add: t('Add comment'),
		reply: t('Reply'),
		edit: t('Edit comment'),
		save: t('Save'),
		cancel: t('Cancel'),
		editConflict: t('This comment changed. Copy your draft before cancelling.'),
		resolve: t('Resolve'),
		reopen: t('Reopen'),
		resolved: t('Resolved'),
		delete: t('Delete'),
		empty: t('No comments'),
		mentions: {
			list: t('People to mention'),
			found: (count) =>
				translateTemplate(
					locale,
					'People found: {count}. Use the up and down arrow keys to choose one.',
					{ count },
				),
			none: t('No people found.'),
		},
		formats: {
			group: t('Comment formatting'),
			bold: t('Bold'),
			italic: t('Italic'),
			underline: t('Underline'),
			strike: t('Strikethrough'),
			preview: t('Formatted comment'),
			link: {
				button: t('Link'),
				address: t('Address'),
				apply: t('Insert link'),
				remove: t('Remove link'),
				invalid: t('Links must start with http://, https://, mailto:, tel: or ftp://.'),
			},
		},
	};
}

type Detail = {
	text: string;
	threadId: string;
	commentId: string;
	runs?: readonly CommentDisplayRun[];
};
const detail = (event: Event) => (event as CustomEvent<Detail>).detail;

export function createCommentsPanel(options: CommentsPanelOptions): CommentsPanelHandle {
	let locale: EditorLocale = 'en';
	defineCommentsPane();
	const panel = document.createElement('office-ui-comments-pane') as OfficeUiCommentsPane;
	panel.className = 'dve-comments-panel';
	panel.setAttribute('role', 'complementary');
	panel.setAttribute('aria-label', translate(locale, 'Comments'));
	panel.hidden = true;
	panel.closable = true;
	// The e2e specs find a comment and its own buttons by `.dve-comment-thread`.
	panel.classNames = { thread: 'dve-comment-card', comment: 'dve-comment-thread' };
	panel.labels = labels(locale);
	panel.checkLink = commentLinkTarget;
	panel.mentionLink = mentionLinkTarget;
	panel.addEventListener('comment-add', (event) => {
		const { text, runs } = detail(event);
		options.onAdd(text, runs);
		refresh();
	});
	panel.addEventListener('comment-reply', (event) => {
		const { threadId, text, runs } = detail(event);
		options.onReply(threadId, text, runs);
	});
	panel.addEventListener('comment-edit', (event) => {
		const { commentId, threadId, text, runs } = detail(event);
		const thread = panel.threads.find((item) => item.id === threadId);
		const comment = thread?.comments.find((item) => item.id === commentId);
		if (comment && !comment.textReadOnly && comment.author === panel.currentAuthor)
			options.onEdit?.(comment.id, comment.text, text, runs);
	});
	panel.addEventListener('thread-resolve', (event) =>
		options.onResolve(detail(event).threadId, true),
	);
	panel.addEventListener('thread-reopen', (event) =>
		options.onResolve(detail(event).threadId, false),
	);
	panel.addEventListener('comment-delete', (event) => options.onDelete(detail(event).commentId));
	panel.addEventListener('thread-select', (event) => options.onSelect?.(detail(event).threadId));
	panel.addEventListener('comments-close', () => close());

	let isOpen = false;
	/** The text the marked comment had, so an edit of it takes the mark away. */
	let markedText: string | undefined;
	const textOf = (id: string) =>
		(options.getModel().comments ?? []).find((comment) => comment.id === id)?.text;
	function close() {
		isOpen = false;
		panel.hidden = true;
		options.onClose?.();
	}
	function refresh() {
		panel.readOnly = !(options.canEdit?.() ?? true);
		panel.currentAuthor = options.onEdit ? (options.currentAuthor?.() ?? null) : null;
		panel.addDisabled = !options.canAdd();
		panel.people = options.people?.() ?? null;
		panel.canResolve = options.canResolve ? (thread) => options.canResolve!(thread.id) : null;
		panel.canDelete = options.canDelete
			? (_thread, comment) => options.canDelete!(comment.id)
			: null;
		const { comments = [], commentContent } = options.getModel();
		const byId = new Map(comments.map((comment) => [comment.id, comment]));
		panel.checkEdit = ({ id }, text) => {
			const comment = byId.get(id);
			return comment && !withCommentParagraphs(comment, text)
				? translate(
						locale,
						'This comment holds pictures or a table: its paragraphs cannot be removed or joined.',
					)
				: undefined;
		};
		panel.activeThreadId = options.activeId?.() ?? null;
		if (panel.highlight && textOf(panel.highlight.commentId) !== markedText) panel.highlight = null;
		panel.threads = wordCommentThreads(comments, (comment) => {
			// A pasted copy has an id of its own and shows what it was copied from.
			const source = [comment.id, comment.copiedFromId].find(
				(id) => id !== undefined && commentContent && Object.hasOwn(commentContent, id),
			);
			const blocks = shownCommentContent(comment, source ? commentContent?.[source] : undefined);
			return blocks && paneContent(blocks, locale, options.pictureUrl);
		});
	}
	refresh();
	return {
		element: panel,
		get isOpen() {
			return isOpen;
		},
		open(compose) {
			isOpen = true;
			panel.hidden = false;
			refresh();
			if (compose) panel.focusComposer();
		},
		close,
		refresh,
		highlight(range) {
			markedText = range ? textOf(range.commentId) : undefined;
			panel.highlight = range;
			if (range) panel.revealHighlight();
		},
		setLocale(value: string) {
			locale = normalizeEditorLocale(value);
			panel.setAttribute('aria-label', translate(locale, 'Comments'));
			panel.labels = labels(locale);
			panel.locale = locale;
			refresh();
		},
	};
}
