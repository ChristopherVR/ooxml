// The format-neutral comment model the shared comments pane draws. Products map their own
// comment records (Word `w:comment`, Excel notes and threaded comments, PowerPoint `p:cm`)
// onto it in a small adapter beside their pane; nothing here knows a file format.

import type { OfficeCommentMention } from './mentions';

/** One comment of a thread: the opening comment or a reply. */
export interface OfficeComment {
	id: string;
	author: string;
	/** Avatar initials; derived from `author` when absent. */
	initials?: string;
	/** Avatar colour (any CSS colour); the accent colour when absent. */
	color?: string;
	/** When it was written: an ISO 8601 date-time is formatted, any other text is shown as is. */
	created?: string;
	/** Plain text; `@mentions` stay in it and `mentions` marks them. */
	text: string;
	/** Spans of `text` drawn as mentions. */
	mentions?: readonly OfficeCommentMention[];
	edited?: boolean;
	/** The product cannot safely apply a plain-text edit to this comment. */
	textReadOnly?: boolean;
	/** Inline formatting of the displayed text, including paragraph breaks. */
	displayRuns?: readonly OfficeCommentRun[];
	/** Paragraphs, pictures and tables drawn in place of the text. */
	content?: readonly OfficeCommentBlock[];
}

export interface OfficeCommentRun {
	text: string;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	underlineStyle?: 'double' | 'dotted' | 'dashed' | 'wavy';
	strike?: boolean;
	verticalAlign?: 'subscript' | 'superscript';
	/** Where the text links to; the product gives only targets that may be followed. */
	link?: string;
}

/** The link button of the edit box and the fields it opens. */
export interface OfficeCommentLinkLabels {
	button: string;
	address: string;
	apply: string;
	remove: string;
	/** Shown when the address is none a link may have. */
	invalid: string;
}

/** What the edit box's buttons turn on and off. */
export type OfficeCommentFormat = 'bold' | 'italic' | 'underline' | 'strike';
export type OfficeCommentFormatLabels = Record<OfficeCommentFormat, string> & {
	/** Accessible name of the buttons. */
	group: string;
	/** Accessible name of the formatted text below the box. */
	preview: string;
	/** When supplied, and the pane has a `checkLink`, the edit box also makes and changes links. */
	link?: OfficeCommentLinkLabels;
};

/** A picture; without a `url` its text stands for it. */
export interface OfficeCommentPicture {
	picture: { url?: string; alt: string; widthPx: number; heightPx: number };
}

export type OfficeCommentBlock =
	| { kind: 'paragraph'; items: readonly (OfficeCommentRun | OfficeCommentPicture)[] }
	| { kind: 'table'; rows: readonly (readonly (readonly OfficeCommentBlock[])[])[] };

/** A conversation anchored to one place in the document: its first comment and the replies. */
/** A part of one comment's text the pane marks, such as a Find match. */
export interface OfficeCommentHighlight {
	commentId: string;
	/** Characters of the comment's plain text. */
	start: number;
	length: number;
}

export interface OfficeCommentThread {
	id: string;
	/** Where the thread is anchored, shown above it (a cell address, a slide, a quote). */
	anchorLabel?: string;
	resolved: boolean;
	/** Oldest first; the first entry opens the thread. */
	comments: OfficeComment[];
}

/** What the list of people under a box is called and announces. */
export interface OfficeCommentMentionLabels {
	list: string;
	found: (count: number) => string;
	none: string;
}

/** Every string the pane shows or announces. The shared package has no dictionary. */
export interface OfficeCommentsLabels {
	/** Pane heading; empty hides it (for a pane inside a titled dialog). */
	heading: string;
	/** Accessible name of the thread list. */
	list: string;
	/** The close button (shown with `closable`). */
	close: string;
	/** Label and placeholder of the new-comment box. */
	newComment: string;
	/** The button that posts a new comment. */
	add: string;
	/** Label and placeholder of a thread's reply box, and its button. */
	reply: string;
	resolve: string;
	reopen: string;
	/** Badge on a resolved thread; empty hides it. */
	resolved: string;
	edit: string;
	/** When supplied, keep a stale draft open for copying instead of overwriting a peer. */
	editConflict?: string;
	save: string;
	cancel: string;
	delete: string;
	/** When supplied, the edit box offers formatting and `comment-edit` can carry `runs`. */
	formats?: OfficeCommentFormatLabels;
	/** When supplied with `people`, `@` in a box offers the people of the host's directory. */
	mentions?: OfficeCommentMentionLabels;
	/** Marker after an edited comment's time. */
	edited: string;
	/** Shown when there are no threads. */
	empty: string;
}

export const DEFAULT_COMMENTS_LABELS: OfficeCommentsLabels = {
	heading: 'Comments',
	list: 'Comments',
	close: 'Close comments',
	newComment: 'New comment',
	add: 'Add comment',
	reply: 'Reply',
	resolve: 'Resolve',
	reopen: 'Reopen',
	resolved: 'Resolved',
	edit: 'Edit',
	save: 'Save',
	cancel: 'Cancel',
	delete: 'Delete',
	edited: 'Edited',
	empty: 'No comments',
};

/** Product hook classes added to the pane's parts, so a product keeps its own selectors. */
export interface OfficeCommentsClassNames {
	thread?: string;
	comment?: string;
}

export interface OfficeCommentAddDetail {
	text: string;
}
export interface OfficeCommentReplyDetail {
	threadId: string;
	text: string;
}
export interface OfficeCommentEditDetail {
	threadId: string;
	commentId: string;
	text: string;
	/** The text with its formatting, when the formatting changed. */
	runs?: readonly OfficeCommentRun[];
}
export interface OfficeCommentDeleteDetail {
	threadId: string;
	commentId: string;
}
export interface OfficeThreadDetail {
	threadId: string;
}

/** Up to two initials from an author's name ("Ada Lovelace" is "AL", "grace" is "G"). */
export function commentInitials(author: string): string {
	const words = author.trim().split(/\s+/).filter(Boolean);
	const letters = words.length > 1 ? [words[0]!, words.at(-1)!] : words;
	return letters
		.map((word) => [...word][0] ?? '')
		.join('')
		.toLocaleUpperCase();
}

/** A comment's time for display: ISO date-times are formatted for `locale`, other text is kept. */
export function formatCommentTime(created: string | undefined, locale?: string): string {
	if (!created) return '';
	if (!/^\d{4}-\d{2}-\d{2}/.test(created)) return created;
	const date = new Date(created);
	if (Number.isNaN(date.getTime())) return created;
	try {
		return new Intl.DateTimeFormat(locale, { dateStyle: 'medium', timeStyle: 'short' }).format(
			date,
		);
	} catch {
		return created;
	}
}
