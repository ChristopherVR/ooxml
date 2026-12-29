/**
 * comment-read-cues.ts: the one contract every binding uses to show what the person at the screen
 * has not read: a "New" chip in the comments pane, a dot on the comment's marker on the slide and
 * a dot on the slide's thumbnail. `controller/comment-read-controller.ts` decides which.
 *
 * Each cue has a shape as well as a colour, and a text node the element points at with
 * `aria-describedby`, so the accessible names the panes and thumbnails already have stay as they
 * are (the same contract as `hidden-slide-cue.ts`). The look is in `editor-chrome/comment-read-css`.
 */

/** On a comment row and on a comment's marker while the comment is new. */
export const UNREAD_COMMENT_ATTRIBUTE = 'data-pptx-comment-unread';
/** On a thumbnail while its slide has unread comments. */
export const UNREAD_SLIDE_ATTRIBUTE = 'data-pptx-slide-unread';
/** The visible chip in a comment row; its text is {@link NEW_COMMENT_LABEL_KEY}. */
export const NEW_COMMENT_CHIP_CLASS = 'pptx-comment-new';
/** The text node of a marker or a thumbnail: read out, not seen. */
export const UNREAD_LABEL_CLASS = 'pptx-unread-label';

export const NEW_COMMENT_LABEL_KEY = 'pptx.comments.new';
export const UNREAD_COMMENT_LABEL_KEY = 'pptx.comments.unread';
export const UNREAD_SLIDE_LABEL_KEY = 'pptx.comments.slideUnread';
export const CHANGED_SLIDE_LABEL_KEY = 'pptx.slideChanges.slideUnread';
export const CHANGED_AND_UNREAD_SLIDE_LABEL_KEY = 'pptx.slideChanges.slideUnreadAndComments';

/** What a binding needs to mark one element. Without a cue every value omits its attribute. */
export interface UnreadCue {
	/** Whether to show it, for the element that carries the text. */
	readonly unread: boolean;
	/** Value of the marking attribute. */
	readonly marker: 'true' | undefined;
	/** Id of the text node, and the value of `aria-describedby`. */
	readonly labelId: string | undefined;
}

/** One `aria-describedby` for an element that more than one cue describes. */
export function describedBy(...labelIds: readonly (string | undefined)[]): string | undefined {
	return labelIds.filter(Boolean).join(' ') || undefined;
}

const NONE: UnreadCue = { unread: false, marker: undefined, labelId: undefined };

const cue = (unread: boolean | undefined, id: string): UnreadCue =>
	unread ? { unread: true, marker: 'true', labelId: id } : NONE;

/**
 * The cue of a comment (or reply). `position` tells the comments of one `surface` apart: their ids
 * cannot, as two authors can have the same one in a file.
 */
export function unreadCommentCue(
	isNew: boolean | undefined,
	surface: string,
	position: string | number,
): UnreadCue {
	return cue(isNew, `pptx-comment-unread-${surface}-${position}`);
}

/** The cue of a slide's thumbnail, and the text it is read out with. */
export interface UnreadSlideCue extends Omit<UnreadCue, 'marker'> {
	/** `changes` while others changed the slide, which draws it as PowerPoint does. */
	readonly marker: 'true' | 'changes' | undefined;
	readonly labelKey: string;
}

/**
 * The cue of a slide's thumbnail: for its unread comments, its unread changes or both. Give it the
 * viewer's `CommentReadState`.
 */
export function unreadSlideCue(
	read: {
		readonly unreadBySlide: readonly number[];
		readonly slideChanges?: { readonly changed: readonly boolean[] } | undefined;
	},
	surface: string,
	slideIndex: number,
): UnreadSlideCue {
	const comments = !!read.unreadBySlide[slideIndex];
	const changed = !!read.slideChanges?.changed[slideIndex];
	const base = cue(comments || changed, `pptx-slide-unread-${surface}-${slideIndex}`);
	return {
		...base,
		marker: changed ? 'changes' : base.marker,
		labelKey: !changed
			? UNREAD_SLIDE_LABEL_KEY
			: comments
				? CHANGED_AND_UNREAD_SLIDE_LABEL_KEY
				: CHANGED_SLIDE_LABEL_KEY,
	};
}
