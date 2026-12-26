// The comment-array mutations themselves are pure and shared with every
// other binding (including the nested-reply tree traversal for edit/delete/
// resolve, which used to be reimplemented here); this module only wires them
// to the editor store's history-aware commit path.
import type {
	CommentReadController,
	CommentsPanelController,
	SlideCommentsChange,
} from 'ooxml-ui/pptx';
import {
	addCommentToList,
	createCommentsPanelController,
	editCommentInList,
	removeCommentFromList,
	replyToCommentInList,
	toggleCommentResolvedInList,
} from 'ooxml-ui/pptx';
/* oxlint-disable eslint/one-var -- pervasive pre-existing pattern in this file
   (each action is a short sequence of independent `const`s); merging them
   isn't a style choice here. */
import type { PptxComment, PptxCommentMention, PptxSlide } from 'pptx-viewer-core';

import type { Store, ViewerState } from '../state';
import { commitSlidePatch } from './commit-slide-patch';
import type { EditorOps } from './editor-operations';

/**
 * The viewer's one comments panel controller (`ooxml-ui/pptx`: drafts, edits and reply composers,
 * per slide) and the slide the comment surfaces show. The workspace Comments pane and the
 * inspector's Comments tab both read it, so a half-typed comment stays with its slide.
 */
export interface CommentsPanelBinding {
	controller: CommentsPanelController;
	/** Which comments are new; absent where nothing shows it. */
	read?: CommentReadController | undefined;
	slideIndex(): number;
	slideId(): string;
	canEdit(): boolean;
}

export interface CommentActions {
	/** The shared panel state every comment surface draws. */
	panel: CommentsPanelBinding;
	addComment(text: string, elementId?: string, mentions?: PptxCommentMention[]): string | null;
	/**
	 * Append a reply under a top-level comment (React's `handleSubmitReply`
	 * nested-`replies` model: the reply carries `threadId` = parent id and
	 * inherits the parent's `elementId` anchor).
	 */
	addCommentReply(parentId: string, text: string, mentions?: PptxCommentMention[]): string | null;
	/** Update a comment's text in place; recurses into `replies` so nested rows are editable too. */
	editComment(id: string, text: string): void;
	deleteComment(id: string): void;
	toggleCommentResolved(id: string): void;
	/** Rewrite the comments of several slides as ONE history entry (Review > Delete Slide / All Comments). */
	applyChanges(changes: readonly SlideCommentsChange[]): void;
	/** Writes whole slides as one history entry (Review > Spelling). */
	commitSlides(slides: readonly PptxSlide[]): void;
}

export function updateSlideComments(
	slides: readonly PptxSlide[],
	slideIndex: number,
	update: (comments: readonly PptxComment[]) => PptxComment[],
): PptxSlide[] {
	return slides.map((slide, index) =>
		index === slideIndex ? { ...slide, comments: update(slide.comments ?? []) } : slide,
	);
}

export function createCommentActions(deps: {
	store: Store<ViewerState>;
	ops: EditorOps;
	/** Options > General > "User name" override; falls back to "You" when unset/blank. */
	getUserName?: () => string | undefined;
	/** Learns which comments were written here. */
	read?: CommentReadController | undefined;
}): CommentActions {
	const authorName = (): string => deps.getUserName?.() || 'You';
	/**
	 * Run `transform` against the active slide's comments and, if it produced a
	 * real change, commit the result history-aware. `transform` follows the
	 * shared `render/comments-list.ts` contract: it returns the NEW full
	 * comment array, or `null` for a no-op (blank text / id not found), in
	 * which case nothing is pushed to history or marked dirty. `written` finds
	 * the comment the user wrote with it.
	 */
	const applyToActiveComments = (
		transform: (comments: PptxComment[]) => PptxComment[] | null,
		written?: (comments: readonly PptxComment[]) => PptxComment | undefined,
	): PptxComment[] | null => {
		const state = deps.store.get();
		if (!state.editable || !state.slides[state.currentSlide]) {
			return null;
		}
		const next = transform(state.slides[state.currentSlide].comments ?? []);
		if (!next) {
			return null;
		}
		const comment = written?.(next);
		if (comment) {
			// Before the commit: the read state would take the comment for one that arrived.
			deps.read?.wrote(comment);
		}
		const slides = updateSlideComments(state.slides, state.currentSlide, () => next);
		return commitSlidePatch(deps, { slides }) ? next : null;
	};

	const controller = createCommentsPanelController({
		slides: () => deps.store.get().slides,
		canEdit: () => deps.store.get().editable,
		authorName,
		selectedElementId: () => deps.store.get().selectedElementId,
		wrote: (comment) => deps.read?.wrote(comment),
		commit: (slides) => {
			commitSlidePatch(deps, { slides });
		},
	});
	// Drafts for slides that no longer exist go with them.
	let seenSlides = deps.store.get().slides;
	deps.store.subscribe((state) => {
		if (state.slides !== seenSlides) {
			seenSlides = state.slides;
			controller.pruneDrafts();
		}
	});
	const panel: CommentsPanelBinding = {
		controller,
		read: deps.read,
		slideIndex: () => deps.store.get().currentSlide,
		slideId: () => {
			const state = deps.store.get();
			return state.slides[state.currentSlide]?.id ?? '';
		},
		canEdit: () => deps.store.get().editable,
	};

	return {
		panel,
		addComment(text, elementId, mentions) {
			const last = (comments: readonly PptxComment[]) => comments.at(-1);
			const next = applyToActiveComments(
				(comments) =>
					addCommentToList(
						comments,
						text,
						authorName(),
						undefined,
						undefined,
						elementId,
						mentions,
					),
				last,
			);
			return last(next ?? [])?.id ?? null;
		},
		addCommentReply(parentId, text, mentions) {
			const reply = (comments: readonly PptxComment[]) =>
				comments.find((comment) => comment.id === parentId)?.replies?.at(-1);
			const next = applyToActiveComments(
				(comments) => replyToCommentInList(comments, parentId, text, authorName(), mentions),
				reply,
			);
			return reply(next ?? [])?.id ?? null;
		},
		editComment(id, text) {
			applyToActiveComments((comments) => editCommentInList(comments, id, text));
		},
		deleteComment(id) {
			applyToActiveComments((comments) => removeCommentFromList(comments, id));
		},
		toggleCommentResolved(id) {
			applyToActiveComments((comments) => toggleCommentResolvedInList(comments, id));
		},
		applyChanges(changes) {
			const state = deps.store.get();
			if (!state.editable || changes.length === 0) {
				return;
			}
			const slides = state.slides.map((slide, index) => {
				const change = changes.find((candidate) => candidate.slideIndex === index);
				return change ? { ...slide, comments: change.comments } : slide;
			});
			this.commitSlides(slides);
		},
		commitSlides(slides) {
			if (!deps.store.get().editable) {
				return;
			}
			commitSlidePatch(deps, { slides: [...slides] });
		},
	};
}
