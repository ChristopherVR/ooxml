import { TextSelection } from 'prosemirror-state';
import type { RevisionFilter } from 'ooxml-core/docx';
import { DEFAULT_REVIEW_MARKUP, type ReviewMarkup } from './review-balloons';
import { reviewersOf, shownChanges } from './review-markup-controls';
import type { EditorView } from 'prosemirror-view';
import type { Comment, DocumentModel } from 'ooxml-core/docx';
import type { WordYjsCollaboration } from 'ooxml-core/docx/ui';
import {
	forcesTrackChanges,
	toggleTrackChanges,
	commentThreadsFromDoc,
	updateCommentThreads,
	removeCommentThread,
} from 'ooxml-core/docx/ui';
import {
	addComment,
	commentAnchors,
	commentIdsAtSelection,
	deleteComment,
	goToComment,
	removeCommentAnchor,
	replyToComment,
	resolveComment,
} from './comment-commands';
import { createCommentsPanel, type CommentsPanelHandle } from './comments-panel';
import {
	acceptAllChanges,
	acceptChangeAtCursor,
	goToNextChange,
	goToPreviousChange,
	rejectAllChanges,
	rejectChangeAtCursor,
} from './review-commands';
import type { RibbonAction } from './ribbon';
import { commentRuleAllows, type ResolvedWordCustomization } from './customization';
import { findLocalizedControl } from './localization';

/** Narrow view of the host element `ReviewController` needs; keeps component.ts's own diff small. */
export interface ReviewHost {
	getModel(): DocumentModel;
	setModel(model: DocumentModel): void;
	getView(): EditorView | undefined;
	getReviewAuthor(): string;
	/** Review > Show Markup, which "All Changes Shown" follows. */
	getReviewMarkup?(): ReviewMarkup;
	getCollaborationIds(): ((kind: string) => string) | undefined;
	getYjs(): WordYjsCollaboration | undefined;
	canEditComments(): boolean;
	/** `customization.comments`, resolved; omitted, everyone may resolve and delete. */
	getCommentPolicy?(): ResolvedWordCustomization['comments'];
	notifyChange(): void;
	refresh(): void;
}

/** Owns comment add/reply/resolve/delete and tracked-change accept/reject/navigate/toggle commands. */
export class ReviewController {
	readonly commentsPanel: CommentsPanelHandle;
	constructor(private host: ReviewHost) {
		this.commentsPanel = createCommentsPanel({
			getModel: () => host.getModel(),
			canEdit: () => host.canEditComments(),
			canResolve: (id) => this.mayResolve(id),
			canDelete: (id) => this.mayDelete(id),
			canAdd: () => {
				const view = host.getView();
				return host.canEditComments() && view?.editable === true;
			},
			activeId: () => {
				const view = host.getView();
				return view ? commentIdsAtSelection(view)[0] : undefined;
			},
			onSelect: (id) => this.goToAnchor(id),
			onAdd: (text) => this.addComment(text),
			onReply: (parentId, text) => {
				if (!host.canEditComments()) return;
				const yjs = host.getYjs();
				if (yjs) {
					yjs.comments.reply(parentId, host.getReviewAuthor(), text, host.getCollaborationIds()!);
					return;
				}
				this.updateComments(
					replyToComment(
						host.getModel().comments ?? [],
						parentId,
						host.getReviewAuthor(),
						text,
						host.getCollaborationIds(),
					),
				);
			},
			onResolve: (id, resolved) => {
				if (!host.canEditComments() || !this.mayResolve(id)) return;
				const yjs = host.getYjs();
				if (yjs) {
					yjs.comments.resolve(id, resolved);
					return;
				}
				this.updateComments(resolveComment(host.getModel().comments ?? [], id, resolved));
			},
			onDelete: (id) => this.deleteById(id),
			onClose: () => host.getView()?.focus(),
		});
	}
	get commentsOpen(): boolean {
		return this.commentsPanel.isOpen;
	}
	setLocale(locale: string): void {
		this.commentsPanel.setLocale(locale);
	}

	/** Moves the caret to the start of a thread's anchored text (the pane keeps focus). */
	private goToAnchor(id: string) {
		const view = this.host.getView();
		const anchor = view && commentAnchors(view).find((item) => item.id === id);
		if (!view || !anchor) return;
		view.dispatch(
			view.state.tr
				.setSelection(TextSelection.create(view.state.doc, anchor.from))
				.scrollIntoView(),
		);
	}

	private author(id: string): string | undefined {
		return (this.host.getModel().comments ?? []).find((comment) => comment.id === id)?.author;
	}
	/** Whether `customization.comments.resolve` lets the current author resolve thread `id`. */
	mayResolve(id: string): boolean {
		const rule = this.host.getCommentPolicy?.().resolve ?? 'any';
		return commentRuleAllows(rule, this.author(id), this.host.getReviewAuthor());
	}
	/** Whether `customization.comments.delete` lets the current author delete comment `id`. */
	mayDelete(id: string): boolean {
		const rule = this.host.getCommentPolicy?.().delete ?? 'any';
		return commentRuleAllows(rule, this.author(id), this.host.getReviewAuthor());
	}

	/**
	 * Disables Review > Delete Comment when `customization.comments.delete` refuses the comment it
	 * would delete (the first one at the selection). Runs after `refreshEditorControls`, which only
	 * knows whether a comment is there.
	 */
	syncCommentControls(toolbar: HTMLElement): void {
		const view = this.host.getView();
		const id = view && commentIdsAtSelection(view)[0];
		if (id === undefined || this.mayDelete(id)) return;
		const button = findLocalizedControl<HTMLButtonElement>(toolbar, 'Delete comment');
		if (button) button.disabled = true;
	}

	/** Removes a comment, its replies and its anchored range in one go. */
	private deleteById(id: string) {
		if (!this.host.canEditComments() || !this.mayDelete(id)) return;
		const view = this.host.getView();
		const yjs = this.host.getYjs();
		if (yjs) {
			if (view) yjs.comments.delete(view, id);
			return;
		}
		if (view && removeCommentThread(view, id)) return;
		if (view) removeCommentAnchor(view, id);
		this.updateComments(deleteComment(this.host.getModel().comments ?? [], id));
	}

	private updateComments(next: Comment[]) {
		const view = this.host.getView();
		if (view && updateCommentThreads(view, next)) return;
		this.host.setModel({ ...this.host.getModel(), comments: next });
		this.host.notifyChange();
		this.host.refresh();
	}
	private addComment(text: string) {
		if (!this.host.canEditComments()) return;
		const view = this.host.getView();
		if (!view) return;
		const yjs = this.host.getYjs();
		if (yjs) {
			yjs.comments.add(view, this.host.getReviewAuthor(), text, this.host.getCollaborationIds()!);
			return;
		}
		const comment = addComment(
			view,
			this.host.getReviewAuthor(),
			text,
			this.host.getCollaborationIds(),
		);
		if (comment && commentThreadsFromDoc(view.state.doc) === undefined)
			this.updateComments([...(this.host.getModel().comments ?? []), comment]);
	}

	handleReview(key: Extract<RibbonAction, { type: 'review' }>['key']): void {
		// Tracked changes protection keeps Track Changes on and every change unresolved.
		if (forcesTrackChanges(this.host.getModel().protection) && key !== 'previous' && key !== 'next')
			return;
		if (key === 'trackChanges') {
			const view = this.host.getView();
			if (view) toggleTrackChanges(view.state, view.dispatch, view);
			return;
		}
		const view = this.host.getView();
		if (!view) return;
		const byKey: Record<string, (view: EditorView) => boolean> = {
			acceptOne: acceptChangeAtCursor,
			rejectOne: rejectChangeAtCursor,
			acceptAll: (view) => acceptAllChanges(view),
			rejectAll: (view) => rejectAllChanges(view),
			acceptShown: (view) => acceptAllChanges(view, this.shown(view)),
			rejectShown: (view) => rejectAllChanges(view, this.shown(view)),
			acceptFormatting: (view) => acceptAllChanges(view, { formatting: true }),
			rejectFormatting: (view) => rejectAllChanges(view, { formatting: true }),
			previous: goToPreviousChange,
			next: goToNextChange,
		};
		byKey[key]?.(view);
	}
	/** The changes Show Markup shows, for Accept and Reject All Changes Shown. */
	private shown(view: EditorView): RevisionFilter {
		return shownChanges(this.host.getReviewMarkup?.() ?? DEFAULT_REVIEW_MARKUP, reviewersOf(view));
	}
	handleComments(key: 'toggle' | 'add' | 'delete' | 'previous' | 'next'): void {
		const view = this.host.getView();
		if (key === 'delete') {
			const id = view && commentIdsAtSelection(view)[0];
			if (id) this.deleteById(id);
			return;
		}
		if (key === 'previous' || key === 'next') {
			if (view) goToComment(view, key);
			return;
		}
		if (key === 'toggle') {
			if (this.commentsPanel.isOpen) this.commentsPanel.close();
			else this.commentsPanel.open();
		} else if (view?.editable && this.host.canEditComments()) {
			this.commentsPanel.open(true);
		}
		this.host.refresh();
	}
}
