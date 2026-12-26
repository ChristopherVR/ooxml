import {
	buildReviewRibbon,
	COMMENT_READ_OFF,
	commentCounts,
	EMPTY_RESOLVED_CUSTOMIZATION,
	findCommentLocation,
	isDialogAvailable,
	isReviewCommentCommand,
	reviewClearState,
	runReviewClearCommand,
	runReviewCommentCommand,
	runReviewProofing,
	trackActiveComment,
} from 'ooxml-ui/pptx';
import type { RibbonCommandRequestEvent } from 'ooxml-ui/pptx';

import type { Translator } from '../../../i18n';
import { createEl } from '../../../render';
import type { RibbonNavHandlers } from '../ribbon-types';

export interface ReviewTab {
	el: HTMLElement;
	setEditable(editable: boolean): void;
	setSpellCheck(enabled: boolean): void;
	setCommentsOpen(open: boolean): void;
	/** Release the document listeners that follow the comment the user picks. */
	destroy(): void;
}

/** Shared commands emit intents; the binding retains native panels and editor settings. */
export function createReviewTab(
	doc: Document,
	t: Translator,
	handlers: RibbonNavHandlers,
): ReviewTab {
	const el = createEl(doc, 'div', 'pptxv-ribbon-tab-content');
	const section = doc.createElement('pptx-ui-ribbon-section');
	el.append(section);
	let editable = false;
	let spellCheck = false;
	let commentsOpen = false;
	// The comment Previous / Next / Delete act on; follows the user's own picks in the panel.
	let activeCommentId: string | null = null;
	const read = handlers.commentRead;
	const customization = () => handlers.getCustomization?.() ?? EMPTY_RESOLVED_CUSTOMIZATION;
	const providers = () => customization().proofing;
	const refresh = () => {
		const host = handlers.reviewComments;
		const slides = host?.slides() ?? [];
		const counts = commentCounts(slides, host?.currentSlide() ?? 0);
		section.groups = buildReviewRibbon(t, {
			commentCount: counts.slide,
			commentsOpen,
			totalCommentCount: counts.total,
			canNavigateComments: host !== undefined,
			hasActiveComment: findCommentLocation(slides, activeCommentId) !== null,
			editable,
			spellCheck,
			proofing: providers(),
			canAccessibility: true,
			canLanguage: true,
			canCompare: true,
			canComments: true,
			languageHidden: !isDialogAvailable(customization(), 'options'),
			...reviewClearState({ read: read?.getSnapshot() ?? COMMENT_READ_OFF, host }, customization()),
		});
	};
	const stopTracking = trackActiveComment(doc, (id) => {
		if (id !== activeCommentId) {
			activeCommentId = id;
			refresh();
		}
	});
	const stopRead = read?.subscribe(refresh);
	section.addEventListener('command-request', (event) => {
		const id = (event as RibbonCommandRequestEvent).detail.id;
		const proofed = runReviewProofing(id, {
			providers: providers(),
			host: () => handlers.reviewComments,
			editable,
			translate: t,
			origin: section,
		});
		if (proofed) {
			return;
		}
		if (runReviewClearCommand(id, { read, host: handlers.reviewComments, editable })) {
			return;
		}
		if (isReviewCommentCommand(id)) {
			const navigation = id === 'review.comments.previous' || id === 'review.comments.next';
			const host = handlers.reviewComments;
			if (host && (navigation || editable)) {
				const next = runReviewCommentCommand(id, host, activeCommentId);
				if (next !== undefined) {
					activeCommentId = next;
					refresh();
				}
			}
			return;
		}
		switch (id) {
			case 'review.proofing.spelling':
				handlers.toggleSpellCheck();
				break;
			case 'review.accessibility.check':
				handlers.openAccessibility();
				break;
			case 'review.language.language':
				handlers.openSettings('general');
				break;
			case 'review.compare.compare':
				if (editable) {
					handlers.openCompare();
				}
				break;
			case 'review.comments.newComment':
				handlers.openComments();
				break;
			case 'review.comments.showComments':
				handlers.openComments(true);
				break;
		}
	});
	refresh();
	return {
		el,
		setEditable(value) {
			editable = value;
			refresh();
		},
		setSpellCheck(value) {
			spellCheck = value;
			refresh();
		},
		setCommentsOpen(open) {
			commentsOpen = open;
			refresh();
		},
		destroy() {
			stopTracking();
			stopRead?.();
		},
	};
}
