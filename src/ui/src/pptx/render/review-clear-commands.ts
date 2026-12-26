/**
 * Review > Mark All as Read and Hide Ink's Delete All Ink, for every binding's Review tab: what
 * the ribbon needs to know about them, and running them.
 *
 * @module render/review-clear-commands
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { ResolvedCustomization } from './customization';
import type { CommentReadController } from './controller/comment-read-controller';
import { inkToDelete, isInkDeleteCommand, runInkDeleteCommand } from './ink-delete-command';
import type { ReviewCommentsHost } from './review-comment-commands';
import type { ReviewRibbonState } from './ribbon-review-commands';

export interface ReviewClearInput {
	/** The viewer's read state; undefined where a shell has none. */
	readonly read: Pick<CommentReadController, 'getSnapshot' | 'markAllRead'> | undefined;
	readonly host: Pick<ReviewCommentsHost, 'currentSlide' | 'deck'> | undefined;
}

/** The part of `ReviewRibbonState` these commands need. */
export function reviewClearState(
	{ read, host }: ReviewClearInput,
	customization: Pick<ResolvedCustomization, 'hiddenRibbonControls'>,
): Pick<ReviewRibbonState, 'commentReadState' | 'ink'> {
	const readState = read?.getSnapshot().ribbon;
	const slides: readonly PptxSlide[] | undefined = host?.deck?.slides();
	return {
		...(readState ? { commentReadState: readState } : {}),
		...(host && slides ? { ink: inkToDelete(slides, host.currentSlide(), customization) } : {}),
	};
}

/**
 * Runs one of these commands; false leaves `id` to the caller. Marking as read changes no slide,
 * so it also runs in a read-only presentation.
 */
export function runReviewClearCommand(
	id: string,
	{ read, host, editable }: ReviewClearInput & { readonly editable: boolean },
): boolean {
	if (id === 'review.compare.markAllRead') {
		read?.markAllRead();
		return true;
	}
	if (!isInkDeleteCommand(id)) return false;
	if (editable && host) runInkDeleteCommand(id, host);
	return true;
}
