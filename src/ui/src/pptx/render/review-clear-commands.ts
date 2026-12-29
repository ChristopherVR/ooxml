/**
 * Review > Mark All as Read and Hide Ink's Delete All Ink, for every binding's Review tab: what
 * the ribbon needs to know about them, and running them.
 *
 * @module render/review-clear-commands
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { ResolvedCustomization } from './customization';
import type { CommentReadController, CommentReadState } from './controller/comment-read-controller';
import { inkToDelete, isInkDeleteCommand, runInkDeleteCommand } from './ink-delete-command';
import type { ReviewCommentsHost } from './review-comment-commands';
import type { ReviewRibbonState } from './ribbon-review-commands';

type InkHost = Pick<ReviewCommentsHost, 'currentSlide' | 'deck' | 'goToSlide'> | undefined;

/** The part of `ReviewRibbonState` these commands need, from the snapshot of the read state. */
export function reviewClearState(
	{ read, host }: { readonly read: CommentReadState; readonly host: InkHost },
	customization: Pick<ResolvedCustomization, 'hiddenRibbonControls'>,
): Pick<ReviewRibbonState, 'commentReadState' | 'slideChanges' | 'ink'> {
	const slides: readonly PptxSlide[] | undefined = host?.deck?.slides();
	return {
		...(read.ribbon ? { commentReadState: read.ribbon } : {}),
		...(read.slideChanges ? { slideChanges: { count: read.slideChanges.count } } : {}),
		...(host && slides ? { ink: inkToDelete(slides, host.currentSlide(), customization) } : {}),
	};
}

/**
 * Runs one of these commands; false leaves `id` to the caller. Marking as read changes no slide,
 * so it also runs in a read-only presentation.
 */
export function runReviewClearCommand(
	id: string,
	{
		read,
		host,
		editable,
	}: {
		/** The viewer's controller; undefined where a shell has none. */
		readonly read: Pick<CommentReadController, 'markAllRead' | 'showChanges'> | undefined;
		readonly host: InkHost;
		readonly editable: boolean;
	},
): boolean {
	if (id === 'review.compare.markAllRead') {
		read?.markAllRead();
		return true;
	}
	if (id === 'review.compare.showChanges') {
		if (host) read?.showChanges?.((index) => host.goToSlide(index));
		return true;
	}
	if (!isInkDeleteCommand(id)) return false;
	if (editable && host) runInkDeleteCommand(id, host);
	return true;
}
