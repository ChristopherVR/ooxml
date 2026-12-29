/**
 * The comment read state of a whole viewer: `createCommentReadController` with its settings taken
 * from the host's customization and the user's options, its messages read out in the editor, and a
 * comment the user picks there (its row in the pane, or the row its marker opens) counted as read.
 *
 * @module render/controller/comment-read-viewer
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { trackActiveComment } from '../comment-navigation';
import type { ResolvedCustomization } from '../customization';
import { createLiveMessage } from '../live-message';
import type { ViewerOptions } from '../options/viewer-options';
import {
	createCommentReadController,
	type CommentReadController,
	type CommentReadControllerDeps,
} from './comment-read-controller';
import type { CommentReadState } from './comment-read-controller';
import { createSlideChangesController, type SlideChangesState } from './slide-changes-controller';

export interface ViewerCommentReadDeps extends Pick<
	CommentReadControllerDeps,
	'slides' | 'currentSlide' | 'viewing'
> {
	/** The name the host or the user chose; never the fallback author. */
	author(): string | undefined;
	customization(): Pick<ResolvedCustomization, 'commentReadState' | 'slideChanges'>;
	options(): Pick<ViewerOptions, 'advanced'>;
	/** The editor: where comments are picked, and where messages to screen readers go. */
	root(): HTMLElement | null | undefined;
	translate(key: string, params?: Record<string, string | number>): string;
}

export function createViewerCommentRead(deps: ViewerCommentReadDeps): CommentReadController {
	const message = createLiveMessage(deps.root, 'comments');
	const controller = createCommentReadController({
		slides: deps.slides,
		currentSlide: deps.currentSlide,
		viewing: deps.viewing,
		settings: () => ({
			readState: deps.customization().commentReadState,
			options: deps.options().advanced,
			author: deps.author(),
		}),
		announce: (labelKey) => message.say(deps.translate(labelKey)),
	});
	const changes = createSlideChangesController({
		slides: () => deps.slides() as readonly PptxSlide[],
		currentSlide: deps.currentSlide,
		viewing: deps.viewing,
		settings: () => ({
			state: deps.customization().slideChanges,
			remember: deps.options().advanced.rememberReadComments,
		}),
	});
	let merged:
		| { read: CommentReadState; changes: SlideChangesState; state: CommentReadState }
		| undefined;
	const getSnapshot = (): CommentReadState => {
		const read = controller.getSnapshot();
		const slideChanges = changes.getSnapshot();
		if (!slideChanges) return read;
		if (merged?.read !== read || merged.changes !== slideChanges) {
			merged = { read, changes: slideChanges, state: { ...read, slideChanges } };
		}
		return merged.state;
	};
	let closeDialog: (() => void) | undefined;
	let tracked: HTMLElement | undefined;
	let stopTracking: (() => void) | undefined;
	const track = (root: HTMLElement | undefined): void => {
		if (root === tracked) return;
		stopTracking?.();
		tracked = root;
		stopTracking = root && trackActiveComment(root, controller.select);
	};
	return {
		...controller,
		getSnapshot,
		subscribe(listener) {
			const stops = [controller.subscribe(listener), changes.subscribe(listener)];
			return () => stops.forEach((stop) => stop());
		},
		sync() {
			track(deps.root() ?? undefined);
			controller.sync();
			changes.sync();
		},
		markAllRead() {
			const commentsUnread = !!controller.getSnapshot().ribbon?.unread;
			controller.markAllRead();
			if (changes.markAllRead() && !commentsUnread) {
				message.say(deps.translate('pptx.slideChanges.allMarkedRead'));
			}
		},
		showChanges(goToSlide) {
			const root = deps.root();
			if (!root) return;
			import('../slide-changes-dialog').then(
				({ openSlideChangesDialog }) => {
					closeDialog?.();
					closeDialog = openSlideChangesDialog({
						root,
						translate: deps.translate,
						changes,
						goToSlide,
					});
				},
				() => {},
			);
		},
		dispose() {
			closeDialog?.();
			closeDialog = undefined;
			track(undefined);
			changes.dispose();
			controller.dispose();
			message.remove();
		},
	};
}
