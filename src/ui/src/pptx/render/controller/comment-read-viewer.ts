/**
 * The comment read state of a whole viewer: `createCommentReadController` with its settings taken
 * from the host's customization and the user's options, its messages read out in the editor, and a
 * comment the user picks there (its row in the pane, or the row its marker opens) counted as read.
 *
 * @module render/controller/comment-read-viewer
 */
import { trackActiveComment } from '../comment-navigation';
import type { ResolvedCustomization } from '../customization';
import { createLiveMessage } from '../live-message';
import type { ViewerOptions } from '../options/viewer-options';
import {
	createCommentReadController,
	type CommentReadController,
	type CommentReadControllerDeps,
} from './comment-read-controller';

export interface ViewerCommentReadDeps extends Pick<
	CommentReadControllerDeps,
	'slides' | 'currentSlide' | 'viewing'
> {
	/** The name the host or the user chose; never the fallback author. */
	author(): string | undefined;
	customization(): Pick<ResolvedCustomization, 'commentReadState'>;
	options(): Pick<ViewerOptions, 'advanced'>;
	/** The editor: where comments are picked, and where messages to screen readers go. */
	root(): HTMLElement | null | undefined;
	translate(key: string): string;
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
		sync() {
			track(deps.root() ?? undefined);
			controller.sync();
		},
		dispose() {
			track(undefined);
			controller.dispose();
			message.remove();
		},
	};
}
