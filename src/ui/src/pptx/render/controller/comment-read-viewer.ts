/**
 * The comment read state of a whole viewer: `createCommentReadController` with its settings taken
 * from the host's customization and the user's options, and its messages read out in the editor.
 *
 * @module render/controller/comment-read-viewer
 */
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
	/** The editor, for messages to screen readers. */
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
	return {
		...controller,
		dispose() {
			controller.dispose();
			message.remove();
		},
	};
}
