import type {
	LiveDocumentController,
	PptxPresenterSessionOptions,
	PresenterSessionHandoffError,
} from 'ooxml-ui/pptx';
/**
 * The host's `presenterSession` prop for the slide show overlay, which opens the audience
 * window. `PowerPointViewer.vue` provides it with the error report that turns a failed hand-off
 * into the viewer's `error` event; an overlay rendered standalone sees none (the defaults:
 * IndexedDB, BroadcastChannel and this page's address).
 */
import { inject } from 'vue';
import type { InjectionKey } from 'vue';

export interface ViewerPresenterSessionHost {
	/** The host's hand-off hooks, read when the overlay mounts. */
	options: () => PptxPresenterSessionOptions | undefined;
	/** The deck could not be handed to the audience window, which was closed. */
	onHandoffError: (error: PresenterSessionHandoffError) => void;
	/** The open presentation, for the audience window and for Keep Slides Updated. */
	live?: LiveDocumentController;
}

export const ViewerPresenterSessionKey: InjectionKey<ViewerPresenterSessionHost> = Symbol(
	'pptx-viewer-presenter-session',
);

/** The viewer's presenter-session host, or the defaults outside a viewer. */
export function useViewerPresenterSession(): ViewerPresenterSessionHost {
	return inject(ViewerPresenterSessionKey, {
		options: () => undefined,
		onHandoffError: (error) => console.error(error),
	});
}
