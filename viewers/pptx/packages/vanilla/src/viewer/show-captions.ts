import { areCaptionsOn } from 'ooxml-ui/pptx';
import type { ResolvedCustomization } from 'ooxml-ui/pptx';

import type { PresenterCaptions } from './presenter';
import type { Store, ViewerState } from './state';

export interface ShowCaptionsDeps {
	store: Store<ViewerState>;
	captions: PresenterCaptions;
	getCustomization: () => ResolvedCustomization;
	/** False on an audience display, and where the show has no place for captions. */
	hasRoom: () => boolean;
}

/** Live captions while a slide show runs, for as long as Subtitles is on and the host allows it. */
export function attachShowCaptions(deps: ShowCaptionsDeps): { sync(): void; detach(): void } {
	const { store, captions } = deps;
	const sync = (): void => {
		const { presenting, presentationProperties } = store.get();
		const isOn =
			presenting &&
			deps.hasRoom() &&
			areCaptionsOn(presentationProperties, deps.getCustomization());
		if (isOn !== captions.isActive()) {
			captions.toggle();
		}
	};
	const unsubscribe = store.subscribe(sync);
	return {
		sync,
		detach() {
			unsubscribe();
			captions.dispose();
		},
	};
}
