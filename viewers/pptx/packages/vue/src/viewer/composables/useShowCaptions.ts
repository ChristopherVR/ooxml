import { areCaptionsOn } from 'ooxml-ui/pptx';
import type { PresentationSnapshot } from 'ooxml-ui/pptx';
import type { PptxPresentationProperties } from 'pptx-viewer-core';
import { computed, watch } from 'vue';
import type { ComputedRef } from 'vue';

import { useResolvedCustomization } from './useViewerCustomization';

export interface UseShowCaptionsInput {
	properties: () => PptxPresentationProperties | undefined;
	/** False on an audience display, which shows the presenter's captions. */
	isLocal: boolean;
	isPresenterView: () => boolean;
	isMobile: () => boolean;
	/** The Subtitles command: the one switch of the captions. */
	toggle: () => void;
	updateSnapshot: (patch: Partial<PresentationSnapshot>) => void;
}

/** Live captions of a running show. From Presenter View they also go to the audience window. */
export function useShowCaptions(input: UseShowCaptionsInput): {
	captionsOn: ComputedRef<boolean>;
	toggleCaptions: () => void;
	onCaption: (caption: string) => void;
} {
	const customization = useResolvedCustomization();
	const captionsOn = computed(
		() =>
			input.isLocal &&
			areCaptionsOn(input.properties() ?? {}, customization.value) &&
			// Presenter View on a phone has no place for them and no audience window.
			!(input.isPresenterView() && input.isMobile()),
	);
	if (input.isLocal) {
		watch(
			() => captionsOn.value && input.isPresenterView(),
			(subtitlesVisible) => input.updateSnapshot({ subtitlesVisible, caption: '' }),
			{ immediate: true },
		);
	}
	return {
		captionsOn,
		toggleCaptions() {
			if (customization.value.captionsAllowed) {
				input.toggle();
			}
		},
		onCaption(caption) {
			if (input.isPresenterView()) {
				input.updateSnapshot({ caption });
			}
		},
	};
}
