import { mount } from '@vue/test-utils';
import { resolveCustomization } from 'ooxml-ui/pptx';
import type { ViewerCustomization } from 'ooxml-ui/pptx';
import type { PptxPresentationProperties } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { nextTick, ref, shallowRef } from 'vue';

import { useShowCaptions } from './useShowCaptions';
import { ViewerCustomizationKey } from './useViewerCustomization';

function harness(customization?: ViewerCustomization, isLocal = true) {
	const properties = ref<PptxPresentationProperties>({});
	const presenterView = ref(false);
	const mobile = ref(false);
	const updateSnapshot = vi.fn();
	const toggle = vi.fn(() => {
		properties.value = { showSubtitles: !properties.value.showSubtitles };
	});
	let captions!: ReturnType<typeof useShowCaptions>;
	mount(
		{
			setup() {
				captions = useShowCaptions({
					properties: () => properties.value,
					isLocal,
					isPresenterView: () => presenterView.value,
					isMobile: () => mobile.value,
					toggle,
					updateSnapshot,
				});
				return () => null;
			},
		},
		{
			global: {
				provide: {
					[ViewerCustomizationKey as symbol]: shallowRef(resolveCustomization(customization)),
				},
			},
		},
	);
	return { captions, mobile, presenterView, toggle, updateSnapshot };
}

describe('live captions of a show', () => {
	it('go to the audience window from Presenter View only', async () => {
		const { captions, mobile, presenterView, updateSnapshot } = harness();
		captions.toggleCaptions();
		expect(captions.captionsOn.value).toBeTruthy();
		captions.onCaption('not sent');
		presenterView.value = true;
		await nextTick();
		expect(updateSnapshot).toHaveBeenLastCalledWith({ subtitlesVisible: true, caption: '' });
		captions.onCaption('Welcome');
		expect(updateSnapshot).toHaveBeenLastCalledWith({ caption: 'Welcome' });
		expect(updateSnapshot).not.toHaveBeenCalledWith({ caption: 'not sent' });
		mobile.value = true;
		await nextTick();
		expect(captions.captionsOn.value).toBeFalsy();
		expect(updateSnapshot).toHaveBeenLastCalledWith({ subtitlesVisible: false, caption: '' });
	});

	it('never start in an audience window or against the host', () => {
		const audience = harness(undefined, false);
		audience.captions.toggleCaptions();
		expect(audience.captions.captionsOn.value).toBeFalsy();
		const off = harness({ captions: { enabled: false } });
		off.captions.toggleCaptions();
		expect(off.toggle).not.toHaveBeenCalled();
		expect(off.captions.captionsOn.value).toBeFalsy();
	});
});
