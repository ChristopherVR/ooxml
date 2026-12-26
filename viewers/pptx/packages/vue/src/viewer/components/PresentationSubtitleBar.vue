<script setup lang="ts">
import {
	captionBarPlacement,
	captionDisplayText,
	listenForCaptions,
	subtitleRecognitionLanguage,
	subtitleSettingsFromOptions,
	DEFAULT_VIEWER_OPTIONS,
} from 'ooxml-ui/pptx';
import type { SpeechSupportState } from 'ooxml-ui/pptx';
import { computed, inject, ref, watch } from 'vue';
import { useI18n } from 'vue-i18n';

import { ViewerOptionsKey } from '../composables/useViewerOptionsStore';

/**
 * PresentationSubtitleBar - live subtitle/caption bar shown during presentation
 * mode. Uses the Web Speech API (`SpeechRecognition` / `webkitSpeechRecognition`)
 * when available and falls back to a "not supported" message otherwise. Vue port
 * of the React `PresentationSubtitleBar`.
 *
 * Recognition runs only while `visible` is true; toggling `visible` off stops
 * the recogniser and clears the caption.
 */

const props = defineProps<{
	visible: boolean;
	/** Leaves the notes of Presenter View free. */
	isPresenterView?: boolean;
}>();

const emit = defineEmits<{ caption: [text: string] }>();

const { t } = useI18n();
const options = inject(ViewerOptionsKey, ref(DEFAULT_VIEWER_OPTIONS));
const language = computed(() =>
	subtitleRecognitionLanguage(
		subtitleSettingsFromOptions(options.value),
		typeof navigator === 'undefined' ? 'en-US' : navigator.language,
	),
);

const captionText = ref('');
const supportState = ref<SpeechSupportState>('unknown');

watch(
	() => [props.visible, language.value] as const,
	([visible, spoken], _old, onCleanup) => {
		captionText.value = '';
		// Nothing listens while the page is written on a server.
		if (!visible || typeof window === 'undefined') {
			return;
		}
		supportState.value = 'supported';
		onCleanup(
			listenForCaptions({
				language: spoken,
				onCaption(caption) {
					captionText.value = caption;
					emit('caption', caption);
				},
				onFailure(state) {
					supportState.value = state;
				},
			}),
		);
	},
	{ immediate: true },
);

const renderedText = computed<string>(() =>
	captionDisplayText(
		supportState.value,
		captionText.value,
		t('pptx.subtitles.notSupported'),
		t('pptx.subtitles.listening'),
		t('pptx.record.microphoneFailed'),
	),
);
</script>

<template>
	<div
		v-if="visible"
		class="pptx-vue-subtitle-bar absolute z-[70] min-w-[300px] -translate-x-1/2"
		:style="{ ...captionBarPlacement(isPresenterView) }"
	>
		<div
			class="pptx-vue-subtitle-inner rounded-lg border border-white/10 bg-black/75 px-6 py-3 backdrop-blur-sm"
		>
			<p class="pptx-vue-subtitle-text m-0 text-center text-[15px] italic text-white/70">
				{{ renderedText }}
			</p>
		</div>
	</div>
</template>
