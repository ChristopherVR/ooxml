<script setup lang="ts">
/**
 * PresentationEndScreen - the black "End of slide show" screen shown once the
 * show has run past its last slide, when Options > Advanced > "End with black
 * slide" is on. A click (or the next forward advance) exits the presentation.
 *
 * Without it the end-of-show state was invisible: the deck kept painting its
 * last slide, a backward press was silently swallowed and the next forward
 * press ended the show with no warning (issue #106). Vue port of React's
 * `PresentationEndOverlay`.
 *
 * With `exits` false (an audience display, which cannot leave the show) the
 * screen is inert and its caption, `labelKey`, does not offer to exit (#1138).
 */
import { useI18n } from 'vue-i18n';

withDefaults(defineProps<{ labelKey?: string; exits?: boolean }>(), {
	labelKey: 'pptx.presentation.endOfSlideShow',
	exits: true,
});
const emit = defineEmits<{ (e: 'exit'): void }>();

const { t } = useI18n();
</script>

<template>
	<button
		type="button"
		class="pptx-vue-presentation-end absolute inset-0 z-[90] flex cursor-default items-start bg-black text-left"
		data-pptx-end-of-show
		:disabled="!exits"
		@click.stop="exits && emit('exit')"
	>
		<span class="px-4 py-3 text-[12px] text-white/70">
			{{ t(labelKey) }}
		</span>
	</button>
</template>
