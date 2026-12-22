<script setup lang="ts">
/**
 * OptionsRibbonPane - Options > Customize Ribbon: the shared customizer for PowerPoint's tabs,
 * plus the keyboard-shortcut reference. Vue counterpart of React's
 * `settings/OptionsRibbonPane.tsx`.
 */
import type {
	RibbonLayout,
	RibbonLayoutChangeEvent,
	ToolbarActionId,
	ViewerOptions,
} from 'ooxml-ui/pptx';
import { buildRibbonCustomizerState, SHORTCUT_REFERENCE_ITEMS } from 'ooxml-ui/pptx';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

const props = defineProps<{
	options: ViewerOptions;
	/** The host's hidden actions: Customize Ribbon leaves the tabs among them out. */
	hiddenActions?: readonly ToolbarActionId[];
	onRibbonLayoutChange: (layout: RibbonLayout) => void;
}>();

const { t } = useI18n();

const shortcuts = SHORTCUT_REFERENCE_ITEMS;
const customizer = computed(() =>
	buildRibbonCustomizerState(props.options.ribbon, (key) => t(key), props.hiddenActions),
);
const onLayout = (event: Event) =>
	props.onRibbonLayoutChange((event as RibbonLayoutChangeEvent).detail.layout);
</script>

<template>
	<div class="pptx-vue-options-ribbon space-y-5">
		<section>
			<h3
				class="mb-1 border-b border-border/60 pb-1 text-xs font-semibold uppercase tracking-wide text-muted-foreground"
			>
				{{ t('pptx.options.ribbon.tabsTitle') }}
			</h3>
			<pptx-ui-ribbon-customizer :state="customizer" @office-ribbon-layout="onLayout" />
		</section>

		<section>
			<h3
				class="mb-1 border-b border-border/60 pb-1 text-xs font-semibold uppercase tracking-wide text-muted-foreground"
			>
				{{ t('pptx.settings.keyboardShortcuts') }}
			</h3>
			<div class="space-y-0.5">
				<div
					v-for="(shortcut, i) in shortcuts"
					:key="shortcut.actionKey"
					class="pptx-vue-options-shortcut flex items-center justify-between gap-3 rounded px-3 py-2"
					:class="{ 'bg-muted/60': i % 2 === 0 }"
				>
					<span class="text-xs text-foreground">{{ t(shortcut.actionKey) }}</span>
					<span class="whitespace-nowrap font-mono text-[11px] text-muted-foreground">
						{{ shortcut.shortcut }}
					</span>
				</div>
			</div>
		</section>
	</div>
</template>
