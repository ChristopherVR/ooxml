<script setup lang="ts">
import { buildRecordRibbon, runRecordRibbonAction } from 'ooxml-ui/pptx';
import type { RecordTarget, RibbonCommandRequestEvent } from 'ooxml-ui/pptx';
import { computed } from 'vue';
import { useI18n } from 'vue-i18n';

const props = withDefaults(
	defineProps<{
		onRecordFromBeginning: () => void;
		onRecordFromCurrent: () => void;
		/** False where nothing can be put on the slides. */
		canRecord?: boolean;
		getTarget?: (() => RecordTarget | undefined) | undefined;
	}>(),
	{ canRecord: true, getTarget: undefined },
);
const { t } = useI18n();
const groups = computed(() => buildRecordRibbon(t, props.getTarget?.(), props.canRecord));
function request(event: Event): void {
	const id = (event as RibbonCommandRequestEvent).detail.id;
	if (id === 'record.record.fromBeginning') {
		props.onRecordFromBeginning();
	} else if (id === 'record.record.fromCurrent') {
		props.onRecordFromCurrent();
	} else if (event.currentTarget instanceof HTMLElement)
		runRecordRibbonAction(event.currentTarget, id, () => props.getTarget?.(), t);
}
</script>

<template><pptx-ui-ribbon-section :groups.prop="groups" @command-request="request" /></template>
