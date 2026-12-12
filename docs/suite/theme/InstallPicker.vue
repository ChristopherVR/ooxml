<script setup lang="ts">
import { computed, ref } from 'vue';

type Framework = { id: string; label: string } & ({ install: string } | { entry: string });

const props = defineProps<{
	frameworks: readonly Framework[];
	hero: {
		copyLabel: string;
		copiedLabel: string;
		entryLabel?: string;
		notPublished?: string;
	};
}>();

const selected = ref(0);
const command = computed(() => {
	const framework = props.frameworks[selected.value];
	if (!framework) return '';
	return 'install' in framework ? framework.install : `npm install ${framework.entry}`;
});
const copied = ref('');
let timer: ReturnType<typeof setTimeout> | undefined;

async function copyCommand() {
	const text = command.value;
	try {
		await navigator.clipboard.writeText(text);
		copied.value = text;
		clearTimeout(timer);
		timer = setTimeout(() => (copied.value = ''), 1600);
	} catch {
		// The visible command remains selectable when clipboard access is unavailable.
	}
}
</script>

<template>
	<div class="pv-install">
		<div class="pv-install__tabs">
			<label v-for="(fw, index) in frameworks" :key="fw.id" class="pv-install__tab">
				<input v-model="selected" type="radio" name="install-framework" :value="index" />
				{{ fw.label }}
			</label>
		</div>
		<div class="pv-install__row">
			<span v-if="hero.entryLabel" class="pv-install__label">{{ hero.entryLabel }}</span>
			<code class="pv-install__cmd" aria-live="polite">{{ command }}</code>
			<button type="button" class="pv-install__copy" @click="copyCommand">
				{{ copied === command ? hero.copiedLabel : hero.copyLabel }}
			</button>
		</div>
		<p v-if="hero.notPublished" class="pv-install__note">{{ hero.notPublished }}</p>
	</div>
</template>
