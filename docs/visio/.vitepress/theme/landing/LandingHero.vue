<script setup lang="ts">
import { withBase } from 'vitepress';

import ProductHero from '../../../../suite/theme/ProductHero.vue';
import InstallPicker from '../../../../suite/theme/InstallPicker.vue';
import { FRAMEWORKS } from './code/samples';
import { useLandingCopy } from './copy';

const copy = useLandingCopy();
</script>

<template>
	<ProductHero
		app="vsdx"
		letter="V"
		:hero="copy.hero"
		:guide="withBase(copy.hero.start.href)"
		demo="#live-demo"
		:demo-label="copy.hero.demo"
		:caption="copy.hero.frameCaption"
		:try-label="copy.hero.frameTry"
		:image="withBase('/hero-viewer.png')"
		:alt="copy.hero.frameAlt"
	>
		<InstallPicker :frameworks="FRAMEWORKS" :hero="copy.hero" />
	</ProductHero>
</template>
