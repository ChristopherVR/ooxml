<script setup lang="ts">
import { withBase } from 'vitepress';

import InstallPicker from '../../../../suite/theme/InstallPicker.vue';
import ProductHero from '../../../../suite/theme/ProductHero.vue';
import { FRAMEWORKS } from './code/samples';
import { useLandingCopy } from './copy';

const copy = useLandingCopy();
</script>

<template>
	<ProductHero
		app="pptx"
		letter="P"
		:hero="copy.hero"
		:guide="withBase(copy.hero.start.href)"
		demo="#live-demo"
		:demo-label="copy.hero.demo"
		:caption="copy.hero.frameCaption"
		:try-label="copy.hero.frameTry"
		:image="withBase('/hero-viewer.gif')"
		:poster="withBase('/docs-shots/editor.jpg')"
		:alt="copy.hero.frameAlt"
	>
		<InstallPicker :frameworks="FRAMEWORKS" :hero="copy.hero" />
	</ProductHero>
</template>
