<script setup lang="ts">
import { withBase } from 'vitepress';

import ProductHero from '../../../../suite/theme/ProductHero.vue';
import { useLandingCopy } from './copy';

const copy = useLandingCopy();
</script>

<template>
	<ProductHero
		app="teams"
		letter="T"
		:hero="copy.hero"
		:guide="withBase(copy.hero.start.href)"
		:demo="withBase(copy.hero.demo.href)"
		:demo-label="copy.hero.demo.text"
		:caption="copy.hero.frameLabel"
		:try-label="copy.hero.tryLabel"
		:image="withBase('/hero-workspace.png')"
		:alt="copy.hero.imageAlt"
	>
		<pre><code>npm install openteams-react-viewer
npx openteams-server</code></pre>
	</ProductHero>
</template>
