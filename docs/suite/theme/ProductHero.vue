<script setup lang="ts">
// Each site resolves its own localized links and supplies its own install control.
defineProps<{
	hero: {
		titleTop: string;
		titleAccent: string;
		sub: string;
		kicker: string;
		start: { text: string };
	};
	app: 'docx' | 'xlsx' | 'pptx' | 'vsdx' | 'teams';
	letter: string;
	guide: string;
	demo: string;
	demoLabel: string;
	caption: string;
	tryLabel: string;
	image: string;
	alt: string;
	poster?: string;
}>();
</script>

<template>
	<section class="product-hero" :data-start="app">
		<div class="product-intro">
			<div class="product-copy">
				<h1>{{ hero.titleTop }}<br />{{ hero.titleAccent }}</h1>
				<p>{{ hero.sub }}</p>
				<div class="product-actions">
					<a :href="guide">
						<svg viewBox="0 0 24 24" aria-hidden="true">
							<path d="M12 6Q7 3 2 5v14q5-2 10 1 5-3 10-1V5q-5-2-10 1v14" />
						</svg>
						{{ hero.start.text }}
					</a>
					<a :href="demo" target="_self">
						<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 4v16l14-8Z" /></svg>
						{{ demoLabel }}
					</a>
				</div>
				<ul class="product-facts">
					<li v-for="fact in hero.kicker.split(' · ')" :key="fact">{{ fact }}</li>
				</ul>
			</div>
			<div class="product-stage">
				<svg class="product-wave" viewBox="0 0 800 440" aria-hidden="true">
					<defs>
						<linearGradient id="product-flow">
							<stop stop-color="currentColor" stop-opacity="0" />
							<stop offset=".35" stop-color="currentColor" />
							<stop offset=".72" stop-color="currentColor" />
							<stop offset="1" stop-color="currentColor" stop-opacity="0" />
						</linearGradient>
					</defs>
					<g stroke="url(#product-flow)" fill="url(#product-flow)" fill-opacity=".22">
						<path
							d="M-120 370C148 350 183 -58 511 127S861 156 1092 -40C810 275 696 330 488 185S187 390 -120 370"
						/>
						<path
							d="M-120 370C180 421 182 8 483 218S804 275 1105 -40C885 240 757 469 472 266S190 443 -120 370"
						/>
						<path d="M-120 370C164 501 181 65 448 301S843 327 1110 -40" fill="none" />
					</g>
				</svg>
				<a class="product-frame" :href="demo" target="_self">
					<span class="product-caption">
						<span>{{ caption }}</span>
						<strong>{{ tryLabel }}</strong>
					</span>
					<picture>
						<source v-if="poster" media="(prefers-reduced-motion: reduce)" :srcset="poster" />
						<img
							:src="image"
							:alt="alt"
							:width="app === 'pptx' ? 960 : 1440"
							:height="app === 'pptx' ? 540 : 900"
							fetchpriority="high"
						/>
					</picture>
					<span class="start-icon" aria-hidden="true"
						><span class="app-badge">{{ letter }}</span></span
					>
				</a>
			</div>
		</div>
		<div class="product-install"><slot /></div>
	</section>
</template>
