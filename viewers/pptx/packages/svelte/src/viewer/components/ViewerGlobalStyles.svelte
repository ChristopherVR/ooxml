<script lang="ts">
	// No props, no markup: this component exists only so its style block below
	// is emitted whenever the viewer is mounted. See the comment above that block.
	export {};
</script>

<!--
	ViewerGlobalStyles: the viewer's document-level (`:global`) chrome rules,
	split out of `PowerPointViewer.svelte` to keep that file under the repo's
	file-size budget.

	This component renders nothing; it exists only so its style block is emitted
	whenever the viewer is mounted. Every rule here is deliberately global: it
	targets descendants rendered by other components (focus rings, touch-target
	minimums, the reduced-motion escape hatch, the grid overlay, and the
	small-viewport chrome hiding), which a component-scoped rule in the viewer
	root cannot reach.
-->

<style>
	/* A layout-neutral wrapper that only carries a `data-ribbon-group` /
	   `data-ribbon-control` catalogue id (shared ribbon customisation). */
	:global(.pptx-svelte-viewer .pptx-svelte-rb-contents) {
		display: contents;
	}

	:global(
		.pptx-svelte-viewer
			:is(button, a, input, select, textarea, [tabindex]):not(
				[data-pptx-search-input]
			):focus-visible
	) {
		outline: 2px solid var(--pptx-ring, var(--office-ring, #2563eb)) !important;
		outline-offset: 2px;
	}

	:global(
		.pptx-svelte-viewer
			:is(button, [role='button']):not([role='switch']):not([data-pptx-compact]):not(
				[data-pptx-backstage-nav-item]
			)
	) {
		min-width: 24px;
		min-height: 24px;
		touch-action: manipulation;
	}

	@media (prefers-reduced-motion: reduce) {
		:global(.pptx-svelte-viewer *),
		:global(.pptx-svelte-viewer *::before),
		:global(.pptx-svelte-viewer *::after) {
			animation-duration: 0.01ms !important;
			animation-iteration-count: 1 !important;
			transition-duration: 0.01ms !important;
			scroll-behavior: auto !important;
		}
	}

	:global(.pptx-svelte-reduced-motion *) {
		animation-duration: 0.01ms !important;
		transition-duration: 0.01ms !important;
	}

	/* ── Display optimization (Options > General > "Optimize for compatibility")
	 * Drops shadow/blur/blend-mode effects across the viewer, mirroring
	 * PowerPoint's own degraded-effects mode for older/weaker hardware. See
	 * `resolveOptionRootClasses` in pptx-viewer-shared.
	 */
	:global(.pptx-svelte-viewer.pptx-svelte-compat-display *),
	:global(.pptx-svelte-viewer.pptx-svelte-compat-display *::before),
	:global(.pptx-svelte-viewer.pptx-svelte-compat-display *::after) {
		box-shadow: none !important;
		backdrop-filter: none !important;
		-webkit-backdrop-filter: none !important;
		mix-blend-mode: normal !important;
	}

	/* ── Hardware acceleration (Options > Advanced > "Disable hardware
	 * graphics acceleration"). Strips the GPU-compositing hints (will-change,
	 * backface-visibility, perspective) transitions/3D effects rely on, for
	 * users on underpowered/unstable graphics drivers. See
	 * `resolveOptionRootClasses` in pptx-viewer-shared.
	 */
	:global(.pptx-svelte-viewer.pptx-svelte-no-hw-accel *),
	:global(.pptx-svelte-viewer.pptx-svelte-no-hw-accel *::before),
	:global(.pptx-svelte-viewer.pptx-svelte-no-hw-accel *::after) {
		will-change: auto !important;
		backface-visibility: visible !important;
		perspective: none !important;
	}

	:global(.pptx-svelte-show-grid .pptx-svelte-stage-holder)::after {
		position: absolute;
		inset: 0;
		z-index: 4;
		pointer-events: none;
		background-image:
			linear-gradient(#64748b22 1px, transparent 1px),
			linear-gradient(90deg, #64748b22 1px, transparent 1px);
		/*
		 * `--pptx-grid-size` is set inline on `.pptx-svelte-stage-holder` from
		 * the deck's authored `viewProperties.gridSpacing` (via
		 * `computeGridSpacingPx`); 12px matches this binding's existing default
		 * when the deck has none.
		 */
		background-size: var(--pptx-grid-size, 12px) var(--pptx-grid-size, 12px);
		content: '';
	}

	@media (forced-colors: active) {
		:global(
			.pptx-svelte-viewer
				:is(button, a, input, select, textarea, [tabindex]):not(
					[data-pptx-search-input]
				):focus-visible
		) {
			outline-color: Highlight;
		}
		:global(.pptx-svelte-viewer [data-pptx-search-surface]:focus-within) {
			outline: 2px solid Highlight;
			outline-offset: 2px;
		}
		/* Contrast themes drop the accent fills that mark a pressed toggle, a selected tab or option and
		 * the current slide. !important keeps a more specific accent rule from winning over these. */
		:global(.pptx-svelte-viewer :is([aria-pressed='true'], [aria-selected='true'])) {
			forced-color-adjust: none;
			background: Highlight !important;
			color: HighlightText !important;
		}
		/* Text inside takes that colour as well, except on a slide in a selected tile (author-colors.ts). */
		:global(
			.pptx-svelte-viewer
				:is([aria-pressed='true'], [aria-selected='true'])
				*:not([style*='forced-color-adjust'], [style*='forced-color-adjust'] *)
		) {
			color: inherit !important;
		}
		/* An icon on the accent has no text background of its own, so it needs the matching pair. */
		:global(
			.pptx-svelte-viewer
				:is(
					.pptx-svelte-ai-send.is-ready,
					.pptx-svelte-ai-focus-merge,
					.pptx-svelte-ai-focus-btn.is-active,
					.pptx-svelte-ai-focus-done,
					.pptx-svelte-ai-history-new,
					.pptx-svelte-ai-accept-all,
					.pptx-svelte-ai-proposal-btn.is-accept,
					.pptx-svelte-review-heading button,
					.pptx-svelte-comments-compose button,
					.pptx-svelte-comment-reply-submit,
					.bs .avatar
				)
		) {
			forced-color-adjust: none;
			background: Highlight !important;
			color: HighlightText !important;
		}
		:global(.pptx-svelte-viewer [aria-current]:not([aria-current='false'])) {
			outline: 2px solid Highlight !important;
			outline-offset: -2px;
		}
	}

	@media (max-width: 767px), (max-width: 1023px) and (max-height: 520px) {
		:global(.pptx-svelte-ribbon),
		:global(.pptx-svelte-toolbar),
		:global(.pptx-svelte-statusbar),
		:global(.pptx-svelte-thumbs),
		:global(.pptx-svelte-inspector) {
			display: none !important;
		}

		:global(.pptx-svelte-viewport) {
			padding-bottom: 56px;
		}
	}
</style>
