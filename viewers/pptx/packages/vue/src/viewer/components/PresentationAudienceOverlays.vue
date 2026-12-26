<script setup lang="ts">
/**
 * PresentationAudienceOverlays: the whole-screen things a presenter pushes onto
 * the audience display from presenter view (the screen blackout and the live
 * caption line).
 *
 * Both are driven purely by the presenter-session snapshot and cover the
 * display, letterbox bars included, so they sit in the OVERLAY's coordinate
 * space, not the slide's. The ink and the laser are placed by fraction of the
 * slide and live inside the slide frame instead (`PresentationInkMirror`).
 */
import type { PresentationSnapshot } from 'ooxml-ui/pptx';

defineProps<{
	snapshot: PresentationSnapshot;
	/** The presenter's own display shows the captions in its caption bar. */
	hideCaption?: boolean;
}>();
</script>

<template>
	<!--
		The blackout sheet is decorative: PowerPoint still advances the show when
		the presenter clicks a blanked screen, and the ink overlay (raised above
		this sheet while blanked) must keep receiving the presses that draw on the
		"blackboard". A sheet that swallowed pointer input would strand the show.
	-->
	<div
		v-if="snapshot.blackout !== 'none'"
		class="pointer-events-none absolute inset-0 z-[75]"
		data-pptx-blackout
		:style="{ background: snapshot.blackout }"
	/>
	<div
		v-if="!hideCaption && snapshot.subtitlesVisible && snapshot.caption"
		class="pointer-events-none absolute inset-x-[10%] bottom-8 z-[77] rounded-lg bg-black/80 px-6 py-3 text-center text-xl text-white"
	>
		{{ snapshot.caption }}
	</div>
</template>
