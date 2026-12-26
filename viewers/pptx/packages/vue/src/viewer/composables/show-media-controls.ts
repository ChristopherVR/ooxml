import type { InjectionKey, MaybeRefOrGetter } from 'vue';

/**
 * The deck's Slide Show > Show Media Controls (`p14:showMediaCtrls`): whether a
 * running show offers the hover control bar on its video and audio.
 * `PowerPointViewer` provides it; outside a viewer it is on, PowerPoint's default.
 */
export const ShowMediaControlsKey: InjectionKey<MaybeRefOrGetter<boolean>> = Symbol(
	'pptx-vue-show-media-controls',
);

/**
 * The deck's Slide Show > Play Narrations (`p:showPr/@showNarration`): whether a running show lets
 * the narration of its slides be heard. On outside a viewer, PowerPoint's default.
 */
export const PlayNarrationsKey: InjectionKey<MaybeRefOrGetter<boolean>> = Symbol(
	'pptx-vue-play-narrations',
);
