import { getContext, setContext } from 'svelte';

/**
 * The deck's Slide Show > Show Media Controls (`p14:showMediaCtrls`): whether a
 * running show offers the hover control bar on its video and audio.
 * `createViewerState` provides it; outside a viewer it is on, PowerPoint's default.
 * A getter, so reading it inside a `$derived` keeps the surface live.
 */
export const ShowMediaControlsKey = Symbol('pptx-svelte-show-media-controls');

/** Provide the getter to the component subtree. */
export function provideShowMediaControls(getShown: () => boolean): void {
	setContext(ShowMediaControlsKey, getShown);
}

/** The getter for this subtree. Call at component init. */
export function getShowMediaControlsGetter(): () => boolean {
	return getContext<(() => boolean) | undefined>(ShowMediaControlsKey) ?? (() => true);
}
