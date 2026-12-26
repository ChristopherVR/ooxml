import { createSmartArtLayoutSwitch } from 'ooxml-ui/pptx';
import type { SmartArtLayoutSwitch, SmartArtLayoutSwitchHost } from 'ooxml-ui/pptx';
import { onScopeDispose, watch } from 'vue';

/**
 * The viewer's one SmartArt layout switch (shared `createSmartArtLayoutSwitch`), for the inspector
 * and the ribbon: told whenever the slide or its diagrams change, and cancelled with the viewer.
 */
export function useSmartArtLayoutSwitch(host: SmartArtLayoutSwitchHost): SmartArtLayoutSwitch {
	const layoutSwitch = createSmartArtLayoutSwitch(host);
	watch(
		() => host.slide(),
		() => layoutSwitch.refresh(),
	);
	onScopeDispose(() => layoutSwitch.cancel());
	return layoutSwitch;
}
