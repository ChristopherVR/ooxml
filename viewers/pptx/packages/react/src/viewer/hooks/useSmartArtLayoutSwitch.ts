import { createSmartArtLayoutSwitch } from 'ooxml-ui/pptx';
import type { SmartArtLayoutSwitch, SmartArtLayoutSwitchHost } from 'ooxml-ui/pptx';
import { useEffect, useRef, useState } from 'react';

/**
 * The viewer's one SmartArt layout switch (shared `createSmartArtLayoutSwitch`), for the inspector
 * and the ribbon. `host` is read afresh on every use, so a pick that waited for the layout library
 * lands on the slides as they are then.
 */
export function useSmartArtLayoutSwitch(host: SmartArtLayoutSwitchHost): SmartArtLayoutSwitch {
	const latest = useRef(host);
	latest.current = host;
	const [layoutSwitch] = useState(() =>
		createSmartArtLayoutSwitch({
			root: () => latest.current.root(),
			translate: (key) => latest.current.translate(key),
			slide: () => latest.current.slide(),
			themeColorMap: () => latest.current.themeColorMap(),
			endPreview: () => latest.current.endPreview?.(),
			commit: (elementId, patch) => latest.current.commit(elementId, patch),
			history: { holdPending: (cancel) => latest.current.history.holdPending(cancel) },
		}),
	);
	// After every render: any of them can have changed the slide or the diagram.
	useEffect(() => layoutSwitch.refresh());
	useEffect(() => () => layoutSwitch.cancel(), [layoutSwitch]);
	return layoutSwitch;
}
