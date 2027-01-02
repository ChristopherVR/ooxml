/**
 * The full screen of a show in React. The viewer asks the browser for it on its own container. The
 * building blocks have none and run the show in the page: there it is the full screen of the host.
 */
import { fillsScreen } from 'ooxml-ui/pptx';
import { useCallback, useRef } from 'react';
import type { RefObject } from 'react';

export interface ShowScreen {
	/** Whether the show fills the screen; `did` as for `fillsScreen`. */
	isFilled: (did: boolean) => boolean;
	/** Leave the full screen of the show; a page that fills the screen with the viewer in it stays so. */
	leave: () => void;
}

export function useShowScreen(containerRef: RefObject<HTMLElement | null>): ShowScreen {
	/** Outlives the ref, which React empties before the effects of a show are cleaned up. */
	const lastContainerRef = useRef<HTMLElement | null>(null);
	const isFilled = useCallback(
		(did: boolean) => {
			lastContainerRef.current = containerRef.current ?? lastContainerRef.current;
			if (lastContainerRef.current) {
				return fillsScreen(lastContainerRef.current, did);
			}
			const full = document.fullscreenElement;
			// A video of a slide is not the host's page.
			return Boolean(full) && (did || !full!.matches('video, iframe'));
		},
		[containerRef],
	);
	const leave = useCallback(() => {
		if (!isFilled(true)) {
			return;
		}
		try {
			void document.exitFullscreen().catch(() => undefined);
		} catch {
			/* fullscreen not supported */
		}
	}, [isFilled]);
	return { isFilled, leave };
}
