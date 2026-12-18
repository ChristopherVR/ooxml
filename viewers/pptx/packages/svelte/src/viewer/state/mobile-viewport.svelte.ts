import { watchMobileViewport } from 'ooxml-ui/pptx';

/**
 * useMobileViewport: whether the BROWSER viewport is a phone, by the rule every
 * binding switches chrome on (shared `isMobileViewport` through
 * `watchMobileViewport`: narrower than 768px, or a short touch viewport below
 * the tablet width, which is a phone turned sideways). The presenter overlays
 * read it to swap the split-screen console for the single-column phone one, as
 * React, Vue and Angular do. Call it once at the top of a component's
 * `<script>`; it tracks the window for that component's lifetime.
 */
export interface MobileViewport {
	readonly isMobile: boolean;
}

export function useMobileViewport(): MobileViewport {
	let isMobile = $state(false);

	$effect(() => {
		if (typeof window === 'undefined') {
			return;
		}
		return watchMobileViewport(window, (mobile) => {
			isMobile = mobile;
		});
	});

	return {
		get isMobile() {
			return isMobile;
		},
	};
}
