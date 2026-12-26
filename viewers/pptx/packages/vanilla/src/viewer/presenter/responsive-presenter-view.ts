import { watchMobileViewport } from 'ooxml-ui/pptx';

import { mountMobilePresenterView } from './mobile-presenter-view';
import type { MobilePresenterViewOptions } from './mobile-presenter-view';
import { mountPresenterView } from './presenter-view';
import type { PresenterViewHandle } from './presenter-view';

/**
 * Presenter view on the layout the screen calls for: the single-column phone
 * console on a mobile viewport, the split-screen console otherwise, by the rule
 * every binding switches chrome on (shared `isMobileViewport` through
 * `watchMobileViewport`). Turning a phone, or resizing a window across the
 * breakpoint, swaps one for the other while the show runs.
 *
 * @module viewer/presenter/responsive-presenter-view
 */
export interface ResponsivePresenterViewOptions extends MobilePresenterViewOptions {
	/**
	 * The console was swapped, so `annotationStage` names a new element: the host
	 * remounts its ink layer and presenter effects there.
	 */
	onSurfaceChange?: () => void;
}

export interface ResponsivePresenterViewHandle extends PresenterViewHandle {
	/** The single-column phone console is up. */
	readonly isMobile: boolean;
}

export function mountResponsivePresenterView(
	options: ResponsivePresenterViewOptions,
): ResponsivePresenterViewHandle {
	// Assigned before this function returns: `watchMobileViewport` reports at once.
	let view: PresenterViewHandle | undefined;
	let isMobile = false;
	const mount = (mobile: boolean): void => {
		isMobile = mobile;
		const swapped = view !== undefined;
		view?.dispose();
		view = mobile ? mountMobilePresenterView(options) : mountPresenterView(options);
		if (swapped) {
			options.onSurfaceChange?.();
		}
	};
	const win = options.doc.defaultView;
	const stop = win ? watchMobileViewport(win, mount) : (mount(false), () => undefined);
	const current = (): PresenterViewHandle => {
		if (!view) {
			throw new Error('presenter view is not mounted');
		}
		return view;
	};
	return {
		get isMobile() {
			return isMobile;
		},
		get annotationStage() {
			return current().annotationStage;
		},
		syncSlide: () => current().syncSlide(),
		syncSnapshot: () => current().syncSnapshot(),
		showAllSlides: () => current().showAllSlides(),
		dispose: () => {
			stop();
			view?.dispose();
		},
	};
}
