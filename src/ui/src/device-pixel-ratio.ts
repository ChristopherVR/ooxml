/** The device pixels of a CSS pixel, on the root element once `watchDevicePixelRatio` has run. */
export const DEVICE_PIXEL_RATIO_VAR = '--pptx-dpr';

interface DevicePixelRatioWindow {
	devicePixelRatio?: number;
	document?: { documentElement?: { style?: { setProperty(name: string, value: string): void } } };
	matchMedia?: (query: string) => {
		addEventListener?: (type: 'change', listener: () => void, options?: { once?: boolean }) => void;
	};
}

const watchedWindows = new WeakSet<DevicePixelRatioWindow>();

/**
 * Mirror `devicePixelRatio` onto the root element as {@link DEVICE_PIXEL_RATIO_VAR}
 * and keep it current. Idempotent per window; a no-op outside a browser.
 */
export function watchDevicePixelRatio(
	win: DevicePixelRatioWindow | undefined = typeof window === 'undefined'
		? undefined
		: (window as unknown as DevicePixelRatioWindow),
): void {
	if (!win || watchedWindows.has(win)) {
		return;
	}
	const style = win.document?.documentElement?.style;
	if (!style) {
		return;
	}
	watchedWindows.add(win);
	const publish = (): void => {
		const ratio = win.devicePixelRatio;
		const safe = typeof ratio === 'number' && Number.isFinite(ratio) && ratio > 0 ? ratio : 1;
		style.setProperty(DEVICE_PIXEL_RATIO_VAR, String(safe));
		// A `resolution` query only matches the CURRENT ratio, so re-arm it for
		// the new one each time it stops matching.
		win.matchMedia?.(`(resolution: ${safe}dppx)`).addEventListener?.('change', publish, {
			once: true,
		});
	};
	publish();
}
