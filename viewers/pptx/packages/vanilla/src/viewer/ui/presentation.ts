import { fillsScreen } from 'ooxml-ui/pptx';

export interface PresentationController {
	/** Enter presentation mode (real Fullscreen API on the target element). */
	enter(): Promise<void>;
	/** Exit presentation mode. */
	exit(): Promise<void>;
	/** True while the show runs, over the whole screen or in the page. */
	isActive(): boolean;
	/** Remove listeners. */
	dispose(): void;
}

/**
 * Presentation mode over the real Fullscreen API. `onChange` fires for every
 * transition, including user-initiated exits (Esc, browser chrome), driven by
 * the `fullscreenchange` event rather than the promise result.
 *
 * In environments without the Fullscreen API (older browsers, tests) it
 * degrades to a plain state toggle so the viewer still hides its chrome. So it does where the
 * browser refuses; such a show does not end when something else leaves full screen.
 */
export function createPresentationController(
	target: HTMLElement,
	onChange: (presenting: boolean) => void,
): PresentationController {
	const doc = target.ownerDocument;
	const supported = typeof target.requestFullscreen === 'function';
	let fallbackActive = false;
	/** As the last `fullscreenchange` left it. */
	let didFill = false;

	const isActive = () => fallbackActive || fillsScreen(target, didFill);

	const handleChange = () => {
		const fills = fillsScreen(target, didFill);
		if (fills === didFill) {
			return;
		}
		didFill = fills;
		fallbackActive = false;
		onChange(fills);
	};
	if (supported) {
		doc.addEventListener('fullscreenchange', handleChange);
	}

	return {
		async enter() {
			if (isActive()) {
				return;
			}
			if (supported) {
				try {
					await target.requestFullscreen();
					target.focus();
					return;
				} catch {
					// Fall through to the non-fullscreen fallback below.
				}
			}
			fallbackActive = true;
			onChange(true);
			target.focus();
		},
		async exit() {
			if (fallbackActive) {
				fallbackActive = false;
				onChange(false);
				return;
			}
			if (fillsScreen(target, true)) {
				await doc.exitFullscreen();
			}
		},
		isActive,
		dispose() {
			if (supported) {
				doc.removeEventListener('fullscreenchange', handleChange);
			}
		},
	};
}
