/**
 * EyeDropper colour sampler (framework-agnostic).
 *
 * Prefers the native browser EyeDropper API (Chrome 95+ / Edge 95+). For
 * browsers without it (Firefox, Safari) a DOM-sampling fallback reads the
 * colour under the pointer (`ribbon/pointer-eyedropper.ts`, which the ribbon
 * galleries use too), so the eyedropper still works everywhere. Shared by every
 * binding; each re-exports these symbols through a thin shim.
 */

export {
	pickColorByClickFallback,
	sampleColorFromSlide,
	type EyedropperResult,
} from '../../ribbon/pointer-eyedropper';

/**
 * Returns true when the native EyeDropper API is available in this browser.
 * Guards against SSR / headless environments without `window`.
 */
export function eyedropperAvailable(): boolean {
	return typeof window !== 'undefined' && 'EyeDropper' in window;
}

/**
 * Open the native EyeDropper and return the picked sRGB hex colour string
 * (e.g. `"#a3b4c5"`), or `null` when the user cancels or the API is absent.
 */
export async function openNativeEyeDropper(): Promise<string | null> {
	if (!eyedropperAvailable()) {
		return null;
	}
	try {
		type EyeDropperCtor = new () => { open: () => Promise<{ sRGBHex: string }> };
		const EyeDropperClass = (window as unknown as Record<string, unknown>)[
			'EyeDropper'
		] as EyeDropperCtor;
		const dropper = new EyeDropperClass();
		const result = await dropper.open();
		return result.sRGBHex;
	} catch {
		// User cancelled (AbortError) or unexpected error: treat as no-op
		return null;
	}
}
