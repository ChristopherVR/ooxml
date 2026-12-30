/**
 * Recomputes a run's letter-spacing in place once a web font has loaded.
 *
 * When the deck font is not painted (Aptos is a cloud font), a run gets the letter-spacing that
 * spreads the deck font's measured width over the face the browser does paint
 * (`text-design-tracking.ts`). That spacing depends on the painted face, and the face changes when
 * the webfont fallback finishes loading (the stand-in Calibri gives way to Gantari, issue #249)
 * after the slide was built. Nothing in the five bindings rebuilds a slide when a font loads, so
 * the spacing measured for the old face stayed: wider than the new face needs, and the lines broke
 * early. Such a run carries the {@link TRACKING_PENDING_VAR} custom property with its authored
 * spacing; when fonts finish loading this module measures the face each marked run now paints and
 * rewrites its `letter-spacing` in place. It works on the rendered DOM, like
 * `paragraph-baseline-settle.ts`, so every binding gets it without wiring of its own.
 *
 * @module render/text-tracking-settle
 */
import { onFontSetChange } from '../../fonts/font-set-events';
import { isDeckFontSubstituted } from './text-design-tracking';
import {
	resetMetricTrackingCache,
	resolveMetricTrackingPx,
	type RunFontSpec,
} from './text-metric-tracking';
import { pieceLetterSpacing } from './text-run-spacing';

/** Marks a run whose tracking was measured against a stand-in face; holds the authored px. */
export const TRACKING_PENDING_VAR = '--pptx-tracking-pending';

let armed = false;
let scheduled = false;

/**
 * The marker for a run with this font, or `undefined` when the deck font is painted (or not
 * measured), so its spacing cannot depend on which stand-in is loaded. Arms the settle.
 */
export function trackingPendingStyle(
	font: RunFontSpec,
	authoredPx: number,
): Record<string, string> | undefined {
	if (!isDeckFontSubstituted(font.fontFamily)) {
		return undefined;
	}
	armTrackingSettle();
	return { [TRACKING_PENDING_VAR]: String(authoredPx) };
}

/** The font a marked element paints with, read back from its computed style. */
function paintedFont(element: HTMLElement): RunFontSpec | undefined {
	const style = getComputedStyle(element);
	const fontSizePx = Number.parseFloat(style.fontSize);
	if (!style.fontFamily || !(fontSizePx > 0)) {
		return undefined;
	}
	return {
		fontFamily: style.fontFamily,
		fontSizePx,
		bold: Number.parseInt(style.fontWeight, 10) >= 600,
		italic: style.fontStyle !== 'normal',
		caps: style.textTransform === 'uppercase',
	};
}

/** Give every marked run under `root` the spacing for the face it now paints. */
export function settleTracking(root: ParentNode = document): number {
	// Phase 1: read computed styles and measure before mutating inline styles (avoids O(N) style recalcs).
	const clearOnly: HTMLElement[] = [];
	const updates: Array<{
		element: HTMLElement;
		spacing: string | undefined;
		clearPending: boolean;
	}> = [];
	for (const element of root.querySelectorAll<HTMLElement>(`[style*="${TRACKING_PENDING_VAR}"]`)) {
		const authoredPx = Number.parseFloat(element.style.getPropertyValue(TRACKING_PENDING_VAR));
		const font = paintedFont(element);
		const text = element.textContent ?? '';
		if (!font || !text || !Number.isFinite(authoredPx)) {
			clearOnly.push(element);
			continue;
		}
		const spacing = pieceLetterSpacing(authoredPx, resolveMetricTrackingPx(text, font));
		// Kept while the deck font is still substituted: another face may load later (bold after
		// regular). A run whose deck font is now painted is measured by the rounding model for good.
		const clearPending = !isDeckFontSubstituted(font.fontFamily);
		updates.push({ element, spacing, clearPending });
	}
	// Phase 2: apply all style mutations in a single batch.
	for (let i = 0; i < clearOnly.length; i++) {
		clearOnly[i]!.style.removeProperty(TRACKING_PENDING_VAR);
	}
	for (let i = 0; i < updates.length; i++) {
		const item = updates[i]!;
		if (item.spacing === undefined) {
			item.element.style.removeProperty('letter-spacing');
		} else {
			item.element.style.letterSpacing = item.spacing;
		}
		if (item.clearPending) {
			item.element.style.removeProperty(TRACKING_PENDING_VAR);
		}
	}
	return updates.length;
}

function schedule(): void {
	if (scheduled) {
		return;
	}
	scheduled = true;
	// A microtask, not the next frame: the browser paints with a face as soon as it has loaded, and
	// `loadingdone` only arrives after that paint. Settling from the face's own `loaded` promise
	// runs in the same task the face became usable in, so no frame shows the new face with the old
	// face's spacing (the lines ran long for a frame or two and then jumped back: a flicker).
	queueMicrotask(() => {
		scheduled = false;
		resetMetricTrackingCache();
		settleTracking();
	});
}

const watchedFaces = new WeakSet<FontFace>();

/** Settle as soon as `face` finishes loading. */
function watchFace(face: FontFace): void {
	if (watchedFaces.has(face)) {
		return;
	}
	watchedFaces.add(face);
	face.loaded.then(schedule, () => undefined);
}

/** Start watching for loaded fonts (once per page). Costs nothing before a run is marked. */
export function armTrackingSettle(): void {
	if (armed || typeof document === 'undefined' || !document.fonts) {
		return;
	}
	armed = true;
	const fonts = document.fonts;
	const findLoading = () =>
		fonts.forEach?.((face) => {
			if (face.status === 'loading') watchFace(face);
		});
	findLoading();
	fonts.addEventListener?.('loading', (event) => {
		// WebKit can dispatch a plain Event. Still settle on the face's own promise.
		const faces = (event as FontFaceSetLoadEvent).fontfaces;
		if (!faces?.length) return findLoading();
		for (const face of faces) watchFace(face);
	});
	// A backstop for a face this missed (one that started loading before the watch was armed), and
	// for host fonts, which are loaded before they are added and so never fire `loading`.
	onFontSetChange(fonts, schedule);
}
