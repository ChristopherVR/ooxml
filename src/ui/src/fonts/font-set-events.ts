/**
 * The dependency-free part of the host font code (`host-fonts.ts`): loading one face, the signal
 * that the faces of a `FontFaceSet` changed, and the bounded wait for host fonts. The reader's
 * Custom fonts pane (`custom-fonts.ts`) and the code that only listens or waits use this, so they
 * do not carry the host option's code (Excel loads that on first use).
 *
 * @module fonts/font-set-events
 */

/**
 * Create and load a face, the step the Custom fonts pane and host fonts share. Rejects with what
 * `FontFace` rejects with when the source is not a font; resolves `null` when the environment
 * has no `FontFace`.
 */
export async function loadFontFace(
	family: string,
	source: string | BufferSource,
	descriptors: FontFaceDescriptors,
): Promise<FontFace | null> {
	if (typeof FontFace === 'undefined') return null;
	const face = new FontFace(family, source, descriptors);
	await face.load();
	return face;
}

/**
 * The event a `FontFaceSet` receives when host fonts were added to or removed from it. A face
 * built from bytes and loaded before it is added never makes the set fire `loadingdone`, and a
 * removed face fires nothing, so code that measures text again on `loadingdone` listens with
 * {@link onFontSetChange}, which hears both.
 */
export const FONT_SET_CHANGE_EVENT = 'ooxml-fontschange';

/**
 * Call `listener` when `set` finishes loading faces (`loadingdone`) or host fonts change in it
 * ({@link FONT_SET_CHANGE_EVENT}). Returns the unsubscribe function. Tolerates a missing set.
 */
export function onFontSetChange(
	set: FontFaceSet | null | undefined,
	listener: () => void,
): () => void {
	set?.addEventListener?.('loadingdone', listener);
	set?.addEventListener?.(FONT_SET_CHANGE_EVENT, listener);
	return () => {
		set?.removeEventListener?.('loadingdone', listener);
		set?.removeEventListener?.(FONT_SET_CHANGE_EVENT, listener);
	};
}

/** Tell everything measuring with `set` (every editor of the page) that its faces changed. */
export function announceFontSetChange(set: FontFaceSet | null | undefined): void {
	if (typeof Event === 'undefined') return;
	set?.dispatchEvent?.(new Event(FONT_SET_CHANGE_EVENT));
}

/**
 * How long a product waits for the host fonts before it shows a loaded file anyway. Byte entries
 * settle at once; this bounds a URL entry on a slow server, whose face then arrives with a relayout.
 */
export const HOST_FONTS_WAIT_MS = 3000;

/**
 * `fonts.ready`, or `timeoutMs` at most (see {@link HOST_FONTS_WAIT_MS}); at once without
 * `fonts`. Never rejects. A face still loading after that arrives through the change path.
 */
export function hostFontsSettled(
	fonts: { readonly ready: Promise<unknown> } | null | undefined,
	timeoutMs = HOST_FONTS_WAIT_MS,
): Promise<void> {
	if (!fonts) return Promise.resolve();
	let timer: ReturnType<typeof setTimeout> | undefined;
	const timeout = new Promise<void>((resolve) => (timer = setTimeout(resolve, timeoutMs)));
	const ready = fonts.ready.then(
		() => undefined,
		() => undefined,
	);
	return Promise.race([ready, timeout]).finally(() => clearTimeout(timer));
}
