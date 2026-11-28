/**
 * File > Print prints a clone of the page in a hidden frame, a separate document whose
 * `FontFaceSet` does not see the faces the viewer registered. The host's `fonts` are added to the
 * frame's set before it prints and removed after, so the printout uses the faces the screen does.
 *
 * @module visio/viewer-print-fonts
 */
import { createHostFonts, isFontFace, type HostFontsOption } from '../fonts/host-fonts';
import { HOST_FONTS_WAIT_MS } from './viewer-host-fonts';

export interface PrintFonts {
	/** Settles once every face has loaded or failed; never rejects. */
	ready: Promise<void>;
	dispose(): void;
}

/**
 * Register `fonts` in the print frame's document; `undefined` when there is nothing to register.
 * `ready` settles once they have loaded, or after {@link HOST_FONTS_WAIT_MS} at most.
 * When the frame's set refuses an entry (a browser may not accept a `FontFace` made in another
 * document), the byte and URL entries are registered without the `FontFace` ones; when it refuses
 * those too, the page prints without host faces.
 */
export function registerPrintFonts(
	frame: Document,
	fonts: HostFontsOption,
): PrintFonts | undefined {
	if (!fonts?.length || !frame.fonts) return undefined;
	const registered = createHostFonts(frame.fonts);
	const attempt = (entries: HostFontsOption): Promise<void> | undefined => {
		try {
			return registered.set(entries).then(
				() => undefined,
				() => undefined,
			);
		} catch {
			return undefined;
		}
	};
	const loaded =
		attempt(fonts) ?? attempt(fonts.filter((font) => !isFontFace(font))) ?? Promise.resolve();
	// A slow URL source delays the print dialog no longer than it delays the drawing.
	let timer: ReturnType<typeof setTimeout> | undefined;
	const timeout = new Promise<void>((resolve) => (timer = setTimeout(resolve, HOST_FONTS_WAIT_MS)));
	const ready = Promise.race([loaded, timeout]).finally(() => clearTimeout(timer));
	return { ready, dispose: () => registered.dispose() };
}
