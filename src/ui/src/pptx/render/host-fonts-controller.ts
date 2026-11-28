/**
 * The `fonts` option of every PowerPoint binding, over the shared `createHostFonts`
 * (`fonts/host-fonts.ts`, which Word, Excel and Visio use too).
 *
 * A binding creates one {@link createPptxHostFonts} per viewer, calls {@link PptxHostFonts.update}
 * with the option whenever it may have changed (an equal list is ignored, so a framework that
 * passes a new array each render costs nothing), passes the object to `prepareDeckWebfonts`
 * (`hostFonts`) so a loaded deck is shown only once the faces are registered, passes it to
 * `runPdfExport` (`hostFonts`) so the PDF embeds the host's files, and calls
 * {@link PptxHostFonts.dispose} on teardown, which removes the faces it added.
 *
 * When an update changes the registered faces, the settle is deterministic and needs no
 * `loadingdone`: the helper announces the change on the `FontFaceSet`
 * (`FONT_SET_CHANGE_EVENT`), on which every font-keyed measurement cache is dropped
 * (`font-measure-reset.ts`) and the marked runs and paragraphs settle again; then this object
 * drops the caches once more, brings the binding's WordArt outline cache in line with the host
 * files (a removed file's outlines leave it, a new one replaces what it held for that face, and
 * glyphs traced from the browser's rendering repaint) and calls `onChange` with the families,
 * which the binding offers in its font picker.
 *
 * @module render/host-fonts-controller
 */
import type { PdfFontFile } from 'ooxml-core/pdf/write';

import { hostFontFaceRules } from '../../fonts/host-font-css';
import {
	createHostFonts,
	hostFontsSettled,
	isFontFace,
	sameHostFonts,
	type HostFont,
	type HostFontsOption,
	type HostFontsResult,
} from '../../fonts/host-fonts';
import { resetFontMeasurementCaches, watchFontMeasurementCaches } from './font-measure-reset';
import { registerHostFontFaceCss } from './host-font-face-css';

/** How long a loaded deck waits for host fonts before it is shown with stand-in faces. */
export { HOST_FONTS_WAIT_MS } from '../../fonts/host-fonts';

/** What {@link createPptxHostFonts} needs from a binding's `GlyphOutlineFontCache`. */
export interface HostFontOutlineCache {
	registerFontBytes(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean;
	/** Release one registration of a file (`GlyphOutlineFontCache.unregisterFontBytes`). */
	unregisterFontBytes?(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean;
	/** Repaint glyphs traced from the browser's rendering (`notifyFontsChanged`). */
	notifyFontsChanged?(): void;
}

export interface PptxHostFontsOptions {
	/** The set the faces join (default: `document.fonts`). */
	target?: FontFaceSet | (() => FontFaceSet | null | undefined);
	/** The binding's WordArt outline cache, so warped text traces the host's own glyphs. */
	outlineCache?: HostFontOutlineCache | null;
	/** Called after a change settled and the caches were dropped, with the loaded families. */
	onChange?: (families: readonly string[]) => void;
}

/** One viewer's host fonts (see the module comment). */
export interface PptxHostFonts {
	/** Apply the option. Never rejects; an equal list keeps the current registration. */
	update(fonts: HostFontsOption): Promise<HostFontsResult>;
	/** The latest update, settled (with the caches dropped when it changed anything). */
	readonly ready: Promise<HostFontsResult>;
	/** Families registered and loaded. */
	readonly families: readonly string[];
	/** The host files a PDF can embed (byte entries and local `data:`/`blob:` URL entries). */
	pdfFonts(): Promise<PdfFontFile[]>;
	/** The loaded entries as `@font-face` rules (URL entries and byte entries; not `FontFace`s). */
	fontFaceRules(): string[];
	/** Remove every face this object added and stop following the option. Idempotent. */
	dispose(): void;
}

/** The font families a picker offers: the host's first, then the session's own, once each. */
export function mergeHostFontFamilies(
	host: readonly string[] | null | undefined,
	custom: readonly string[] | null | undefined,
): string[] {
	const seen = new Set<string>();
	const out: string[] = [];
	for (const family of [...(host ?? []), ...(custom ?? [])]) {
		const key = family.trim().toLowerCase();
		if (!key || seen.has(key)) continue;
		seen.add(key);
		out.push(family);
	}
	return out;
}

/**
 * Wait (at most `timeoutMs`) for `hostFonts` to settle: the shared `hostFontsSettled`. A face
 * still loading after that swaps in when it arrives, through the same change path as an update.
 */
export const waitForHostFonts = hostFontsSettled;

/** One viewer's host fonts (see the module comment). */
export function createPptxHostFonts(options: PptxHostFontsOptions = {}): PptxHostFonts {
	const target = options.target;
	const fontSet = (): FontFaceSet | null | undefined =>
		typeof target === 'function' ? target() : target;
	const fonts = createHostFonts(target);
	watchFontMeasurementCaches(fontSet());
	let current: readonly HostFont[] | undefined;
	let disposed = false;
	let ready: Promise<HostFontsResult> = fonts.ready;
	/** The files the outline cache holds from this object, and the sync that changes them. */
	let outlineFiles: PdfFontFile[] = [];
	let outlineSync: Promise<void> = Promise.resolve();

	/** Take this object's files out of the cache (a file kept by the change is parsed again). */
	const dropOutlines = (cache: HostFontOutlineCache) => {
		for (const file of outlineFiles) {
			cache.unregisterFontBytes?.(file.family, Boolean(file.bold), Boolean(file.italic), file.data);
		}
		outlineFiles = [];
		cache.notifyFontsChanged?.();
	};
	const syncOutlines = async () => {
		const cache = options.outlineCache;
		if (!cache) return;
		const next = await fonts.pdfFonts();
		if (disposed) return;
		dropOutlines(cache);
		for (const file of (outlineFiles = next)) {
			cache.registerFontBytes(file.family, Boolean(file.bold), Boolean(file.italic), file.data);
		}
	};

	const controller: PptxHostFonts = {
		get ready() {
			return ready;
		},
		get families() {
			return fonts.families;
		},
		update(next) {
			if (disposed || (current !== undefined && sameHostFonts(current, next))) return ready;
			current = next ? [...next] : [];
			ready = fonts.set(next).then((result) => {
				if (!result.changed || disposed) return result;
				resetFontMeasurementCaches();
				outlineSync = outlineSync.then(syncOutlines).catch(() => undefined);
				options.onChange?.(result.families);
				return result;
			});
			return ready;
		},
		pdfFonts: () => fonts.pdfFonts(),
		fontFaceRules() {
			const loaded = new Set(fonts.families);
			return hostFontFaceRules(
				(current ?? []).filter((font) => !isFontFace(font) && loaded.has(font.family.trim())),
			);
		},
		dispose() {
			if (disposed) return;
			disposed = true;
			unregister();
			if (options.outlineCache) dropOutlines(options.outlineCache);
			fonts.dispose();
			current = [];
		},
	};
	const unregister = registerHostFontFaceCss(() => controller.fontFaceRules());
	return controller;
}
