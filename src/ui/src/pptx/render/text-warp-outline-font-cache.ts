/**
 * Best-effort glyph-outline font source for `text-warp-glyph-outline.ts`.
 *
 * Parses actual font FILES (TrueType/CFF) with `opentype.js` so a WordArt
 * envelope glyph can be warped as its real outline instead of an affine
 * approximation of its bounding box (see that module's doc comment). Outlines
 * are obtainable from two places, matching CLAUDE.md's Rule 2 "pure decision
 * function" shape: this module only ever produces a `Font | undefined`
 * lookup, never touches the DOM, and never decides how a binding renders.
 *
 *  - Embedded fonts (`PptxEmbeddedFont[]`): the deck's own loader holds
 *    the font parts in memory and decodes a variant on first read (see
 *    `embedded-fonts.ts`'s `resolveEmbeddedFontClearBytes`), so parsing is
 *    synchronous and needs no network round-trip. It happens on the first
 *    lookup of that variant.
 *  - Catalogue webfonts (Google Fonts): the family's actual `.woff2` bytes
 *    are fetched separately from the `<link rel=stylesheet>` each binding
 *    already injects for on-screen text (see
 *    `text-warp-outline-webfont-fetch.ts`), since the stylesheet alone
 *    carries no usable glyph geometry.
 *
 * A font this cache cannot resolve (parse failure, unknown family, a webfont
 * fetch still in flight, or a system font with no file the browser exposes at
 * all) simply has no entry: {@link createGlyphOutlineLookup} then traces the
 * glyph the browser renders instead (`text-warp-glyph-trace.ts`), and only
 * without a DOM canvas does the layout fall back to an affine fit.
 *
 * `opentype.js` itself is loaded on demand (`text-warp-opentype-parser.ts`):
 * registered fonts wait in the cache until an envelope glyph asks for their
 * family, which starts the one shared import. Until it lands that glyph is
 * traced as above; the cache then parses the fonts lookups asked for and
 * notifies its {@link GlyphOutlineFontCache.subscribe} listeners so bindings
 * repaint with the file's outlines. Decks without envelope WordArt never load
 * the parser, and never decode an embedded font for it.
 */
import type { Font } from 'opentype.js';
import type { PptxEmbeddedFont } from 'ooxml-core/pptx';

import { resolveEmbeddedFontClearBytes } from './embedded-font-bytes';
import { isEmbeddedTypefaceTrusted } from './embedded-font-trust';
import {
	EmbeddedFontCandidates,
	type ReleaseEmbeddedFonts,
} from './glyph-outline-font-registration';
import { cacheKey, sameBytes, toArrayBuffer } from './text-warp-outline-font-keys';
import {
	isOpenTypeFontParserReady,
	parseOpenTypeFont,
	preloadOpenTypeFontParser,
} from './text-warp-opentype-parser';

export {
	createGlyphOutlineLookup,
	extractGlyphOutlineCommands,
	type GlyphOutlineCacheFontSpec,
} from './text-warp-glyph-outline-lookup';

/**
 * Caches parsed `opentype.js` fonts by `(family, bold, italic)`.
 *
 * A binding constructs one instance per loaded deck, calls
 * {@link registerEmbeddedFonts} as soon as the deck's embedded fonts are
 * known, optionally feeds it webfont bytes as they arrive via
 * {@link registerFontBytes}, passes `.get(...)` into `buildGlyphEnvelope`'s
 * `getOutlineFont` option, and repaints when a {@link subscribe} listener
 * fires.
 *
 * Registering an embedded font only records it: its bytes are decoded, its
 * typeface judged (see `isEmbeddedTypefaceTrusted`) and its file parsed the
 * first time its `(family, bold, italic)` is looked up, which only text that
 * draws glyph outlines does. Webfont bytes parse on arrival once the parser
 * is loaded; before that they are kept with the key's other candidates.
 * Either way, lookups answer exactly as if every registered font had been
 * parsed on arrival. Listeners fire (once per microtask) when a font is
 * parsed for a family a lookup already missed, so a glyph drawn by the
 * fallback gets its outline. Until they are looked up the embedded fonts
 * belong to their deck: the release {@link registerEmbeddedFonts} returns
 * drops the ones never looked up (see `glyph-outline-font-registration.ts`).
 * Every {@link GlyphOutlineFontCache.registerFontBytes} of a file is an owner
 * of it (two viewers on one page may hand over the same host font), and each
 * {@link GlyphOutlineFontCache.unregisterFontBytes} releases one: a file leaves
 * only with its last owner, parsed or still waiting for the parser. When it was
 * the key's font, the key falls back to its newest remaining file, then to the
 * deck's embedded font for that face (the one parsed before the file came, or
 * one of a deck still registered, read again), and otherwise lookups miss again, so a repaint traces the glyph
 * the browser now draws; the listeners are told.
 * {@link GlyphOutlineFontCache.notifyFontsChanged} tells the listeners that the
 * page's faces changed (host fonts added or removed), so glyphs traced from the
 * browser's rendering are drawn again. A drawn glyph thus never keeps the
 * outline of a face the page stopped using.
 */
export class GlyphOutlineFontCache {
	private readonly fonts = new Map<string, Font>();
	// The file each parsed font came from, so `unregisterFontBytes` drops only its own.
	private readonly sources = new Map<string, Uint8Array>();
	// The files `registerFontBytes` took per key, oldest first, each with its owner count.
	private readonly files = new Map<string, Array<{ bytes: Uint8Array; owners: number }>>();
	// A key's parsed embedded font, which comes back when the key's last file leaves.
	private readonly embeddedFonts = new Map<string, Font>();
	// The registered decks' font lists and their owner counts, for that same fallback.
	private readonly decks = new Map<readonly PptxEmbeddedFont[], number>();
	private readonly attempted = new Set<string>();
	/**
	 * Registered embedded candidates per key, in registration order and grouped
	 * by deck, with nothing read from them yet. A key's embedded candidates are
	 * always older than its {@link pendingBytes}: an embedded font is not
	 * recorded for a key that already has bytes, as it would not have been
	 * parsed on arrival.
	 */
	private readonly pendingEmbedded = new EmbeddedFontCandidates();
	/**
	 * Webfont bytes registered before the parser loaded, oldest first. Every
	 * candidate is kept until one parses: a later registration only replaces an
	 * earlier one if it parses, exactly as when each is parsed on arrival.
	 */
	private readonly pendingBytes = new Map<string, Uint8Array[]>();
	/** Keys a lookup missed: parsing one later changes what a repaint draws. */
	private readonly missed = new Set<string>();
	private readonly listeners = new Set<() => void>();
	private revision = 0;
	private notifyQueued = false;
	private loading: Promise<void> | undefined;

	/**
	 * Call `listener` when a newly parsed font makes an outline available that
	 * an earlier lookup could not use. Returns the unsubscribe function. Shaped
	 * for `useSyncExternalStore`.
	 */
	readonly subscribe = (listener: () => void): (() => void) => {
		this.listeners.add(listener);
		return () => {
			this.listeners.delete(listener);
		};
	};

	/** A number that changes each time {@link subscribe} listeners are notified. */
	readonly getSnapshot = (): number => this.revision;

	/**
	 * Load the parser if needed and parse every waiting font, embedded ones
	 * included, so later lookups resolve synchronously. Await it before a
	 * render that must use font-file outlines on its first pass. Rejects if the
	 * parser cannot be loaded; the waiting fonts are kept, so a later call
	 * retries. The load a lookup starts on its own parses only the fonts that
	 * lookups asked for, so other embedded fonts stay undecoded.
	 */
	preload(): Promise<void> {
		if (isOpenTypeFontParserReady()) {
			this.resolveAllPending();
			return Promise.resolve();
		}
		return this.loadParser().then(() => {
			this.resolveAllPending();
		});
	}

	/**
	 * The parsed font for `(family, bold, italic)`, or `undefined` if unavailable.
	 * Missing a font whose candidates wait for the parser starts loading it.
	 */
	get(
		family: string | undefined,
		bold: boolean | undefined,
		italic: boolean | undefined,
	): Font | undefined {
		if (!family) {
			return undefined;
		}
		const key = cacheKey(family, Boolean(bold), Boolean(italic));
		const font = this.fonts.get(key);
		if (font) {
			return font;
		}
		const waiting = this.hasPending(key);
		if (waiting && isOpenTypeFontParserReady()) {
			this.resolvePending(key);
			return this.fonts.get(key);
		}
		this.missed.add(key);
		if (waiting) {
			this.requestParser();
		}
		return undefined;
	}

	/**
	 * True once a parse of this `(family, bold, italic)` was attempted, whether
	 * or not it resolved. With the parser loaded this settles the key's waiting
	 * candidates first, like a lookup; before that they are not attempts yet.
	 */
	hasAttempted(family: string, bold: boolean, italic: boolean): boolean {
		const key = cacheKey(family, bold, italic);
		if (isOpenTypeFontParserReady()) {
			this.resolvePending(key);
		}
		return this.attempted.has(key);
	}

	/**
	 * Record every embedded font for outline lookups, no network involved and
	 * nothing decoded yet. Safe to call repeatedly (e.g. once per render) with
	 * the same list: a list already registered is not recorded again, and
	 * already-resolved or already-failed entries are skipped. Typefaces whose
	 * files do not match them are skipped too (see
	 * `isEmbeddedTypefaceTrusted`), exactly as for `@font-face`. A font for a
	 * key a lookup already missed is parsed now if the parser is loaded, and
	 * otherwise starts loading it.
	 *
	 * Returns the release for this deck: call it when the deck is closed or
	 * replaced to drop its fonts that were never looked up, so the cache stops
	 * holding them. Fonts already parsed stay cached, as before.
	 */
	registerEmbeddedFonts(fonts: readonly PptxEmbeddedFont[]): ReleaseEmbeddedFonts {
		let needed = false;
		const release = this.pendingEmbedded.add(fonts, (font) => {
			if (!font.name) {
				return undefined;
			}
			const key = cacheKey(font.name, Boolean(font.bold), Boolean(font.italic));
			if (this.fonts.has(key) || this.attempted.has(key) || this.pendingBytes.has(key)) {
				return undefined;
			}
			needed ||= this.missed.has(key);
			return key;
		});
		if (needed) {
			this.resolveMissedOrLoad();
		}
		this.decks.set(fonts, (this.decks.get(fonts) ?? 0) + 1);
		let released = false;
		return () => {
			if (released) {
				return;
			}
			released = true;
			release();
			const owners = (this.decks.get(fonts) ?? 1) - 1;
			if (owners > 0) {
				this.decks.set(fonts, owners);
			} else {
				this.decks.delete(fonts);
			}
		};
	}

	/**
	 * Register raw bytes fetched separately for `(family, bold, italic)` (see
	 * `text-warp-outline-webfont-fetch.ts`). Returns whether parsing
	 * succeeded; a caller that owns re-rendering can use this to know whether
	 * a re-render is worth triggering. Before the parser is loaded the bytes
	 * are kept and `false` is returned; {@link subscribe} listeners are told
	 * if they later fill in an outline that a lookup already asked for. Either
	 * way, bytes that do not parse leave the font already registered for this
	 * key (or still waiting for the parser) in place.
	 */
	registerFontBytes(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean {
		const key = cacheKey(family, bold, italic);
		if (bytes.length < 4) {
			this.attempted.add(key);
			return false;
		}
		const files = this.files.get(key) ?? [];
		const index = files.findIndex((file) => sameBytes(file.bytes, bytes));
		// The same file again is one more owner, and the newest file for the key.
		const [file = { bytes, owners: 0 }] = index >= 0 ? files.splice(index, 1) : [];
		file.owners += 1;
		files.push(file);
		this.files.set(key, files);
		if (this.fonts.has(key) && sameBytes(this.sources.get(key), bytes)) {
			return true;
		}
		if (!isOpenTypeFontParserReady()) {
			this.addPendingBytes(key, bytes);
			if (this.missed.has(key)) {
				this.requestParser();
			}
			return false;
		}
		// These bytes are the newest candidate for the key: if they parse they win
		// over anything still waiting (another cache may have loaded the parser
		// while this one held candidates), which is then dropped undecoded. If
		// not, the waiting candidates settle as if each had been parsed on arrival.
		if (this.parseInto(key, bytes)) {
			this.dropPending(key);
			return true;
		}
		this.resolvePending(key);
		return false;
	}

	/** Forget a file {@link registerFontBytes} took; true when it was the key's font (see the class note). */
	unregisterFontBytes(family: string, bold: boolean, italic: boolean, bytes: Uint8Array): boolean {
		const key = cacheKey(family, bold, italic);
		const files = this.files.get(key) ?? [];
		const file = files.find((candidate) => sameBytes(candidate.bytes, bytes));
		if (!file || --file.owners > 0) {
			return false;
		}
		files.splice(files.indexOf(file), 1);
		if (!files.length) {
			this.files.delete(key);
		}
		const waiting = this.pendingBytes.get(key);
		const index = waiting?.findIndex((candidate) => sameBytes(candidate, bytes)) ?? -1;
		if (index >= 0 && waiting!.splice(index, 1) && !waiting!.length) {
			this.pendingBytes.delete(key);
		}
		if (!this.fonts.has(key) || !sameBytes(this.sources.get(key), bytes)) {
			return false;
		}
		this.fonts.delete(key);
		this.sources.delete(key);
		this.attempted.delete(key);
		for (let i = files.length - 1; i >= 0 && !this.fonts.has(key); i -= 1) {
			this.parseInto(key, files[i]!.bytes);
		}
		const embedded = this.fonts.has(key)
			? undefined
			: (this.embeddedFonts.get(key) ?? this.deckFont(key));
		if (embedded) {
			this.fonts.set(key, embedded);
			this.attempted.add(key);
		}
		if (!this.fonts.has(key)) {
			this.missed.add(key);
		}
		this.notify();
		return true;
	}

	/** Repaint: the page's faces changed, so traced glyphs differ (see the class note). */
	notifyFontsChanged(): void {
		this.notify();
	}

	// The first trusted font a registered deck embeds for `key`, decoded and parsed now.
	private deckFont(key: string): Font | undefined {
		for (const list of this.decks.keys()) {
			for (const font of list) {
				if (!font.name || cacheKey(font.name, Boolean(font.bold), Boolean(font.italic)) !== key) {
					continue;
				}
				const clear = isEmbeddedTypefaceTrusted(list, font.name)
					? resolveEmbeddedFontClearBytes(font)
					: undefined;
				try {
					if (clear && clear.length >= 4) {
						return parseOpenTypeFont(toArrayBuffer(clear));
					}
				} catch {
					// Unparseable: the next deck may hold a usable file.
				}
			}
		}
		return undefined;
	}

	/** Parse `bytes` for `key`; on failure the font already set for `key` stays. */
	private parseInto(key: string, bytes: Uint8Array): boolean {
		this.attempted.add(key);
		try {
			this.fonts.set(key, parseOpenTypeFont(toArrayBuffer(bytes)));
		} catch {
			return false;
		}
		this.sources.set(key, bytes);
		if (this.missed.delete(key)) {
			this.notify();
		}
		return true;
	}

	private addPendingBytes(key: string, bytes: Uint8Array): void {
		const waiting = this.pendingBytes.get(key) ?? [];
		// The same file registered again (e.g. on every deck load) parses the same
		// way, so only its latest position counts.
		const index = waiting.findIndex((candidate) => sameBytes(candidate, bytes));
		if (index >= 0) {
			waiting.splice(index, 1);
		}
		waiting.push(bytes);
		this.pendingBytes.set(key, waiting);
	}

	private hasPending(key: string): boolean {
		return this.pendingBytes.has(key) || this.pendingEmbedded.has(key);
	}

	private dropPending(key: string): void {
		this.pendingBytes.delete(key);
		this.pendingEmbedded.take(key);
	}

	/**
	 * Resolve the candidates waiting for `key` as if each had been parsed on
	 * arrival (the parser must be loaded): the newest bytes that parse win, and
	 * only when none do is the key's first trusted embedded font, the one an
	 * eager registration would have parsed, decoded and parsed. Untrusted
	 * embedded candidates are passed over without marking the key attempted.
	 */
	private resolvePending(key: string): void {
		const bytes = this.pendingBytes.get(key);
		this.pendingBytes.delete(key);
		if (bytes) {
			for (let i = bytes.length - 1; i >= 0; i -= 1) {
				if (this.parseInto(key, bytes[i]!)) {
					return;
				}
			}
		}
		for (const { font, list } of this.pendingEmbedded.take(key) ?? []) {
			if (!isEmbeddedTypefaceTrusted(list, font.name)) {
				continue;
			}
			this.attempted.add(key);
			const clear = resolveEmbeddedFontClearBytes(font);
			if (clear && clear.length >= 4) {
				// Unparseable fonts (corrupt, or an outline format opentype.js does
				// not support) stay unset so the traced fallback applies.
				if (this.parseInto(key, clear)) {
					this.embeddedFonts.set(key, this.fonts.get(key)!);
					this.sources.delete(key);
				}
			}
			return;
		}
	}

	private resolveAllPending(): void {
		for (const key of new Set([...this.pendingBytes.keys(), ...this.pendingEmbedded.keys()])) {
			this.resolvePending(key);
		}
	}

	/** Parse the waiting candidates of the keys lookups missed, the only ones a repaint needs. */
	private resolveMissed(): void {
		for (const key of [...this.missed]) {
			if (this.hasPending(key)) {
				this.resolvePending(key);
			}
		}
	}

	private resolveMissedOrLoad(): void {
		if (isOpenTypeFontParserReady()) {
			this.resolveMissed();
		} else {
			this.requestParser();
		}
	}

	private loadParser(): Promise<void> {
		this.loading ??= preloadOpenTypeFontParser().then(
			() => {
				this.loading = undefined;
				this.resolveMissed();
			},
			(error: unknown) => {
				this.loading = undefined;
				throw error;
			},
		);
		return this.loading;
	}

	/** Coalesce notifications, and never call listeners from inside a caller's own update. */
	private notify(): void {
		if (this.notifyQueued) {
			return;
		}
		this.notifyQueued = true;
		queueMicrotask(() => {
			this.notifyQueued = false;
			this.revision += 1;
			for (const listener of [...this.listeners]) {
				listener();
			}
		});
	}

	private requestParser(): void {
		// A failed import keeps the traced fallback; the next demand retries it.
		this.loadParser().catch(() => undefined);
	}
}
