import type {
	CanvasSize,
	CollabLoadOrigin,
	DeckWebfontProgress,
	GoogleFontsOption,
	IncompleteDeckCopy,
	LiveDeckUpdate,
	SlidePackageClipboardPaste,
	LoadLimitTranslate,
	ProgressiveAssets,
	ProgressiveDeckController,
	ProgressiveOpening,
	PartialLoadState,
	ProgressiveRewrite,
	SlideSizeEmu,
} from 'ooxml-ui/pptx';
import {
	applyTableStyleMapChange,
	DEFAULT_CANVAS_HEIGHT,
	DEFAULT_CANVAS_WIDTH,
	buildSaveSlides,
	createEmbeddedOutlineFontsSlot,
	createPresentationLoadResources,
	isRecoveredPresentation,
	createProgressiveSlidePreview,
	pptxLoadErrorMessage,
	prefetchDeckWebfonts,
	prepareDeckWebfonts,
	resolveGoogleFontsCss2Base,
	resolveMediaUrls,
	presentationMacrosIdle,
} from 'ooxml-ui/pptx';
import type {
	ParsedTableStyleMap,
	PptxAppProperties,
	PptxData,
	PptxCommentAuthor,
	PptxCoreProperties,
	PptxCustomProperty,
	PptxEmbeddedFont,
	PptxCompatibilityWarning,
	PptxHandoutMaster,
	PptxHeaderFooter,
	PptxHandlerLoadOptions,
	PptxModernCommentAuthor,
	PptxModifyVerifier,
	PptxNotesMaster,
	PptxPresentationProperties,
	PptxCustomShow,
	PptxSection,
	PptxSlide,
	PptxSlideMaster,
	PptxTagCollection,
	PptxThemeColorScheme,
	PptxTheme,
	PptxThemeOption,
	PptxViewProperties,
	SignatureSummary,
} from 'pptx-viewer-core';
import { EncryptedFileError, PptxHandler } from 'pptx-viewer-core';
import { flushSync } from 'svelte';

import { glyphOutlineFontCache } from './glyph-outline-cache.svelte';
import { SVELTE_GOOGLE_FONTS_LINK_ID } from './google-webfonts';
import {
	resolveLazyImages,
	resolveLazyTableCellImages,
	resolveLazyTableStyleImages,
	resolveLazyTextFillBlips,
	revokeBlobUrls,
} from './loader-helpers';

/** What the viewer around the loader lends it so a long deck can open early. */
export interface EarlyOpenHost {
	/** Asked once per load; a collaboration room must never see part of a deck. */
	allowed(): boolean;
	/** A gesture or a gallery preview is running: nothing is installed under it. */
	isBusy(): boolean;
	/** The user changed the deck, or is typing in it: when its load fails it stays open. */
	isEdited(): boolean;
	sessionRecovery?(): boolean;
	recovered?(): void;
	/** The edited deck, for a copy of the slides that loaded once the load has failed. */
	copy(): IncompleteDeckCopy;
	/** The load failed with this message, but the edited slides stay open. */
	incomplete(message: string): void;
	/** The viewer's `onpartialload`. */
	partialLoad?(state: PartialLoadState): void;
	/** The open deck will never be whole: empty the editor. */
	abandoned(): void;
	/** Bring the edited deck and its undo states up to date; `whole` once the load finished. */
	absorb(rewrite: ProgressiveRewrite, assets: ProgressiveAssets, whole: boolean): void;
}

/**
 * Reactive load pipeline for the Svelte viewer: the runes port of the Vue
 * `useLoadContent` composable's viewer subset.
 *
 * All heavy lifting (ZIP, XML parse, theme/master/layout resolution, chart
 * enrichment via `PptxSlideLoaderService.enrichChartData`) happens inside
 * `PptxHandler.load` in `pptx-viewer-core`; this class only wires the async
 * load into Svelte reactivity and manages Blob-URL / handler lifecycle.
 */
export class PresentationLoader {
	/** The bytes of the last load that started. */
	source: Uint8Array | ArrayBuffer | null = null;
	/** Told that a load starts, whoever asked for it. */
	onLoadStarted?: () => void;
	/** Told when the whole presentation has loaded without an error. */
	onLoaded?: () => void;
	/** Parsed slides with lazily-loaded image URLs patched in. */
	slides = $state.raw<PptxSlide[]>([]);
	/** Parsed slide-master hierarchy for the dedicated master workspace. */
	slideMasters = $state.raw<PptxSlideMaster[]>([]);
	notesMaster = $state.raw<PptxNotesMaster | undefined>(undefined);
	handoutMaster = $state.raw<PptxHandoutMaster | undefined>(undefined);
	sections = $state.raw<PptxSection[]>([]);
	headerFooter = $state.raw<PptxHeaderFooter>({});
	firstSlideNumber = $state<number | undefined>(undefined);
	presentationProperties = $state.raw<PptxPresentationProperties>({});
	/**
	 * View properties (`ppt/viewProps.xml`, `p:viewPr`): grid spacing, snap /
	 * guide toggles, last view, splitter state, etc. `gridSpacing` lives here,
	 * NOT on `presentationProperties` -- `p:gridSpacing` is a child of
	 * `p:viewPr`, and a real PowerPoint file never populates it under
	 * `p:presentationPr`.
	 */
	viewProperties = $state.raw<PptxViewProperties | undefined>(undefined);
	/** Write-protection verifier from `p:modifyVerifier` (`presentation.xml`). */
	modifyVerifier = $state.raw<PptxModifyVerifier | undefined>(undefined);
	/**
	 * Every compatibility warning the load (and any save/patch so far this
	 * session) has raised, from `handler.getCompatibilityWarnings()`: unmodelled
	 * markup round-tripped only via `rawXml`, an external image reference that
	 * cannot be embedded, and so on. Feeds the compat-toast stack (wave 4 #3).
	 */
	compatibilityWarnings = $state.raw<PptxCompatibilityWarning[]>([]);
	customShows = $state.raw<PptxCustomShow[]>([]);
	/** Modern comment authors (`ppt/authors.xml`, Office 2021 `p188:author`), for the @-mention typeahead (wave-4 B5). */
	modernCommentAuthors = $state.raw<PptxModernCommentAuthor[]>([]);
	/** Legacy comment authors (`ppt/commentAuthors.xml`), round-tripped and offered to the typeahead alongside the modern list. */
	commentAuthors = $state.raw<PptxCommentAuthor[]>([]);
	coreProperties = $state.raw<PptxCoreProperties | undefined>(undefined);
	appProperties = $state.raw<PptxAppProperties | undefined>(undefined);
	customProperties = $state.raw<PptxCustomProperty[]>([]);
	/** Parsed `ppt/tags/*.xml` collections, editable in the inspector's Tags section. */
	tagCollections = $state.raw<PptxTagCollection[]>([]);
	embeddedFonts = $state.raw<PptxEmbeddedFont[]>([]);
	/**
	 * The deck's verified signature state (`PptxData.signatures`), present when the package
	 * carries signature parts. Every signature surface derives from it through
	 * `signatureStatusView`; a deck reads as signed only when its signatures verify.
	 */
	signatures = $state.raw<SignatureSummary | undefined>(undefined);
	isPasswordProtected = $state(false);
	/** Whether the loaded package contains a VBA project. */
	hasMacros = $state(false);
	notesCanvasSize = $state.raw<CanvasSize | undefined>(undefined);
	/** Packaged theme parts (`ppt/theme/*.xml`) selectable in the inspector. */
	themeOptions = $state.raw<PptxThemeOption[]>([]);
	/** Slide canvas size in pixels. */
	canvasSize = $state.raw<CanvasSize>({
		width: DEFAULT_CANVAS_WIDTH,
		height: DEFAULT_CANVAS_HEIGHT,
	});
	/**
	 * The deck's `p:sldSz` in EMU, seeded from the parse and re-written by the
	 * inspector's Slide Size preset / orientation controls.
	 *
	 * Held alongside {@link canvasSize} rather than derived from it because the
	 * pixel size is lossy: Ledger is 12179300 EMU (1278.5px), so a round-trip
	 * through an integer pixel would move it 6350 EMU and cost the deck its
	 * `ppSlideSizeLedgerPaper` identity. `resolveSlideSizeSelection` decides
	 * which of the two wins at save time.
	 */
	slideSize = $state.raw<SlideSizeEmu | undefined>(undefined);
	/** Archive-path -> displayable URL map for media + poster frames. */
	mediaDataUrls = $state.raw<Map<string, string>>(new Map());
	/** Presentation theme colours used to resolve scheme-based table styles. */
	colorScheme = $state.raw<PptxThemeColorScheme | undefined>(undefined);
	presentationTheme = $state.raw<PptxTheme | undefined>(undefined);
	/** Parsed presentation table-style definitions keyed by style id. */
	tableStyleMap = $state.raw<ParsedTableStyleMap | undefined>(undefined);
	/** `ppt/tableStyles.xml`'s `<a:tblStyleLst @def>` default style GUID. */
	tableStylesDefaultId = $state.raw<string | undefined>(undefined);
	/**
	 * Style GUIDs deleted from `tableStyleMap` via the table style editor,
	 * pending removal from `ppt/tableStyles.xml` on the next save. See
	 * `tableStyleSaveOptions` / `applyTableStyleDelete` in `pptx-viewer-shared`.
	 */
	tableStylesToDelete = $state.raw<string[]>([]);
	/** True while a load is in flight. */
	loading = $state(false);
	/**
	 * The editor is open while the rest of a long deck still parses: `loading` is false by then,
	 * `handler` still null, and {@link completeCount} goes up when it ends.
	 */
	deckLoading = $state(false);
	/** Incremented when a deck that opened early has loaded whole. */
	completeCount = $state(0);
	/** Webfont download progress while a load waits for the deck's fonts (after a short delay). */
	fontProgress = $state.raw<DeckWebfontProgress | null>(null);
	/** Error message from the last failed load, or null. */
	error = $state<string | null>(null);
	/** True when the file is password-protected and could not be opened. */
	isEncrypted = $state(false);
	/** The live `PptxHandler` for the loaded file (or null). */
	handler = $state.raw<PptxHandler | null>(null);
	/** Incremented after each successful load (drives `load` callbacks). */
	loadCount = $state(0);

	#renderToken = 0;
	/** The rules of the deck on screen, when it opened before all of it had parsed. */
	#progressive: ProgressiveDeckController | null = null;
	/** This viewer's deck in the module-wide glyph-outline cache, released with the deck. */
	#outlineFonts = createEmbeddedOutlineFontsSlot(glyphOutlineFontCache);
	#activeBlobUrls: string[] = [];

	/**
	 * Why the deck now loaded was loaded. A collaboration room may replace the
	 * host's own `source` (a late joiner's bootstrap) but never a file the user
	 * opened during the session (`shouldRoomSlidesReplaceLoad`).
	 */
	loadOrigin: CollabLoadOrigin = $state('user');

	/**
	 * Options-derived load flags for `PptxHandler.load`: Trust Center > "Allow
	 * external content", which core reads as `allowExternalImages`, and the
	 * host `limits` prop. The composition root overwrites this once
	 * `ViewerOptionsState` exists, so every load call site (open file, restore
	 * version, collaboration bootstrap, ...) picks up the live Trust Center
	 * value without threading options through each of them individually. Left
	 * as its safe default (external images blocked) for callers that never set
	 * it, e.g. this class used stand-alone in a test.
	 */
	getLoadOptions: () => Pick<PptxHandlerLoadOptions, 'allowExternalImages' | 'limits'> = () => ({});

	/**
	 * Translates the load-error text for a deck over a load limit (host
	 * `limits` prop). Set by the composition root; left unset, the error keeps
	 * the core's English message.
	 */
	translate: LoadLimitTranslate | undefined = undefined;
	getPreviewOptions?: () => Omit<Parameters<typeof createProgressiveSlidePreview>[0], 'isCurrent'>;

	/**
	 * Lets a long deck open for editing while the rest of it parses (`progressive-open-session` in
	 * `ooxml-ui/pptx`). Set by the composition root; unset opens every deck whole.
	 */
	earlyOpen?: EarlyOpenHost;

	/**
	 * The host `googleFonts` prop, read when a load waits for the deck's
	 * webfonts. Set by the composition root; unset loads from Google Fonts.
	 */
	getGoogleFonts: () => GoogleFontsOption | undefined = () => undefined;

	/**
	 * The viewer's host fonts (`state/host-fonts.svelte.ts`): a loaded deck is shown once their
	 * faces are registered (bounded), so its first paint already uses them. Set by the
	 * composition root; unset waits for nothing.
	 */
	hostFonts: { readonly ready: Promise<unknown> } | null | undefined = undefined;

	/** The slides to install when an edit asks for `next` (`ProgressiveDeckController`). */
	acceptSlides(current: PptxSlide[], next: PptxSlide[]): PptxSlide[] {
		return this.#progressive?.acceptSlides(current, next) ?? next;
	}

	/**
	 * What a save waits for: the rest of a deck that opened early, or a macro that runs;
	 * `undefined` when nothing is missing. Rejects when that load fails or another deck was opened.
	 */
	whenDeckLoaded(): Promise<void> | undefined {
		const deck = this.#progressive;
		return !deck || deck.getSnapshot().complete
			? presentationMacrosIdle(() => this.handler)
			: deck.whenComplete(() => undefined);
	}

	/** The deck on screen, when it opened early: commands on the whole deck wait for it. */
	progressiveDeck(): ProgressiveDeckController | null {
		return this.#progressive;
	}

	/** Another document replaces the one that opened early, or it failed with nothing edited. */
	#dropProgressive(): void {
		const deck = this.#progressive;
		this.#progressive = null;
		const whole = deck?.getSnapshot().complete;
		// A whole deck may still hold a command that waits for the user's typing to end.
		deck?.drop();
		if (deck && !whole) {
			this.slides = [];
			this.earlyOpen?.abandoned();
		}
		this.deckLoading = false;
	}

	/** Free the deck that was open; `next` are the URLs of the one that replaces it. */
	#releasePrevious(next: string[]): void {
		this.handler?.dispose();
		this.handler = null;
		revokeBlobUrls(this.mediaDataUrls.values());
		revokeBlobUrls(this.#activeBlobUrls);
		this.#activeBlobUrls = next;
	}

	#openEarly(opening: ProgressiveOpening, blobUrls: string[]): void {
		this.#releasePrevious(blobUrls);
		const { width, height, theme } = opening;
		this.slides = buildSaveSlides(opening.slides, opening.templates);
		this.mediaDataUrls = new Map(opening.mediaUrls);
		this.compatibilityWarnings = [];
		this.#installDeck({ ...opening.settings, width, height, theme }, undefined);
		this.#progressive = opening.controller;
		this.deckLoading = true;
		this.loading = false;
		this.loadCount += 1;
		// Seeds the editor now, so the next batch of slides finds this deck in it.
		flushSync();
		if (opening.recovered) {
			this.earlyOpen?.recovered?.();
		}
	}

	#absorb(rewrite: ProgressiveRewrite, assets: ProgressiveAssets, whole = false): void {
		if (assets.mediaUrls.size > 0) {
			this.mediaDataUrls = new Map([...this.mediaDataUrls, ...assets.mediaUrls]);
		}
		this.earlyOpen?.absorb(rewrite, assets, whole);
	}

	/** Everything of a deck but its slides, their media and its load warnings. */
	#installDeck(
		parsed: Omit<PptxData, 'slides'>,
		nextTableStyleMap: ParsedTableStyleMap | undefined,
	): void {
		this.slideMasters = parsed.slideMasters ?? [];
		this.notesMaster = parsed.notesMaster;
		this.handoutMaster = parsed.handoutMaster;
		this.sections = parsed.sections ?? [];
		this.headerFooter = parsed.headerFooter ?? {};
		this.firstSlideNumber = parsed.firstSlideNumber;
		this.presentationProperties = parsed.presentationProperties ?? {};
		this.viewProperties = parsed.viewProperties;
		this.modifyVerifier = parsed.modifyVerifier;
		this.customShows = parsed.customShows ?? [];
		this.modernCommentAuthors = parsed.modernCommentAuthors ?? [];
		this.commentAuthors = parsed.commentAuthors ?? [];
		this.coreProperties = parsed.coreProperties;
		this.appProperties = parsed.appProperties;
		this.customProperties = parsed.customProperties ?? [];
		this.tagCollections = parsed.tags ?? [];
		this.embeddedFonts = parsed.embeddedFonts ?? [];
		// Synchronous, not an effect: registers this deck's embedded fonts'
		// real outlines (see glyph-outline-cache.svelte.ts) BEFORE the first
		// render that uses them. The font parser loads on the first envelope
		// glyph that needs it; the cache subscription repaints then. Releases
		// the previous deck's fonts.
		this.#outlineFonts.set(parsed.embeddedFonts ?? []);
		this.signatures = parsed.signatures;
		this.isPasswordProtected = parsed.isPasswordProtected ?? false;
		this.hasMacros = parsed.hasMacros ?? false;
		// 9525 EMU per pixel (matches React/Vue's useLoadContent conversion).
		this.notesCanvasSize =
			parsed.notesWidthEmu && parsed.notesHeightEmu
				? {
						width: Math.round(parsed.notesWidthEmu / 9525),
						height: Math.round(parsed.notesHeightEmu / 9525),
					}
				: undefined;
		this.themeOptions = parsed.themeOptions ?? [];
		this.colorScheme = parsed.theme?.colorScheme;
		this.presentationTheme = parsed.theme;
		this.tableStyleMap = nextTableStyleMap;
		this.tableStylesDefaultId = parsed.tableStylesDefaultId;
		this.tableStylesToDelete = [];
		this.canvasSize = {
			width: parsed.width ?? DEFAULT_CANVAS_WIDTH,
			height: parsed.height ?? DEFAULT_CANVAS_HEIGHT,
		};
		// `p:sldSz` verbatim. Kept even when it matches no preset, so a save
		// re-emits the authored dimensions instead of a pixel round-trip.
		this.slideSize =
			typeof parsed.widthEmu === 'number' &&
			typeof parsed.heightEmu === 'number' &&
			parsed.widthEmu > 0 &&
			parsed.heightEmu > 0
				? {
						widthEmu: parsed.widthEmu,
						heightEmu: parsed.heightEmu,
						type: parsed.slideSizeType ?? '',
					}
				: undefined;
	}

	#loadErrorMessage(err: unknown): string {
		if (this.translate) {
			return pptxLoadErrorMessage(err, this.translate);
		}
		return err instanceof Error ? err.message : String(err);
	}

	/** Parse a `.pptx` buffer into reactive viewer state. */
	async load(raw: Uint8Array | ArrayBuffer, origin: CollabLoadOrigin = 'user'): Promise<void> {
		this.loadOrigin = origin;
		this.source = raw;
		this.onLoadStarted?.();
		const token = ++this.#renderToken;
		this.#dropProgressive();
		const { earlyOpen } = this;
		const newHandler = new PptxHandler();
		const resources = createPresentationLoadResources(newHandler);
		const loadBlobUrls = resources.blobUrls;
		const previewOptions = this.getPreviewOptions?.();
		const preview =
			previewOptions &&
			createProgressiveSlidePreview({
				...previewOptions,
				isCurrent: () => token === this.#renderToken,
				source: raw,
				onPartialLoad: (state) => earlyOpen?.partialLoad?.(state),
				editor: earlyOpen && {
					blobUrls: loadBlobUrls,
					allowed: earlyOpen.allowed,
					isBusy: earlyOpen.isBusy,
					isEdited: earlyOpen.isEdited,
					sessionRecovery: () => earlyOpen.sessionRecovery?.() ?? false,
					copy: earlyOpen.copy,
					open: (opening) => this.#openEarly(opening, loadBlobUrls),
					fill: (rewrite, assets) => this.#absorb(rewrite, assets),
				},
			});

		try {
			this.loading = true;
			this.fontProgress = null;
			this.error = null;
			this.isEncrypted = false;

			const buffer =
				raw instanceof Uint8Array
					? raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength)
					: raw;

			// ── The deck's Google Fonts webfonts ─────
			// Started as soon as core has parsed the slides (`onSlidesParsed`), so the
			// download runs while the rest of the deck loads and media resolves;
			// awaited before the deck is shown, which it holds back only briefly (see
			// deck-webfont-readiness.ts). Nothing after that point changes slide text,
			// so these slides name the same faces (and stylesheet) as the committed ones.
			let webfonts: Promise<unknown> | undefined;
			const startWebfonts = (
				deckSlides: PptxSlide[],
				deckEmbeddedFonts: PptxEmbeddedFont[],
			): void => {
				if (typeof document === 'undefined' || token !== this.#renderToken) {
					return;
				}
				webfonts = prepareDeckWebfonts({
					document,
					linkId: SVELTE_GOOGLE_FONTS_LINK_ID,
					slides: deckSlides,
					embeddedFonts: deckEmbeddedFonts,
					googleFontsBase: resolveGoogleFontsCss2Base(this.getGoogleFonts()),
					hostFonts: this.hostFonts,
					onProgress: (progress) => {
						if (token === this.#renderToken) {
							this.fontProgress = progress;
						}
					},
				});
			};
			// Start the stylesheet for the fonts the deck declares from its bytes, before parsing even
			// reaches the slides (`prefetchDeckWebfonts`); `startWebfonts` then adds the exact one.
			if (typeof document !== 'undefined') {
				prefetchDeckWebfonts({
					document,
					linkId: SVELTE_GOOGLE_FONTS_LINK_ID,
					bytes: buffer as ArrayBuffer,
					googleFontsBase: resolveGoogleFontsCss2Base(this.getGoogleFonts()),
				});
			}
			const parsed = await newHandler.load(buffer as ArrayBuffer, {
				...this.getLoadOptions(),
				recoveryCopy: isRecoveredPresentation(raw),
				onSlidesParsed: (deck) => startWebfonts([...deck.slides], [...deck.embeddedFonts]),
				editableSlides: Boolean(earlyOpen),
				...(preview && { onSlideLoaded: (progress) => preview.show(newHandler, progress) }),
			});
			if (token !== this.#renderToken) {
				return;
			}
			// A JSON document is imported without the slide hook.
			if (!webfonts) {
				startWebfonts(parsed.slides, parsed.embeddedFonts ?? []);
			}

			// The pictures and media of a deck that is already open came with each slide.
			const loadedSlides = this.#progressive ? [] : parsed.slides;
			// Media, poster frames and embedded sounds, then lazy picture URLs.
			const mediaUrls = await resolveMediaUrls(newHandler, loadedSlides, loadBlobUrls);
			const imageResolvedSlides = await resolveLazyImages(newHandler, loadedSlides);
			const tableCellResolvedSlides = await resolveLazyTableCellImages(
				newHandler,
				imageResolvedSlides,
			);
			const nextTableStyleMap = await resolveLazyTableStyleImages(newHandler, parsed.tableStyleMap);
			const nextSlides = await resolveLazyTextFillBlips(newHandler, tableCellResolvedSlides);

			await webfonts;

			const early = await preview?.settle(parsed.slides);
			// Commit reactive state.
			if (token !== this.#renderToken) {
				return;
			}
			if (!early) {
				this.#releasePrevious(loadBlobUrls);
				this.mediaDataUrls = mediaUrls;
			}
			resources.commit();
			this.handler = newHandler;
			this.slides = early ? parsed.slides : nextSlides;
			this.compatibilityWarnings = newHandler.getCompatibilityWarnings();
			this.#installDeck(parsed, nextTableStyleMap);
			if (early) {
				// The view, selection and undo steps made meanwhile stay as they are.
				this.#absorb(early.rewrite, early.assets, true);
				this.deckLoading = false;
				this.completeCount += 1;
				// The editor holds the whole deck once its effects ran; then what waited may run.
				flushSync();
				early.controller.finish();
			} else {
				this.loadCount += 1;
			}
		} catch (err) {
			// An edited deck stays open, unsaveable: `deckLoading` stays set and its controller failed.
			const kept = await preview?.keep(resources.release);
			if (kept) {
				resources.commit();
				earlyOpen?.incomplete(this.#loadErrorMessage(err));
			} else if (token === this.#renderToken) {
				this.#dropProgressive();
				if (err instanceof EncryptedFileError) {
					this.isEncrypted = true;
				} else {
					this.error = this.#loadErrorMessage(err);
				}
			}
		} finally {
			preview?.dispose();
			resources.releaseIfUncommitted();
			if (token === this.#renderToken) {
				this.fontProgress = null;
				this.loading = false;
			}
		}
	}

	/**
	 * Replace the live handler with one core rebuilt (master-view CRUD returns
	 * a fresh package rather than a patch). Disposes the previous handler; the
	 * Blob URLs stay valid because the media parts are unchanged.
	 */
	adoptHandler(next: PptxHandler, keepPrevious = false, data?: PptxData): void {
		if (next === this.handler) {
			return;
		}
		if (!keepPrevious) {
			this.handler?.dispose();
		}
		this.handler = next;
		if (data) {
			this.themeOptions = data.themeOptions ?? [];
			this.notesMaster = data.notesMaster;
		}
	}

	/** Replace the table styles, also for the next save. */
	changeTableStyles(styles: ParsedTableStyleMap): void {
		const { tableStyleMap, tableStylesToDelete } = this;
		const next = applyTableStyleMapChange({ tableStyleMap, tableStylesToDelete }, styles);
		this.tableStyleMap = next.tableStyleMap;
		this.tableStylesToDelete = next.tableStylesToDelete;
	}

	/** Show and save the table styles and fonts that slides of another deck brought. */
	adoptImportedParts({
		tableStyles,
		embeddedFonts,
	}: Pick<SlidePackageClipboardPaste, 'tableStyles' | 'embeddedFonts'>): void {
		if (tableStyles) {
			this.tableStyleMap = tableStyles.tableStyleMap;
			this.tableStylesToDelete = tableStyles.tableStylesToDelete;
		}
		if (embeddedFonts) {
			this.embeddedFonts = embeddedFonts;
			this.#outlineFonts.set(embeddedFonts);
		}
	}

	/**
	 * Take over the package of a newer version of the open file, and what this loader keeps of its
	 * deck; `slides` still have the shapes of their layouts and masters. The handler that was open
	 * is freed by the live changes, and its Blob URLs stay valid for undo until the deck closes.
	 */
	adoptVersion(update: LiveDeckUpdate, slides: PptxSlide[]): void {
		const { fields } = update;
		this.handler = update.handler;
		this.#activeBlobUrls.push(...update.blobUrls);
		if (update.mediaUrls.size > 0) {
			this.mediaDataUrls = new Map([...this.mediaDataUrls, ...update.mediaUrls]);
		}
		this.slides = slides;
		if (fields.embeddedFonts !== this.embeddedFonts) {
			this.embeddedFonts = fields.embeddedFonts;
			this.#outlineFonts.set(fields.embeddedFonts);
		}
		this.slideMasters = fields.slideMasters;
		this.notesMaster = fields.notesMaster;
		this.handoutMaster = fields.handoutMaster;
		this.firstSlideNumber = fields.firstSlideNumber;
		this.viewProperties = fields.viewProperties;
		this.modifyVerifier = fields.modifyVerifier;
		this.signatures = fields.signatures;
		this.hasMacros = fields.hasMacros;
		this.canvasSize = fields.canvasSize;
		this.slideSize = fields.slideSize as SlideSizeEmu | undefined;
		this.notesCanvasSize = fields.notesCanvasSize;
		this.themeOptions = fields.themeOptions;
		this.presentationTheme = fields.theme;
		this.colorScheme = fields.theme?.colorScheme;
		this.tableStyleMap = fields.tableStyleMap;
		this.tableStylesDefaultId = fields.tableStylesDefaultId;
	}

	/** Cancel in-flight loads, revoke Blob URLs, dispose the handler. */
	dispose(): void {
		this.#renderToken++;
		this.#progressive?.drop();
		revokeBlobUrls(this.#activeBlobUrls);
		this.#activeBlobUrls = [];
		revokeBlobUrls(this.mediaDataUrls.values());
		this.handler?.dispose();
		this.handler = null;
		this.#outlineFonts.release();
	}
}
