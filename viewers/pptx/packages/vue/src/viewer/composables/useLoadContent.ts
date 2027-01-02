import type {
	CollaborationOutputTracker,
	DeckSaveIntent,
	DeckSavePurpose,
	DeckWebfontProgress,
	GoogleFontsOption,
	InlineTextDraft,
	LiveDeckUpdate,
	LoadLimitTranslate,
	PendingInlineTextEdit,
	PptxLoadLimits,
	ProgressiveDeckController,
	SlideSizeEmu,
} from 'ooxml-ui/pptx';
import {
	applyInlineTextDraft,
	createPresentationLoadResources,
	isRecoveredPresentation,
	createProgressiveSlidePreview,
	historyTheme,
	applyImagePathPatches,
	buildDeckSaveOptions,
	overlayPendingSlideText,
	overlayMasterViewInlineSnapshot,
	pptxLoadErrorMessage,
	prefetchDeckWebfonts,
	prepareDeckWebfonts,
	resolveGoogleFontsCss2Base,
	resolveMediaUrls,
	resolveSlideSizeSelection,
	resolveTableCellImageUrls,
	resolveTableStyleImageUrls,
	resolveTextFillBlipUrls,
	saveDeckWithPassword,
	presentationMacrosIdle,
	writePresentation,
} from 'ooxml-ui/pptx';
import type {
	ParsedTableStyleMap,
	PptxAppProperties,
	PptxCommentAuthor,
	PptxCompatibilityWarning,
	PptxCoreProperties,
	PptxCustomProperty,
	PptxCustomShow,
	PptxData,
	PptxDeckSettings,
	PptxEmbeddedFont,
	PptxHandoutMaster,
	PptxHeaderFooter,
	PptxLayoutOption,
	PptxModernCommentAuthor,
	PptxModifyVerifier,
	PptxNotesMaster,
	PptxPresentationProperties,
	PptxSaveFormat,
	PptxSection,
	PptxElement,
	PptxHandlerLoadOptions,
	PptxSlide,
	PptxSlideMaster,
	PptxTagCollection,
	PptxTheme,
	PptxThemeOption,
	PptxViewProperties,
	SignatureSummary,
} from 'pptx-viewer-core';
import { PptxHandler, EncryptedFileError } from 'pptx-viewer-core';
import { onScopeDispose, ref, shallowRef, toValue, watch } from 'vue';
import type { MaybeRefOrGetter, Ref, ShallowRef } from 'vue';

import { DEFAULT_CANVAS_HEIGHT, DEFAULT_CANVAS_WIDTH } from '../constants';
import type { CanvasSize } from '../types';
import { collectImagePaths } from './load-content-helpers';
import type { TemplateElementMap } from './template-editing';
import { buildSaveSlides, partitionTemplateElements } from './template-editing';
import { VUE_GOOGLE_FONTS_LINK_ID } from './useGoogleWebfonts';
import { useProgressiveDeck } from './useProgressiveDeck';
import type { EarlyOpenOptions } from './useProgressiveDeck';

/**
 * `useLoadContent`: Vue port of the React hook of the same name.
 *
 * Watches a reactive `content` source and parses it into reactive viewer
 * state via the framework-agnostic `PptxHandler` from `pptx-viewer-core`.
 * The heavy lifting (ZIP, XML parse, theme/master/layout resolution, media
 * extraction) all lives in core; this composable only wires the async load
 * into Vue reactivity and manages Blob-URL / handler lifecycle.
 *
 * Differences vs. React:
 *  - The `useEffect(..., [content])` cleanup pattern becomes a `watch` with a
 *    cancellation token plus `onScopeDispose` for unmount cleanup.
 *  - State setters become returned `ref`s mutated in place.
 *
 * Originally the viewer-first subset of the React hook; the extra pieces of
 * presentation metadata (sections, custom shows, embedded fonts, digital
 * signatures, etc.) were added alongside the corresponding features.
 */
export interface UseLoadContentResult {
	/**
	 * The open deck goes on with a newer version of its file. `install` puts the values of that
	 * version in place, which is no edit.
	 */
	adoptVersion: (
		version: Pick<LiveDeckUpdate, 'handler' | 'mediaUrls' | 'blobUrls'>,
		install: () => void,
	) => void;
	/** What this deck was loaded with. */
	getLoadOptions: () => Pick<PptxHandlerLoadOptions, 'allowExternalImages' | 'limits'>;
	/** Parsed slides (with image Blob URLs patched in), template elements removed. */
	slides: ShallowRef<PptxSlide[]>;
	/**
	 * Master/layout (template) elements pulled out of each slide at load time,
	 * keyed by `slide.id`. Edited in `editTemplateMode` and merged back (behind the
	 * slide content) by every save path via {@link buildSaveSlides}.
	 */
	templateElementsBySlideId: ShallowRef<TemplateElementMap>;
	/** Slide canvas size in pixels. */
	canvasSize: Ref<CanvasSize>;
	/**
	 * The slide size in EMU (`p:sldSz`), seeded from the loaded deck and updated
	 * by the inspector's preset / orientation controls.
	 *
	 * Held ALONGSIDE {@link canvasSize} rather than derived from it because the
	 * pixel round-trip is lossy: Ledger is 12179300 EMU = 1278.5px, and rounding
	 * that to an integer pixel and back moves it far enough to lose the deck's
	 * `ppSlideSizeLedgerPaper` identity. `resolveSlideSizeSelection` decides
	 * which of the two wins whenever they disagree.
	 */
	slideSize: Ref<SlideSizeEmu | undefined>;
	/** Resolved presentation theme. */
	theme: ShallowRef<PptxTheme | undefined>;
	/** Theme colour map (`accent1`→hex, …) used to re-resolve colours on theme switch. */
	themeColorMap: ShallowRef<Record<string, string> | undefined>;
	/** Slide masters (for placeholder/background resolution). */
	slideMasters: ShallowRef<PptxSlideMaster[]>;
	/** Slide-layout choices for the New-Slide gallery (`{ path, name }`). */
	layoutOptions: ShallowRef<PptxLayoutOption[]>;
	/** Archive-path → displayable URL map for media + poster frames. */
	mediaDataUrls: ShallowRef<Map<string, string>>;
	/** True while a load is in flight. */
	loading: Ref<boolean>;
	/** Webfont download progress while a load waits for the deck's fonts (after a short delay). */
	fontProgress: ShallowRef<DeckWebfontProgress | null>;
	/**
	 * The editor is open while the rest of a long deck still parses (`loading` is then false and
	 * `handler` null).
	 */
	deckLoading: Ref<boolean>;
	/** Slides that parsed are being installed: `slides` changes, but nobody edited the deck. */
	installingSlides: Ref<boolean>;
	/** What a save waits for before it notes what it saves; `undefined` when nothing is missing. */
	whenDeckLoaded: () => Promise<void> | undefined;
	/** The deck on screen, when it opened early: commands on the whole deck wait for it. */
	progressiveDeck: () => ProgressiveDeckController | null;
	/** Error message from the last failed load, or null. */
	error: Ref<string | null>;
	/** True when the file is password-protected and could not be opened. */
	isEncrypted: Ref<boolean>;
	/** The live `PptxHandler` for the loaded file (or null). */
	handler: ShallowRef<PptxHandler | null>;
	/** Parsed document core properties (title/author/subject/…). */
	coreProperties: ShallowRef<PptxCoreProperties | undefined>;
	/** Parsed custom document properties (name/type/value), empty when none. */
	customProperties: ShallowRef<PptxCustomProperty[]>;
	/** Parsed application properties (manager/company/…), or undefined. */
	appProperties: ShallowRef<PptxAppProperties | undefined>;
	/** Parsed `ppt/tags/tag*.xml` collections (name/value pairs), empty when none. */
	tagCollections: ShallowRef<PptxTagCollection[]>;
	/** Embedded fonts (for `@font-face` injection). */
	embeddedFonts: ShallowRef<PptxEmbeddedFont[]>;
	/**
	 * The deck's verified signatures (`PptxData.signatures`), `undefined` when it carries
	 * none. Present it through `signatureStatusView` (`ooxml-ui/pptx`), never from the parts alone.
	 */
	signatures: ShallowRef<SignatureSummary | undefined>;
	/**
	 * Parsed `ppt/tableStyles.xml` map (GUID → style entry), or `undefined`
	 * when the presentation has no table styles part. Feeds table banding /
	 * header colour resolution by table-style GUID.
	 */
	tableStyleMap: ShallowRef<ParsedTableStyleMap | undefined>;
	/** `ppt/tableStyles.xml`'s `<a:tblStyleLst @def>` default style GUID. */
	tableStylesDefaultId: ShallowRef<string | undefined>;
	/**
	 * Style GUIDs deleted from `tableStyleMap` via the table style editor,
	 * pending removal from `ppt/tableStyles.xml` on the next save. See
	 * `tableStyleSaveOptions` / `applyTableStyleDelete` in `pptx-viewer-shared`.
	 */
	tableStylesToDelete: ShallowRef<string[]>;
	/** Ordered presentation sections (`p:sectionLst`), empty when none. */
	sections: ShallowRef<PptxSection[]>;
	/** Named custom slide shows (`p:custShowLst`), empty when none. */
	customShows: ShallowRef<PptxCustomShow[]>;
	/**
	 * Modern comment authors (`ppt/commentAuthors.xml`'s `p188:` schema), used
	 * to seed the `@`-mention typeahead (`matchCommentMentionAuthors`,
	 * `pptx-viewer-shared`). Empty when the deck has no modern comments.
	 */
	modernCommentAuthors: ShallowRef<PptxModernCommentAuthor[]>;
	/** Legacy comment authors (`p:cm`'s original `ppt/commentAuthors.xml` schema), empty when none. */
	commentAuthors: ShallowRef<PptxCommentAuthor[]>;
	/** Presentation-level slide-show properties (`presentationPr.xml`); reactive so Set Up Slide Show persists. */
	presentationProperties: ShallowRef<PptxPresentationProperties>;
	/**
	 * View properties (`ppt/viewProps.xml`, `p:viewPr`): grid spacing, snap /
	 * guide toggles, last view, splitter state, etc. `gridSpacing` lives here,
	 * NOT on `presentationProperties` -- `p:gridSpacing` is a child of
	 * `p:viewPr`, and a real PowerPoint file never populates it under
	 * `p:presentationPr`.
	 */
	viewProperties: ShallowRef<PptxViewProperties | undefined>;
	/** Presentation-level header/footer settings, or `undefined`. */
	headerFooter: ShallowRef<PptxHeaderFooter | undefined>;
	firstSlideNumber: ShallowRef<number | undefined>;
	/** Parsed notes master, or `undefined` when absent. */
	notesMaster: ShallowRef<PptxNotesMaster | undefined>;
	/** Parsed handout master, or `undefined` when absent. */
	handoutMaster: ShallowRef<PptxHandoutMaster | undefined>;
	/** Theme parts discovered in the package (`{ path, name }`), empty when none. */
	themeOptions: ShallowRef<PptxThemeOption[]>;
	/** Notes page size in pixels (`p:notesSz`), or `undefined` when absent. */
	notesCanvasSize: Ref<CanvasSize | undefined>;
	/**
	 * Write-protection verifier from `p:modifyVerifier` (`presentationPr.xml`),
	 * or `undefined` when the deck carries none. Feeds
	 * `readOnlyRecommendation` (`pptx-viewer-shared`), which the read-only
	 * banner uses to default a password-protected deck open read-only.
	 */
	modifyVerifier: ShallowRef<PptxModifyVerifier | undefined>;
	/** Whether the package has a VBA project, so that Save As offers `.pptm`. */
	hasMacros: Ref<boolean>;
	/**
	 * `handler.getCompatibilityWarnings()` right after this load: every
	 * warning the parse reported, deck-scoped and slide-scoped alike (the
	 * same list `attachSlideWarnings` partitions per slide, read back whole).
	 * Feeds `compatibilityWarningToasts` (`pptx-viewer-shared`) for the
	 * compat-warning toast stack.
	 */
	compatibilityWarnings: ShallowRef<PptxCompatibilityWarning[]>;
	/** Serialise the current presentation back to `.pptx` bytes. */
	getContent: () => Promise<Uint8Array>;
	/**
	 * Serialise for bytes this viewer will read back itself: the autosave
	 * crash-recovery snapshot, and the re-serialise-then-reload cycle behind
	 * "apply theme". Always a plain ZIP even when the deck is password
	 * protected, because neither reader can supply the password (see
	 * `deck-save-encryption` in `pptx-viewer-shared` for the rationale and the
	 * privacy tradeoff it accepts).
	 */
	getRecoverySnapshot: (draft?: InlineTextDraft | null) => Promise<Uint8Array>;
	/** Serialise to a specific OpenXML format (pptx / ppsx / pptm). */
	saveAs: (format?: PptxSaveFormat) => Promise<Uint8Array>;
}

export interface UseLoadContentOptions {
	preview?: Pick<Parameters<typeof createProgressiveSlidePreview>[0], 'getRoot' | 'translate'>;
	getInitialSlide?: () => number | undefined;
	/** Current list edit only; serialization does not blur or commit the editor. */
	getPendingInlineEdit?: () => PendingInlineTextEdit | undefined;
	/** The real deck while a Design gallery hover preview shows; save and recovery serialize it. */
	/** Tells the document's own bytes when the host hands them back (`CloudDocumentController`). */
	trackOutput?: CollaborationOutputTracker;
	getHeldDeck?: () =>
		| { slides: PptxSlide[]; templateElementsBySlideId: Record<string, PptxElement[]> }
		| undefined;
	/**
	 * Called after a parse fully applies to viewer state (slides & co.).
	 * Collaboration uses this to re-adopt the shared doc's slides when a local
	 * load lands mid-session and would otherwise clobber remotely-synced state.
	 */
	onContentApplied?: (openedEarly: boolean) => void;
	/**
	 * Called when a deck comes on screen: early, or with the whole parse. The recent colours and
	 * view toggles are taken from the deck then; the end of a load that opened early leaves them.
	 */
	onDeckShown?: () => void;
	/**
	 * Lets a long deck open for editing while the rest of it parses (`progressive-open-session` in
	 * `ooxml-ui/pptx`). Left out, every deck opens whole.
	 */
	earlyOpen?: EarlyOpenOptions;
	/**
	 * The File > Info > Protect Presentation state, read at save time. When it
	 * yields a password the deck is serialised through `saveEncrypted` (an OLE2
	 * container), not `save` (a plain ZIP). A getter rather than a value so the
	 * secret is always the current one, no matter when the dialog set it.
	 */
	getSaveIntent?: () => DeckSaveIntent;
	/**
	 * The File > Fonts "Embed fonts in the file" toggle, read at save time.
	 * `false` strips `p:embeddedFontLst`, the `/font` relationships and the
	 * `.fntdata` parts; the default (omitted, or `true`) keeps whatever the deck
	 * arrived with. A getter, not a value, for the same reason as
	 * {@link getSaveIntent}: the composable is created before the panel that
	 * owns the flag, and the answer must be the current one.
	 */
	getEmbedFonts?: () => boolean;
	/** Whether the deck is open in a shared session (`PptxHandlerSaveOptions.sharedSession`). */
	isSharedSession?: () => boolean;
	/**
	 * Whether the parsed deck keeps its linked (`http://`/`https://`) picture
	 * and media addresses; omitted or `false` (core's own default) leaves them
	 * out. `PowerPointViewer` passes `true`: the model keeps them and each
	 * surface withholds them until the viewer allows linked content.
	 */
	getAllowExternalImages?: () => boolean;
	/**
	 * The host `limits` prop, read at load time and passed to
	 * `PptxHandler.load`; omitted or `undefined` keeps the core defaults.
	 */
	getLimits?: () => PptxLoadLimits | undefined;
	/**
	 * The host `googleFonts` prop, read at load time: the load waits (bounded)
	 * for the Google Fonts faces the deck draws before showing it.
	 */
	getGoogleFonts?: () => GoogleFontsOption | undefined;
	/**
	 * The viewer's host fonts (`useHostFonts`): a loaded deck is shown once their faces are
	 * registered (bounded), so its first paint already uses them.
	 */
	hostFonts?: { readonly ready: Promise<unknown> } | null | undefined;
	/**
	 * Translates the load-error text for a deck over a load limit (the
	 * viewer's `t`). Omitted, the error keeps the core's English message.
	 */
	translate?: LoadLimitTranslate;
}

export function useLoadContent(
	content: MaybeRefOrGetter<Uint8Array | ArrayBuffer | null | undefined>,
	options?: UseLoadContentOptions,
): UseLoadContentResult {
	const templateElementsBySlideId = shallowRef<TemplateElementMap>({});
	const canvasSize = ref<CanvasSize>({
		width: DEFAULT_CANVAS_WIDTH,
		height: DEFAULT_CANVAS_HEIGHT,
	});
	const slideSize = ref<SlideSizeEmu | undefined>(undefined);
	const theme = shallowRef<PptxTheme | undefined>(undefined);
	const themeColorMap = shallowRef<Record<string, string> | undefined>(undefined);
	const slideMasters = shallowRef<PptxSlideMaster[]>([]);
	const layoutOptions = shallowRef<PptxLayoutOption[]>([]);
	const mediaDataUrls = shallowRef<Map<string, string>>(new Map());
	const progressive = useProgressiveDeck(templateElementsBySlideId, mediaDataUrls);
	const { slides } = progressive;
	const loading = ref(false);
	const fontProgress = shallowRef<DeckWebfontProgress | null>(null);
	const error = ref<string | null>(null);
	const isEncrypted = ref(false);
	const handler = shallowRef<PptxHandler | null>(null);
	const coreProperties = shallowRef<PptxCoreProperties | undefined>(undefined);
	const customProperties = shallowRef<PptxCustomProperty[]>([]);
	const modifyVerifier = shallowRef<PptxModifyVerifier | undefined>(undefined);
	const hasMacros = ref(false);
	const compatibilityWarnings = shallowRef<PptxCompatibilityWarning[]>([]);
	const appProperties = shallowRef<PptxAppProperties | undefined>(undefined);
	const tagCollections = shallowRef<PptxTagCollection[]>([]);
	const embeddedFonts = shallowRef<PptxEmbeddedFont[]>([]);
	const signatures = shallowRef<SignatureSummary | undefined>(undefined);
	const tableStyleMap = shallowRef<ParsedTableStyleMap | undefined>(undefined);
	const tableStylesDefaultId = shallowRef<string | undefined>(undefined);
	const tableStylesToDelete = shallowRef<string[]>([]);
	const sections = shallowRef<PptxSection[]>([]);
	const customShows = shallowRef<PptxCustomShow[]>([]);
	const modernCommentAuthors = shallowRef<PptxModernCommentAuthor[]>([]);
	const commentAuthors = shallowRef<PptxCommentAuthor[]>([]);
	const presentationProperties = shallowRef<PptxPresentationProperties>({});
	const viewProperties = shallowRef<PptxViewProperties | undefined>(undefined);
	const headerFooter = shallowRef<PptxHeaderFooter | undefined>(undefined);
	const firstSlideNumber = shallowRef<number | undefined>(undefined);
	const notesMaster = shallowRef<PptxNotesMaster | undefined>(undefined);
	const handoutMaster = shallowRef<PptxHandoutMaster | undefined>(undefined);
	const themeOptions = shallowRef<PptxThemeOption[]>([]);
	const notesCanvasSize = ref<CanvasSize | undefined>(undefined);

	let renderToken = 0;
	let activeBlobUrls: string[] = [];

	const disposeHandler = () => {
		if (handler.value) {
			handler.value.dispose();
			handler.value = null;
		}
	};

	const revokeBlobUrls = (urls: string[]) => {
		for (const url of urls) {
			if (url.startsWith('blob:')) {
				URL.revokeObjectURL(url);
			}
		}
	};

	/** Free the deck that was open; `next` are the URLs of the one that replaces it. */
	const releasePrevious = (next: string[]): void => {
		disposeHandler();
		revokeBlobUrls(Array.from(mediaDataUrls.value.values()));
		revokeBlobUrls(activeBlobUrls);
		activeBlobUrls = next;
	};

	/** What the user may change while the slides load: installed once, when the deck opens. */
	const installSettings = (settings: PptxDeckSettings): void => {
		coreProperties.value = settings.coreProperties;
		customProperties.value = settings.customProperties ?? [];
		appProperties.value = settings.appProperties;
		sections.value = settings.sections ?? [];
		customShows.value = settings.customShows ?? [];
		presentationProperties.value = settings.presentationProperties ?? {};
		viewProperties.value = settings.viewProperties;
		headerFooter.value = settings.headerFooter;
	};

	/** The rest of a deck but its slides, their template shapes and their media. */
	const installDeck = (
		parsed: Omit<PptxData, 'slides'>,
		nextTableStyleMap: PptxData['tableStyleMap'],
	): void => {
		canvasSize.value = {
			width: parsed.width ?? DEFAULT_CANVAS_WIDTH,
			height: parsed.height ?? DEFAULT_CANVAS_HEIGHT,
		};
		// `p:sldSz` verbatim, so a preset deck keeps its identity through a
		// save even though the viewer lays out in rounded pixels.
		slideSize.value =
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
		theme.value = parsed.theme;
		themeColorMap.value = parsed.themeColorMap;
		slideMasters.value = parsed.slideMasters ?? [];
		layoutOptions.value = parsed.layoutOptions ?? [];
		modifyVerifier.value = parsed.modifyVerifier;
		hasMacros.value = parsed.hasMacros === true;
		tagCollections.value = parsed.tags ?? [];
		embeddedFonts.value = parsed.embeddedFonts ?? [];
		tableStyleMap.value = nextTableStyleMap;
		tableStylesDefaultId.value = parsed.tableStylesDefaultId;
		tableStylesToDelete.value = [];
		modernCommentAuthors.value = parsed.modernCommentAuthors ?? [];
		commentAuthors.value = parsed.commentAuthors ?? [];
		firstSlideNumber.value = parsed.firstSlideNumber;
		notesMaster.value = parsed.notesMaster;
		handoutMaster.value = parsed.handoutMaster;
		themeOptions.value = parsed.themeOptions ?? [];
		// 9525 EMU per pixel (matches React's useLoadContent conversion).
		notesCanvasSize.value =
			typeof parsed.notesWidthEmu === 'number' &&
			typeof parsed.notesHeightEmu === 'number' &&
			parsed.notesWidthEmu > 0 &&
			parsed.notesHeightEmu > 0
				? {
						width: Math.round(parsed.notesWidthEmu / 9525),
						height: Math.round(parsed.notesHeightEmu / 9525),
					}
				: undefined;
		signatures.value = parsed.signatures;
	};

	const loadErrorMessage = (err: unknown): string => {
		const translate = options?.translate;
		if (translate) {
			return pptxLoadErrorMessage(err, translate);
		}
		return err instanceof Error ? err.message : String(err);
	};

	const getLoadOptions = () => ({
		allowExternalImages: options?.getAllowExternalImages?.(),
		limits: options?.getLimits?.(),
	});

	const adoptVersion: UseLoadContentResult['adoptVersion'] = (version, install) => {
		progressive.installing.value = true;
		try {
			handler.value = version.handler;
			activeBlobUrls.push(...version.blobUrls);
			if (version.mediaUrls.size > 0) {
				mediaDataUrls.value = new Map([...mediaDataUrls.value, ...version.mediaUrls]);
			}
			install();
		} finally {
			progressive.installing.value = false;
		}
	};

	const load = async (raw: Uint8Array | ArrayBuffer) => {
		const token = ++renderToken;
		progressive.reset(options?.earlyOpen);
		const earlyOpen = options?.earlyOpen;
		const newHandler = new PptxHandler();
		const resources = createPresentationLoadResources(newHandler);
		const loadBlobUrls = resources.blobUrls;
		const preview =
			options?.preview &&
			createProgressiveSlidePreview({
				...options.preview,
				initialSlide: options.getInitialSlide?.(),
				isCurrent: () => token === renderToken,
				source: raw,
				onPartialLoad: (state) => earlyOpen?.partialLoad?.(state),
				editor: earlyOpen && {
					blobUrls: loadBlobUrls,
					allowed: earlyOpen.allowed,
					isBusy: earlyOpen.isBusy,
					isEdited: earlyOpen.isEdited,
					sessionRecovery: () => earlyOpen.sessionRecovery?.() ?? false,
					copy: () => ({
						slides: buildSaveSlides(slides.value, templateElementsBySlideId.value),
						settings: {
							sections: sections.value,
							customShows: customShows.value,
							coreProperties: coreProperties.value,
							customProperties: customProperties.value,
							appProperties: appProperties.value,
							presentationProperties: presentationProperties.value,
							viewProperties: viewProperties.value,
							headerFooter: headerFooter.value,
						},
						intent: options.getSaveIntent?.(),
						...earlyOpen.copyTo(),
					}),
					open(opening) {
						const { width, height, theme: openingTheme } = opening;
						releasePrevious(loadBlobUrls);
						slides.value = opening.slides;
						templateElementsBySlideId.value = opening.templates;
						mediaDataUrls.value = new Map(opening.mediaUrls);
						installDeck({ width, height, theme: openingTheme }, undefined);
						installSettings(opening.settings);
						compatibilityWarnings.value = [];
						progressive.opened(opening.controller);
						earlyOpen.opened(opening.activeSlideIndex, opening.recovered);
						options.onDeckShown?.();
						loading.value = false;
					},
					fill: (rewrite, assets) => progressive.absorb(rewrite, assets, earlyOpen),
				},
			});

		try {
			loading.value = true;
			fontProgress.value = null;
			error.value = null;
			isEncrypted.value = false;

			const buffer =
				raw instanceof Uint8Array
					? raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength)
					: raw;

			const fileSizeMB = buffer instanceof ArrayBuffer ? buffer.byteLength / (1024 * 1024) : 0;
			if (fileSizeMB > 50) {
				console.warn(
					`[pptx] Large file detected (${fileSizeMB.toFixed(1)} MB). ` +
						`Loading may use significant memory.`,
				);
			}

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
				if (typeof document === 'undefined' || token !== renderToken) {
					return;
				}
				webfonts = prepareDeckWebfonts({
					document,
					linkId: VUE_GOOGLE_FONTS_LINK_ID,
					slides: partitionTemplateElements(deckSlides).slides,
					embeddedFonts: deckEmbeddedFonts,
					googleFontsBase: resolveGoogleFontsCss2Base(options?.getGoogleFonts?.()),
					hostFonts: options?.hostFonts,
					onProgress: (progress) => {
						if (token === renderToken) {
							fontProgress.value = progress;
						}
					},
				});
			};
			// Start the stylesheet for the fonts the deck declares from its bytes, before parsing even
			// reaches the slides (`prefetchDeckWebfonts`); `startWebfonts` then adds the exact one.
			if (typeof document !== 'undefined') {
				prefetchDeckWebfonts({
					document,
					linkId: VUE_GOOGLE_FONTS_LINK_ID,
					bytes: buffer as ArrayBuffer,
					googleFontsBase: resolveGoogleFontsCss2Base(options?.getGoogleFonts?.()),
				});
			}
			const parsed = await newHandler.load(buffer as ArrayBuffer, {
				recoveryCopy: isRecoveredPresentation(raw),
				...getLoadOptions(),
				onSlidesParsed: (deck) => startWebfonts([...deck.slides], [...deck.embeddedFonts]),
				editableSlides: Boolean(earlyOpen),
				...(preview && { onSlideLoaded: (progress) => preview.show(newHandler, progress) }),
			});
			if (token !== renderToken) {
				return;
			}
			// A JSON document is imported without the slide hook.
			if (!webfonts) {
				startWebfonts(parsed.slides, parsed.embeddedFonts ?? []);
			}

			// The pictures and media of a deck that is already open came with each slide.
			const loadedSlides = progressive.current() ? [] : parsed.slides;

			// ── Media, transition and animation sound URLs ──
			const nextMediaUrls = await resolveMediaUrls(newHandler, loadedSlides, loadBlobUrls);

			// ── Resolve lazily-loaded picture Blob URLs ──
			const { paths: imagePaths, refs: imageRefs } = collectImagePaths(loadedSlides);
			let nextSlides = loadedSlides;
			if (imagePaths.size > 0) {
				const resolvedMap = new Map<string, string>();
				await Promise.all(
					Array.from(imagePaths).map(async (path) => {
						try {
							const url = await newHandler.getImageData(path);
							if (url) {
								resolvedMap.set(path, url);
							}
						} catch {
							// Non-critical: image will show as broken.
						}
					}),
				);

				nextSlides = loadedSlides.map((s) => {
					const newElements = applyImagePathPatches(s.elements, resolvedMap, imageRefs);
					return newElements === s.elements ? s : { ...s, elements: newElements };
				});
			}

			// ── Resolve table cell image-fill Blob URLs ──
			nextSlides = await resolveTableCellImageUrls(nextSlides, (path) =>
				newHandler.getImageData(path),
			);

			// ── Resolve whole-table-STYLE image-fill Blob URLs ──
			const nextTableStyleMap = await resolveTableStyleImageUrls(parsed.tableStyleMap, (path) =>
				newHandler.getImageData(path),
			);

			// ── Resolve text-run picture-fill (a:rPr > a:blipFill) Blob URLs ──
			nextSlides = await resolveTextFillBlipUrls(nextSlides, (path) =>
				newHandler.getImageData(path),
			);

			if (token !== renderToken) {
				return;
			}

			// Pull master/layout (template) elements out of each slide into their own
			// store so the editor can gate / route / merge them back independently.
			const partitioned = partitionTemplateElements(nextSlides);

			if (webfonts) {
				await webfonts;
				if (token !== renderToken) {
					return;
				}
			}

			const early = await preview?.settle(parsed.slides);
			if (token !== renderToken) {
				return;
			}

			// Commit reactive state.
			if (!early) {
				releasePrevious(loadBlobUrls);
				slides.value = partitioned.slides;
				templateElementsBySlideId.value = partitioned.templateElementsBySlideId;
				mediaDataUrls.value = nextMediaUrls;
			}
			resources.commit();
			handler.value = newHandler;
			installDeck(parsed, nextTableStyleMap);
			compatibilityWarnings.value = newHandler.getCompatibilityWarnings();
			if (early && earlyOpen) {
				// The view, selection and undo steps made meanwhile stay as they are.
				progressive.absorb(early.rewrite, early.assets, earlyOpen, {
					slideMasters: parsed.slideMasters ?? [],
					notesMaster: parsed.notesMaster,
					handoutMaster: parsed.handoutMaster,
					theme: historyTheme(parsed.theme, parsed.slideMasters ?? []),
					themeColorMap: parsed.themeColorMap,
				});
				progressive.finish();
			} else {
				installSettings(parsed);
				options?.onDeckShown?.();
			}
			options?.onContentApplied?.(Boolean(early));
		} catch (err) {
			// An edited deck stays open, unsaveable: `deckLoading` stays set and its controller failed.
			const kept = await preview?.keep(resources.release);
			if (kept) {
				resources.commit();
				earlyOpen?.incomplete(loadErrorMessage(err));
			} else if (token === renderToken) {
				progressive.reset(earlyOpen);
				if (err instanceof EncryptedFileError) {
					isEncrypted.value = true;
				} else {
					error.value = loadErrorMessage(err);
				}
			}
		} finally {
			preview?.dispose();
			resources.releaseIfUncommitted();
			if (token === renderToken) {
				fontProgress.value = null;
				loading.value = false;
			}
		}
	};

	const serializeDocument = async (
		format: PptxSaveFormat | undefined,
		purpose: DeckSavePurpose,
		draft: InlineTextDraft | null = null,
		roomSlides?: PptxSlide[],
	): Promise<Uint8Array> => {
		if (!handler.value) {
			throw new Error('No presentation is loaded.');
		}
		const pending = options?.getPendingInlineEdit?.();
		const document = {
			slideMasters: slideMasters.value,
			notesMaster: notesMaster.value,
			handoutMaster: handoutMaster.value,
		};
		const masterWrite =
			pending && 'masterView' in pending.target
				? overlayMasterViewInlineSnapshot(
						document,
						pending.target.masterView,
						pending.snapshot,
						pending.text,
					)
				: null;
		const saveSlides = overlayPendingSlideText(
			buildSaveSlides(
				// A plain inline editor has no rich snapshot: its autosave draft stands in.
				[
					...applyInlineTextDraft(
						roomSlides ?? options?.getHeldDeck?.()?.slides ?? slides.value,
						pending ? null : draft,
					),
				],
				options?.getHeldDeck?.()?.templateElementsBySlideId ?? templateElementsBySlideId.value,
			),
			pending,
		);
		// Merge the separately-stored template (master/layout) elements back in
		// front of (behind) each slide's content before serialising, so template
		// edits persist. Persist edited document metadata (core properties,
		// sections, custom shows, header/footer, tag collections) into the
		// saved file.
		// Routed through the shared decision so a password set in the protection
		// dialog produces an encrypted OLE2 file, exactly as in the other four
		// bindings - unless `purpose` says these bytes are a recovery snapshot,
		// which stays a plain ZIP so it can be reopened without the password
		// (see `deck-save-encryption` in `pptx-viewer-shared`).
		return saveDeckWithPassword(
			handler.value,
			saveSlides,
			buildDeckSaveOptions({
				coreProperties: coreProperties.value,
				customProperties: customProperties.value,
				appProperties: appProperties.value,
				sections: sections.value,
				customShows: customShows.value,
				presentationProperties: presentationProperties.value,
				headerFooter: headerFooter.value,
				// Design > Slide Size. Without this the card resized the stage and
				// the saved `p:sldSz` still said whatever the deck arrived with, so
				// every slide-size edit was discarded at the file boundary.
				slideSize: resolveSlideSizeSelection({
					current: slideSize.value,
					canvas: canvasSize.value,
				}).size,
				// Design > Slide Size > Number slides from.
				firstSlideNumber: firstSlideNumber.value,
				slideMasters: masterWrite?.slideMasters ?? slideMasters.value,
				notesMaster: masterWrite?.notesMaster ?? notesMaster.value,
				handoutMaster: masterWrite?.handoutMaster ?? handoutMaster.value,
				tagCollections: tagCollections.value,
				// Without this core falls back to `viewProps.xml` as it was FIRST
				// opened, so every View-ribbon grid/guide/snap toggle silently
				// reverted at the file boundary.
				viewProperties: viewProperties.value,
				tableStyleMap: tableStyleMap.value,
				tableStylesDefaultId: tableStylesDefaultId.value,
				tableStylesToDelete: tableStylesToDelete.value,
				outputFormat: format,
				// The Fonts panel's toggle used to move and change nothing; it now
				// decides whether the deck's embedded font data survives the save.
				embedFonts: options?.getEmbedFonts?.() ?? true,
				sharedSession: options?.isSharedSession?.(),
			}),
			{ ...options?.getSaveIntent?.(), purpose },
		);
	};

	const serialize = (
		format: PptxSaveFormat | undefined,
		purpose: DeckSavePurpose,
		draft?: InlineTextDraft | null,
	) =>
		writePresentation(
			() => handler.value,
			() =>
				options?.trackOutput
					? options.trackOutput((roomSlides) =>
							serializeDocument(format, purpose, draft, roomSlides),
						)
					: serializeDocument(format, purpose, draft),
		);

	// Never part of a deck: a save asked for while the rest still parses waits for it.
	const whenDeckLoaded = () =>
		progressive.whenLoaded() ?? presentationMacrosIdle(() => handler.value);
	const saveAs = async (format?: PptxSaveFormat): Promise<Uint8Array> => {
		await whenDeckLoaded();
		return serialize(format, 'user-file');
	};

	const getContent = (): Promise<Uint8Array> => saveAs();

	// Autosave used to call `getContent()`, so protecting a deck wrote an
	// ENCRYPTED recovery snapshot that nothing could reopen. Recovery gets its
	// own serialisation now, and the decision lives in shared.
	const getRecoverySnapshot = (draft?: InlineTextDraft | null): Promise<Uint8Array> =>
		serialize(undefined, 'recovery-snapshot', draft ?? null);

	watch(
		() => toValue(content),
		(value) => {
			if (!value) {
				return;
			}
			void load(value);
		},
		{ immediate: true },
	);

	onScopeDispose(() => {
		renderToken++;
		progressive.reset();
		revokeBlobUrls(activeBlobUrls);
		revokeBlobUrls(Array.from(mediaDataUrls.value.values()));
		disposeHandler();
	});

	return {
		adoptVersion,
		getLoadOptions,
		slides,
		templateElementsBySlideId,
		layoutOptions,
		canvasSize,
		slideSize,
		theme,
		themeColorMap,
		slideMasters,
		mediaDataUrls,
		loading,
		deckLoading: progressive.deckLoading,
		installingSlides: progressive.installing,
		whenDeckLoaded,
		progressiveDeck: progressive.current,
		fontProgress,
		error,
		isEncrypted,
		handler,
		coreProperties,
		customProperties,
		modifyVerifier,
		hasMacros,
		compatibilityWarnings,
		appProperties,
		tagCollections,
		embeddedFonts,
		signatures,
		tableStyleMap,
		tableStylesDefaultId,
		tableStylesToDelete,
		sections,
		customShows,
		modernCommentAuthors,
		commentAuthors,
		presentationProperties,
		viewProperties,
		headerFooter,
		firstSlideNumber,
		notesMaster,
		handoutMaster,
		themeOptions,
		notesCanvasSize,
		saveAs,
		getContent,
		getRecoverySnapshot,
	};
}
