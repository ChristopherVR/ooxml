import type {
	CompatibilityWarningToast,
	DeckWebfontProgress,
	GoogleFontsOption,
	IncompleteDeckCopy,
	LiveDeckUpdate,
	ProgressiveAssets,
	ProgressiveDeckController,
	PartialLoadState,
	ProgressiveRewrite,
	PptxHostFonts,
	PptxLoadLimits,
	ReadOnlyRecommendation,
	SlideSizeEmu,
} from 'ooxml-ui/pptx';
import {
	applyImagePathPatches,
	compatibilityWarningToasts,
	createPresentationLoadResources,
	isRecoveredPresentation,
	createProgressiveSlidePreview,
	historyTheme,
	pptxLoadErrorMessage,
	prefetchDeckWebfonts,
	prepareDeckWebfonts,
	readOnlyRecommendation,
	resolveAuthoredCustomShowId,
	resolveGoogleFontsCss2Base,
	resolveInitialSlideIndex,
	resolveMediaUrls,
	resolveTableCellImageUrls,
	resolveTableStyleImageUrls,
	resolveTextFillBlipUrls,
	roomNotices,
	seedRecentColors,
} from 'ooxml-ui/pptx';
import type {
	PptxAppProperties,
	PptxElement,
	PptxCoreProperties,
	PptxCustomProperty,
	PptxEmbeddedFont,
	PptxHeaderFooter,
	PptxHandoutMaster,
	PptxModifyVerifier,
	PptxModernCommentAuthor,
	PptxNotesMaster,
	PptxSlide,
	PptxSlideMaster,
	PptxTheme,
	PptxThemeOption,
	PptxCustomShow,
	PptxData,
	PptxDeckSettings,
	PptxSection,
	PptxPresentationProperties,
	PptxTagCollection,
	PptxViewProperties,
	ParsedTableStyleMap,
	SignatureSummary,
} from 'pptx-viewer-core';
import { PptxHandler, EncryptedFileError } from 'pptx-viewer-core';
/**
 * useLoadContent: Handles loading/parsing PPTX content into viewer state.
 *
 * Extracts the heavy loading useEffect from PowerPointViewer so the
 * orchestrator stays lean.
 */
import { useCallback, useEffect, useRef } from 'react';

import { DEFAULT_CANVAS_HEIGHT, DEFAULT_CANVAS_WIDTH } from '../constants';
import { useTranslation } from '../i18n/use-translation';
import type { CanvasSize, EditorHistorySnapshot } from '../types';
import { cloneTemplateElementsBySlideId } from '../utils/clone';
import { glyphOutlineFontCache } from '../utils/glyph-outline-cache';
import { partitionTemplateElements } from '../utils/template-editing';
import { collectImagePaths, buildInitialGuides } from './load-content-helpers';
import type { EditorHistoryResult } from './useEditorHistory';
import { GOOGLE_FONTS_LINK_ID } from './useFontInjection';

/* ------------------------------------------------------------------ */
/*  Input / Output types                                              */
/* ------------------------------------------------------------------ */

export interface UseLoadContentInput {
	content: ArrayBuffer | Uint8Array | null | undefined;
	previewRoot?: React.RefObject<HTMLElement | null>;
	clearSelection: () => void;
	history: EditorHistoryResult;
	setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
	setTemplateElementsBySlideId: React.Dispatch<React.SetStateAction<Record<string, PptxElement[]>>>;
	mediaDataUrls: Map<string, string>;
	setCanvasSize: React.Dispatch<React.SetStateAction<CanvasSize>>;
	/** Seeds the EMU `p:sldSz` that a save persists (see `ViewerCoreState.slideSizeEmu`). */
	setSlideSizeEmu: React.Dispatch<React.SetStateAction<SlideSizeEmu | undefined>>;
	setHeaderFooter: React.Dispatch<React.SetStateAction<PptxHeaderFooter>>;
	setFirstSlideNumber: React.Dispatch<React.SetStateAction<number | undefined>>;
	setLayoutOptions: React.Dispatch<React.SetStateAction<Array<{ path: string; name: string }>>>;
	setSlideMasters: React.Dispatch<React.SetStateAction<PptxSlideMaster[]>>;
	setModernCommentAuthors: React.Dispatch<React.SetStateAction<PptxModernCommentAuthor[]>>;
	/** Seeds the "Recent Colors" row (`p:clrMru`) every colour picker shares. */
	setRecentColors: React.Dispatch<React.SetStateAction<string[]>>;
	setTheme: React.Dispatch<React.SetStateAction<PptxTheme | undefined>>;
	setTableStyleMap: React.Dispatch<React.SetStateAction<ParsedTableStyleMap | undefined>>;
	setTableStylesDefaultId: React.Dispatch<React.SetStateAction<string | undefined>>;
	setTableStylesToDelete: React.Dispatch<React.SetStateAction<string[]>>;
	setThemeOptions: React.Dispatch<React.SetStateAction<PptxThemeOption[]>>;
	setCustomShows: React.Dispatch<React.SetStateAction<PptxCustomShow[]>>;
	/**
	 * Seeds the running show from `p:showPr/p:custShow/@id`, so a deck authored
	 * to open into a custom show plays that subset instead of the whole deck.
	 * A later manual pick still wins: this only fires on load.
	 */
	setActiveCustomShowId: React.Dispatch<React.SetStateAction<string | null>>;
	setSections: React.Dispatch<React.SetStateAction<PptxSection[]>>;
	setPresentationProperties: React.Dispatch<React.SetStateAction<PptxPresentationProperties>>;
	setViewProperties: React.Dispatch<React.SetStateAction<PptxViewProperties | undefined>>;
	setNotesMaster: React.Dispatch<React.SetStateAction<PptxNotesMaster | undefined>>;
	setHandoutMaster: React.Dispatch<React.SetStateAction<PptxHandoutMaster | undefined>>;
	setNotesCanvasSize: React.Dispatch<React.SetStateAction<CanvasSize | undefined>>;
	setCustomProperties: React.Dispatch<React.SetStateAction<PptxCustomProperty[]>>;
	setTagCollections: React.Dispatch<React.SetStateAction<PptxTagCollection[]>>;
	setCoreProperties: React.Dispatch<React.SetStateAction<PptxCoreProperties | undefined>>;
	setAppProperties: React.Dispatch<React.SetStateAction<PptxAppProperties | undefined>>;
	setEmbeddedFonts: React.Dispatch<React.SetStateAction<PptxEmbeddedFont[]>>;
	setActiveSlideIndex: React.Dispatch<React.SetStateAction<number>>;
	setHasMacros: React.Dispatch<React.SetStateAction<boolean>>;
	/** The deck's digital signatures with their verified state; reset on every load. */
	setSignatures: React.Dispatch<React.SetStateAction<SignatureSummary | undefined>>;
	setGuides: React.Dispatch<
		React.SetStateAction<Array<{ id: string; axis: 'h' | 'v'; position: number }>>
	>;
	/** Whether the loaded deck recommends opening read-only (`p:modifyVerifier` / "Mark as Final"). */
	setReadOnlyRecommendation: React.Dispatch<React.SetStateAction<ReadOnlyRecommendation>>;
	/**
	 * The deck's raw `p:modifyVerifier`, kept alongside the recommendation
	 * above so the read-only banner's password prompt can check a candidate
	 * password against it (`checkModifyPassword`, `pptx-viewer-shared`).
	 */
	setModifyVerifier: React.Dispatch<React.SetStateAction<PptxModifyVerifier | undefined>>;
	/** Deck + slide compatibility-warning toast stack for this load. */
	setCompatToasts: React.Dispatch<React.SetStateAction<CompatibilityWarningToast[]>>;
	setLoading: React.Dispatch<React.SetStateAction<boolean>>;
	/** Webfont download progress while the load waits for the deck's fonts, `null` when not shown. */
	setFontProgress?: React.Dispatch<React.SetStateAction<DeckWebfontProgress | null>>;
	/** Host `googleFonts` prop: the load waits for the faces it serves. Read through a ref. */
	googleFonts?: GoogleFontsOption;
	/**
	 * The viewer's host fonts (`useHostFonts`), read when the deck's webfonts are prepared: the
	 * loaded deck is shown only once they are registered (bounded wait, `prepareDeckWebfonts`).
	 */
	hostFonts?: { readonly current: PptxHostFonts | null };
	setError: React.Dispatch<React.SetStateAction<string | null>>;
	setIsDirty: React.Dispatch<React.SetStateAction<boolean>>;
	setIsEncrypted: React.Dispatch<React.SetStateAction<boolean>>;
	/**
	 * Called after a parse fully applies to viewer state (setSlides & co.).
	 * Collaboration uses this to re-adopt the shared doc's slides when a local
	 * load lands mid-session and would otherwise clobber remotely-synced state.
	 */
	onContentApplied?: () => void;
	/**
	 * Called when a deck comes on screen: early, or with the whole parse. The view preferences are
	 * taken from the deck then, and a notes session starts over; the end of a load that opened
	 * early changes neither.
	 */
	onDeckShown?: () => void;
	/**
	 * Lets a long deck open for editing while the rest of it parses (`progressive-open-session` in
	 * `ooxml-ui/pptx`). Until `setDeckLoading(false)` the package handler stays `null`, so whatever
	 * needs the package waits. Left out, every deck opens whole.
	 */
	earlyOpen?:
		| {
				/** Asked once per load; a collaboration room must never see part of a deck. */
				allowed: () => boolean;
				/** A gesture or a gallery preview is running: nothing is installed under it. */
				isBusy: () => boolean;
				/** Every edit made so far has been rendered, so a save would write it. */
				isShown?: () => boolean;
				/** The user changed the deck: when its load fails it stays open. */
				isEdited: () => boolean;
				sessionRecovery?: () => boolean;
				/** What a copy of the loaded slides is written from. */
				copy: () => IncompleteDeckCopy;
				/** The load failed with this message, but the edited slides stay open. */
				incomplete: (message: string) => void;
				/** The host's `onPartialLoad`. */
				onPartialLoad?: (state: PartialLoadState) => void;
		  }
		| undefined;
	progressiveDeckRef?: React.MutableRefObject<ProgressiveDeckController | null>;
	setDeckLoading?: (loading: boolean) => void;
	/**
	 * File > Options > Trust Center > "Allow external content". Forwarded to
	 * `PptxHandler.load` as `allowExternalImages`; core defaults this to
	 * `false` (drop `http(s)://` image sources) regardless of what this flag
	 * says unless it is passed through explicitly.
	 */
	allowExternalImages?: boolean;
	/**
	 * Host `initialSlide` prop: the zero-based slide shown after each load,
	 * clamped by the shared `resolveInitialSlideIndex`. Read through a ref, so
	 * changing it never reloads the deck; it applies on the next load.
	 */
	initialSlide?: number;
	/**
	 * Host `limits` prop, passed to `PptxHandler.load`; unset keeps the core
	 * defaults. Read through a ref like `initialSlide`, so a new object never
	 * reloads the deck; it applies on the next load.
	 */
	limits?: PptxLoadLimits;
}

export interface UseLoadContentResult {
	handlerRef: React.MutableRefObject<PptxHandler | null>;
	/** The open deck goes on with a newer version of its file, whose package this is. */
	adoptVersion: (version: AdoptedPackage) => void;
}

type AdoptedPackage = Pick<LiveDeckUpdate, 'handler' | 'mediaUrls' | 'blobUrls'> & {
	fields: Pick<LiveDeckUpdate['fields'], 'embeddedFonts'>;
};

/* ------------------------------------------------------------------ */
/*  Hook                                                              */
/* ------------------------------------------------------------------ */

export function useLoadContent({
	content,
	previewRoot,
	clearSelection,
	history,
	setSlides,
	setTemplateElementsBySlideId,
	mediaDataUrls,
	setCanvasSize,
	setSlideSizeEmu,
	setHeaderFooter,
	setFirstSlideNumber,
	setLayoutOptions,
	setSlideMasters,
	setModernCommentAuthors,
	setRecentColors,
	setTheme,
	setTableStyleMap,
	setTableStylesDefaultId,
	setTableStylesToDelete,
	setThemeOptions,
	setCustomShows,
	setActiveCustomShowId,
	setSections,
	setPresentationProperties,
	setViewProperties,
	setNotesMaster,
	setHandoutMaster,
	setNotesCanvasSize,
	setCustomProperties,
	setTagCollections,
	setCoreProperties,
	setAppProperties,
	setEmbeddedFonts,
	setActiveSlideIndex,
	setHasMacros,
	setSignatures,
	setGuides,
	setReadOnlyRecommendation,
	setModifyVerifier,
	setCompatToasts,
	setLoading,
	setFontProgress,
	googleFonts,
	hostFonts,
	setError,
	setIsDirty,
	setIsEncrypted,
	onContentApplied,
	onDeckShown,
	allowExternalImages,
	initialSlide,
	limits,
	earlyOpen,
	progressiveDeckRef,
	setDeckLoading,
}: UseLoadContentInput): UseLoadContentResult {
	const handlerRef = useRef<PptxHandler | null>(null);
	const initialSlideRef = useRef(initialSlide);
	initialSlideRef.current = initialSlide;
	const limitsRef = useRef(limits);
	limitsRef.current = limits;
	const googleFontsRef = useRef(googleFonts);
	googleFontsRef.current = googleFonts;
	const hostFontsRef = useRef(hostFonts);
	hostFontsRef.current = hostFonts;
	// The load-error text for a deck over a load limit is localized.
	const { t } = useTranslation();
	const translateRef = useRef(t);
	translateRef.current = t;
	const earlyOpenRef = useRef(earlyOpen);
	earlyOpenRef.current = earlyOpen;
	const originalBufferRef = useRef<ArrayBuffer | null>(null);
	const renderTokenRef = useRef(0);
	const contentRef = useRef(content);
	contentRef.current = content;
	const adoptVersionRef = useRef<UseLoadContentResult['adoptVersion']>(() => undefined);
	/** Closes a load whose `content` went away while its deck was already open. */
	const closeLoadRef = useRef<(() => void) | undefined>(undefined);

	useEffect(() => {
		if (!content) {
			return;
		}
		closeLoadRef.current?.();
		closeLoadRef.current = undefined;
		let cancelled = false;
		const token = ++renderTokenRef.current;

		// Track Blob URLs created in this load cycle so they can be revoked
		// on unmount or when a new file is loaded.
		const handler = new PptxHandler();
		const resources = createPresentationLoadResources(handler);
		const loadBlobUrls = resources.blobUrls;
		/** Another deck comes, or nobody has touched the part that opened: nothing of it stays. */
		const dropProgressive = (): void => {
			const deck = progressiveDeckRef?.current;
			if (!progressiveDeckRef || !deck) {
				return;
			}
			progressiveDeckRef.current = null;
			const whole = deck.getSnapshot().complete;
			// A whole deck may still hold a command that waits for the user's typing to end.
			deck.drop();
			if (!whole) {
				setSlides([]);
				setTemplateElementsBySlideId({});
				clearSelection();
				setIsDirty(false);
				history.resetHistory();
			}
			setDeckLoading?.(false);
		};
		dropProgressive();

		/** Free the deck that was open and take over its media URLs. */
		const releasePrevious = (nextMediaUrls: ReadonlyMap<string, string>): void => {
			handlerRef.current?.dispose();
			handlerRef.current = null;
			for (const url of mediaDataUrls.values()) {
				if (url.startsWith('blob:')) {
					URL.revokeObjectURL(url);
				}
			}
			mediaDataUrls.clear();
			addMedia(nextMediaUrls);
		};
		const addMedia = (urls: ReadonlyMap<string, string>): void => {
			for (const [path, url] of urls) {
				mediaDataUrls.set(path, url);
			}
		};
		/** What the user may change while the slides load: installed once, when the deck opens. */
		const installSettings = (settings: PptxDeckSettings): void => {
			setHeaderFooter(settings.headerFooter ?? {});
			setRecentColors(seedRecentColors({ mruColors: settings.mruColors }));
			setCustomShows(settings.customShows ?? []);
			// "Set Up Slide Show > Custom show" is authored intent, not decoration:
			// honour `p:showPr/p:custShow/@id` so the deck opens into the show it
			// names. An id naming no surviving show falls back to the whole deck.
			setActiveCustomShowId(
				resolveAuthoredCustomShowId(settings.presentationProperties, settings.customShows) ?? null,
			);
			setSections(settings.sections ?? []);
			setPresentationProperties(settings.presentationProperties ?? {});
			setViewProperties(settings.viewProperties);
			setCustomProperties(settings.customProperties ?? []);
			setCoreProperties(settings.coreProperties);
			setAppProperties(settings.appProperties);
		};
		/** The rest of a deck but its slides, their template shapes and the view over them. */
		const installDeck = (
			parsed: Omit<PptxData, 'slides'>,
			nextTableStyleMap: PptxData['tableStyleMap'],
		): void => {
			// Keep the authored `p:sldSz` in EMU alongside the pixel canvas: the
			// pixels are what the stage renders, the EMU is what a save writes.
			setSlideSizeEmu(
				typeof parsed.widthEmu === 'number' &&
					typeof parsed.heightEmu === 'number' &&
					parsed.widthEmu > 0 &&
					parsed.heightEmu > 0
					? {
							widthEmu: parsed.widthEmu,
							heightEmu: parsed.heightEmu,
							type: parsed.slideSizeType ?? '',
						}
					: undefined,
			);
			setFirstSlideNumber(parsed.firstSlideNumber);
			setLayoutOptions(parsed.layoutOptions ?? []);
			setSlideMasters(parsed.slideMasters ?? []);
			setModernCommentAuthors(parsed.modernCommentAuthors ?? []);
			setTheme(parsed.theme);
			setTableStyleMap(nextTableStyleMap);
			setTableStylesDefaultId(parsed.tableStylesDefaultId);
			setTableStylesToDelete([]);
			setThemeOptions(parsed.themeOptions ?? []);
			setNotesMaster(parsed.notesMaster);
			setHandoutMaster(parsed.handoutMaster);
			if (
				typeof parsed.notesWidthEmu === 'number' &&
				typeof parsed.notesHeightEmu === 'number' &&
				parsed.notesWidthEmu > 0 &&
				parsed.notesHeightEmu > 0
			) {
				setNotesCanvasSize({
					width: Math.round(parsed.notesWidthEmu / 9525),
					height: Math.round(parsed.notesHeightEmu / 9525),
				});
			} else {
				setNotesCanvasSize(undefined);
			}
			setTagCollections(parsed.tags ?? []);
			setEmbeddedFonts(parsed.embeddedFonts ?? []);
			setHasMacros(parsed.hasMacros === true);
			setSignatures(parsed.signatures);
		};
		/** The slides, templates and canvas of a deck that replaces the one on screen. */
		const showDeck = (deck: {
			slides: PptxSlide[];
			templates: Record<string, PptxElement[]>;
			width: number | undefined;
			height: number | undefined;
			activeSlideIndex: number;
		}): void => {
			setSlides(deck.slides);
			setTemplateElementsBySlideId(deck.templates);
			setCanvasSize({
				width: deck.width ?? DEFAULT_CANVAS_WIDTH,
				height: deck.height ?? DEFAULT_CANVAS_HEIGHT,
			});
			setActiveSlideIndex(deck.activeSlideIndex);
			clearSelection();
			setIsDirty(false);
			history.resetHistory();
			onDeckShown?.();
		};
		/** Fill slides that arrived into the live deck and every undo state. */
		const absorb = (
			rewrite: ProgressiveRewrite,
			assets: ProgressiveAssets,
			deckParts: Partial<EditorHistorySnapshot> = {},
		): void => {
			addMedia(assets.mediaUrls);
			history.absorbArrival(
				(snapshot) => ({
					...snapshot,
					...deckParts,
					slides: rewrite(snapshot.slides, true),
					templateElementsBySlideId: {
						...snapshot.templateElementsBySlideId,
						...cloneTemplateElementsBySlideId(assets.templates),
					},
				}),
				() => {
					setSlides((current) => rewrite(current));
					setTemplateElementsBySlideId((current) => ({ ...current, ...assets.templates }));
				},
			);
		};

		const preview = createProgressiveSlidePreview({
			getRoot: () => previewRoot?.current,
			isCurrent: () => !cancelled && token === renderTokenRef.current,
			translate: translateRef.current,
			initialSlide: initialSlideRef.current,
			source: content,
			onPartialLoad: (state) => earlyOpenRef.current?.onPartialLoad?.(state),
			editor: progressiveDeckRef &&
				setDeckLoading && {
					blobUrls: loadBlobUrls,
					allowed: () => earlyOpenRef.current?.allowed() ?? false,
					isBusy: () => earlyOpenRef.current?.isBusy() ?? false,
					isShown: () => earlyOpenRef.current?.isShown?.() ?? true,
					isEdited: () => earlyOpenRef.current?.isEdited() ?? false,
					sessionRecovery: () => earlyOpenRef.current?.sessionRecovery?.() ?? false,
					copy: () => earlyOpenRef.current?.copy() ?? { slides: [], settings: {} },
					open(opening) {
						releasePrevious(opening.mediaUrls);
						const { width, height, theme } = opening;
						installDeck({ width, height, theme }, undefined);
						installSettings(opening.settings);
						setGuides([]);
						showDeck(opening);
						if (opening.recovered) {
							setIsDirty(true);
						}
						progressiveDeckRef.current = opening.controller;
						setDeckLoading(true);
						setLoading(false);
					},
					fill: absorb,
				},
		});
		// Releases this deck's embedded fonts from the glyph-outline cache.
		let releaseOutlineFonts: (() => void) | undefined;

		adoptVersionRef.current = (version) => {
			handlerRef.current = version.handler;
			addMedia(version.mediaUrls);
			loadBlobUrls.push(...version.blobUrls);
			releaseOutlineFonts?.();
			releaseOutlineFonts = glyphOutlineFontCache.registerEmbeddedFonts(
				version.fields.embeddedFonts,
			);
		};

		(async () => {
			try {
				setLoading(true);
				setFontProgress?.(null);
				setError(null);
				const buffer =
					content instanceof Uint8Array
						? content.buffer.slice(content.byteOffset, content.byteOffset + content.byteLength)
						: content;
				originalBufferRef.current = buffer instanceof ArrayBuffer ? buffer : null;

				// ── Large file warning ──────────────────────────────────────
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
					if (typeof document === 'undefined' || cancelled || token !== renderTokenRef.current) {
						return;
					}
					webfonts = prepareDeckWebfonts({
						document,
						linkId: GOOGLE_FONTS_LINK_ID,
						slides: partitionTemplateElements(deckSlides).slides,
						embeddedFonts: deckEmbeddedFonts,
						googleFontsBase: resolveGoogleFontsCss2Base(googleFontsRef.current),
						// The host `fonts`: awaited (bounded) before the deck is shown.
						hostFonts: hostFontsRef.current?.current,
						onProgress: (progress) => {
							if (!cancelled && token === renderTokenRef.current) {
								setFontProgress?.(progress);
							}
						},
					});
				};
				// Start the stylesheet for the fonts the deck declares from its bytes, before parsing even
				// reaches the slides (`prefetchDeckWebfonts`); `startWebfonts` then adds the exact one.
				if (typeof document !== 'undefined') {
					prefetchDeckWebfonts({
						document,
						linkId: GOOGLE_FONTS_LINK_ID,
						bytes: buffer as ArrayBuffer,
						googleFontsBase: resolveGoogleFontsCss2Base(googleFontsRef.current),
					});
				}
				// Trust Center > "Allow external content" (default off, matching
				// core's own SSRF/privacy-safe default): only pass `true` through
				// when the option is explicitly on.
				const parsed = await handler.load(buffer as ArrayBuffer, {
					recoveryCopy: isRecoveredPresentation(content),
					allowExternalImages,
					limits: limitsRef.current,
					onSlidesParsed: (deck) => startWebfonts([...deck.slides], [...deck.embeddedFonts]),
					editableSlides: Boolean(earlyOpenRef.current),
					onSlideLoaded: (progress) => preview.show(handler, progress),
				});
				if (cancelled || token !== renderTokenRef.current) {
					return;
				}
				// The pictures and media of a deck that is already open came with each slide.
				const loadedSlides = progressiveDeckRef?.current ? [] : parsed.slides;
				// A JSON document is imported without the slide hook.
				if (!webfonts) {
					startWebfonts(parsed.slides, parsed.embeddedFonts ?? []);
				}

				// ── Media, transition and animation sound URLs ──────────────
				const nextMediaUrls = await resolveMediaUrls(handler, loadedSlides, loadBlobUrls);

				// ── Resolve image Blob URLs (lazy-loaded pictures) ──────────
				// With eagerDecodeImages=false (default), picture elements have
				// imagePath but no imageData after parse.  Resolve them now
				// using getImageData which returns Blob URLs in browsers.
				const { paths: imagePaths, refs: imageRefs } = collectImagePaths(loadedSlides);
				let nextSlides = loadedSlides;
				if (imagePaths.size > 0) {
					// Load unique paths in parallel, then fan out to all refs
					const resolvedMap = new Map<string, string>();
					await Promise.all(
						Array.from(imagePaths).map(async (path) => {
							try {
								const url = await handler.getImageData(path);
								if (url) {
									resolvedMap.set(path, url);
								}
							} catch {
								// Non-critical: image will show as broken
							}
						}),
					);
					// The per-element-id patch map + group-recursing tree walk are the
					// shared `applyImagePathPatches` / `walkAndPatchElements`
					// (loader/element-patch-walker.ts), which every binding's
					// `useLoadContent` used to hand-roll identically.
					nextSlides = loadedSlides.map((s) => {
						const newElements = applyImagePathPatches(s.elements, resolvedMap, imageRefs);
						return newElements === s.elements ? s : { ...s, elements: newElements };
					});
				}

				// ── Resolve table cell + whole-table-STYLE image-fill Blob URLs ──
				// Same lazy-load story as picture elements above: a cell's
				// `a:tcPr/a:blipFill` (per-slide) and a `a:tcStyle/a:fill/a:blipFill`
				// on `ppt/tableStyles.xml` (presentation-level) each parse to an
				// archive path, resolved here to a displayable URL. The collect +
				// resolve + patch orchestration is the shared
				// `resolveTableCellImageUrls` / `resolveTableStyleImageUrls`
				// (loader/lazy-image-resolution.ts).
				nextSlides = await resolveTableCellImageUrls(nextSlides, (path) =>
					handler.getImageData(path),
				);
				const nextTableStyleMap = await resolveTableStyleImageUrls(parsed.tableStyleMap, (path) =>
					handler.getImageData(path),
				);
				// ── Resolve text-run picture-fill (a:rPr > a:blipFill) Blob URLs ──
				// Same lazy-load story as above: `TextStyle.textFillBlipUrl` parses
				// to an archive path, resolved here to a displayable URL.
				nextSlides = await resolveTextFillBlipUrls(nextSlides, (path) =>
					handler.getImageData(path),
				);

				// Separate the inherited master/layout (template) elements that the
				// core loader merged into `slide.elements` into their own per-slide
				// store. They get a dedicated, gated render layer and are merged back
				// at save time (buildSaveSlides) so edits to them persist.
				const partition = partitionTemplateElements(nextSlides);

				await webfonts;
				const early = await preview.settle(parsed.slides);

				// Content can change while media, pictures, table fills or fonts are resolving.
				if (cancelled || token !== renderTokenRef.current) {
					return;
				}
				resources.commit();
				if (early) {
					addMedia(early.assets.mediaUrls);
				} else {
					releasePrevious(nextMediaUrls);
				}
				handlerRef.current = handler;
				installDeck(parsed, nextTableStyleMap);
				// Synchronous, not an effect: registers this deck's embedded fonts'
				// real outlines (see glyph-outline-cache.ts) BEFORE the first render
				// that uses them. The font parser itself loads on the first envelope
				// glyph that needs it; `WarpedText` repaints when it has. Released
				// with the deck, in the cleanup below.
				releaseOutlineFonts = glyphOutlineFontCache.registerEmbeddedFonts(
					parsed.embeddedFonts ?? [],
				);
				// Whether this deck asks to be opened read-only, and the deck + slide
				// compatibility-warning toast stack: both reset wholesale on every
				// load, matching every other setter here.
				setReadOnlyRecommendation(readOnlyRecommendation(parsed));
				setModifyVerifier(parsed.modifyVerifier ?? undefined);
				setCompatToasts((shown) => [
					...roomNotices(shown),
					...compatibilityWarningToasts([
						...(parsed.warnings ?? []),
						...parsed.slides.flatMap((slide) => slide.warnings ?? []),
					]),
				]);

				const guides = buildInitialGuides(parsed.presentationGuides, parsed.slides[0]?.guides);
				if (early) {
					// The view, selection, undo steps and guides made meanwhile stay as they are.
					const theme = historyTheme(parsed.theme, parsed.slideMasters ?? []);
					absorb(early.rewrite, early.assets, {
						width: parsed.width ?? DEFAULT_CANVAS_WIDTH,
						height: parsed.height ?? DEFAULT_CANVAS_HEIGHT,
						slideMasters: parsed.slideMasters ?? [],
						auxiliaryMasters: {
							notesMaster: parsed.notesMaster,
							handoutMaster: parsed.handoutMaster,
						},
						...(theme && { theme }),
					});
					setGuides((current) => [...guides, ...current]);
					// `useViewerIntegration` runs what waited, once this is on screen.
					setDeckLoading?.(false);
				} else {
					installSettings(parsed);
					setGuides(guides);
					showDeck({
						slides: partition.slides,
						templates: partition.templateElementsBySlideId,
						width: parsed.width,
						height: parsed.height,
						activeSlideIndex: resolveInitialSlideIndex(
							initialSlideRef.current,
							parsed.slides.length,
						),
					});
				}
				onContentApplied?.();
			} catch (err) {
				// An edited deck stays open, unsaveable: its controller stays failed, `deckLoading` set.
				const kept = await preview.keep(resources.release);
				if (kept) {
					resources.commit();
					console.error('[pptx] The presentation did not finish loading:', err);
					earlyOpenRef.current?.incomplete(pptxLoadErrorMessage(err, translateRef.current));
				} else if (!cancelled && token === renderTokenRef.current) {
					dropProgressive();
					if (err instanceof EncryptedFileError) {
						setIsEncrypted(true);
					} else {
						// Log unexpected load failures to the console: `setError` only
						// surfaces the message if a UI surface renders it, and a silent
						// swallow here has previously masked real bugs (e.g. a caller
						// missing a newly-required setter) as inexplicable hangs.
						console.error('[pptx] Failed to load presentation content:', err);
						setError(pptxLoadErrorMessage(err, translateRef.current));
					}
				}
			} finally {
				preview.dispose();
				resources.releaseIfUncommitted();
				if (!cancelled && token === renderTokenRef.current) {
					setFontProgress?.(null);
					setLoading(false);
				}
			}
		})();

		const close = (): void => {
			cancelled = true;
			progressiveDeckRef?.current?.drop();
			// Revoke media Blob URLs created during this load cycle
			for (const url of loadBlobUrls) {
				URL.revokeObjectURL(url);
			}
			// The cache is module-wide: drop the fonts this deck never looked up.
			releaseOutlineFonts?.();
			// Dispose handler to free core-side Blob URLs and ZIP memory
			if (handlerRef.current) {
				handlerRef.current.dispose();
				handlerRef.current = null;
			}
		};
		return () => {
			// A host that lets go of the bytes leaves a whole deck on screen. One that is still
			// loading then finishes, rather than staying a part of a deck that nothing can save.
			const deck = progressiveDeckRef?.current?.getSnapshot();
			if (!contentRef.current && deck && !deck.complete) {
				closeLoadRef.current = close;
				return;
			}
			close();
		};
		// eslint-disable-next-line react-hooks/exhaustive-deps
	}, [content]);
	// Declared after the load effect, so it runs after its cleanup on unmount.
	useEffect(() => () => closeLoadRef.current?.(), []);

	const adoptVersion = useCallback(
		(version: AdoptedPackage) => adoptVersionRef.current(version),
		[],
	);
	return { handlerRef, adoptVersion };
}
