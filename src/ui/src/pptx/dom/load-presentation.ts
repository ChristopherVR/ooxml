import type {
	ParsedTableStyleMap,
	PptxAppProperties,
	PptxCommentAuthor,
	PptxCompatibilityWarning,
	PptxCoreProperties,
	PptxCustomProperty,
	PptxCustomShow,
	PptxEmbeddedFont,
	PptxHandlerLoadOptions,
	PptxHandoutMaster,
	PptxHeaderFooter,
	PptxLoadLimits,
	PptxModernCommentAuthor,
	PptxModifyVerifier,
	PptxNotesMaster,
	PptxPresentationProperties,
	PptxSection,
	PptxSlide,
	PptxSlideMaster,
	PptxTagCollection,
	PptxThemeColorScheme,
	PptxThemeFontScheme,
	PptxThemeFormatScheme,
	PptxThemeOption,
	PptxViewProperties,
	SignatureSummary,
} from 'ooxml-core/pptx';
import { PptxHandler } from 'ooxml-core/pptx';
import type { CanvasSize, SlideSizeEmu } from '../index';
import { resolveImageUrls } from '../loader/resolve-image-urls';
import { deckHasPptxCharts, loadPptxChartEngine } from './chart-engine';
import {
	DEFAULT_CANVAS_HEIGHT,
	DEFAULT_CANVAS_WIDTH,
	resolveMediaUrls,
	resolveTableCellImageUrls,
	resolveTableStyleImageUrls,
	resolveTextFillBlipUrls,
} from '../index';

export { resolveMediaUrls } from '../index';

/**
 * The vanilla load pipeline: parse a `.pptx` buffer with `pptx-viewer-core`'s
 * `PptxHandler` and resolve all media / picture URLs, exactly like the Vue
 * binding's `useLoadContent` (minus the framework reactivity). Chart data
 * enrichment happens inside `PptxHandler.load` (core's slide loader calls
 * `enrichChartData` for every chart), so loaded chart elements arrive
 * render-ready here too.
 */
export interface LoadedPresentation {
	/** The live handler (owns the archive; caller must `dispose()` it). */
	handler: PptxHandler;
	/** Parsed slides with image/media URLs patched in (as parsed when the deck opened early). */
	slides: PptxSlide[];
	/** Parsed presentation sections. */
	sections: PptxSection[];
	presentationProperties: PptxPresentationProperties;
	/**
	 * View properties (`ppt/viewProps.xml`, `p:viewPr`): grid spacing, snap /
	 * guide toggles, last view, splitter state, etc. `gridSpacing` lives here,
	 * NOT on `presentationProperties` -- `p:gridSpacing` is a child of
	 * `p:viewPr`, and a real PowerPoint file never populates it under
	 * `p:presentationPr`.
	 */
	viewProperties?: PptxViewProperties;
	headerFooter: PptxHeaderFooter;
	firstSlideNumber?: number | undefined;
	coreProperties?: PptxCoreProperties;
	appProperties?: PptxAppProperties;
	customProperties: PptxCustomProperty[];
	customShows: PptxCustomShow[];
	/** Office 2021 (p188) comment authors, for the `@`-mention typeahead. */
	modernCommentAuthors: PptxModernCommentAuthor[];
	/** Legacy `ppt/commentAuthors.xml` authors, mapped into the typeahead too. */
	commentAuthors: PptxCommentAuthor[];
	embeddedFonts: PptxEmbeddedFont[];
	/**
	 * The verified state of the deck's digital signatures, absent when it carries none. Show the
	 * deck as signed only through `signatureStatusView` (render), never from the parts alone.
	 */
	signatures: SignatureSummary | undefined;
	isPasswordProtected: boolean;
	/** Slide canvas size in CSS px. */
	canvasSize: CanvasSize;
	/**
	 * `p:sldSz` verbatim, in EMU. Kept even when it matches no preset so a save
	 * re-emits the authored dimensions rather than a lossy pixel round-trip.
	 */
	slideSize?: SlideSizeEmu;
	/** Archive-path to displayable URL map for media + poster frames. */
	mediaDataUrls: Map<string, string>;
	/** Presentation theme colours used by scheme-based rendering. */
	colorScheme?: PptxThemeColorScheme;
	/** Presentation theme fonts used by table-style font resolution. */
	fontScheme?: PptxThemeFontScheme;
	/** Presentation theme format scheme, for table styles' theme fill and line references. */
	formatScheme?: PptxThemeFormatScheme;
	/** The theme part's name, seeding the inspector's THEME EDITOR card. */
	themeName?: string;
	/** Tag collections from `ppt/tags/*.xml` (inspector TAGS card). */
	tagCollections: PptxTagCollection[];
	/** Parsed presentation table styles keyed by style id. */
	tableStyleMap?: ParsedTableStyleMap;
	/** `ppt/tableStyles.xml`'s `<a:tblStyleLst @def>` default style GUID. */
	tableStylesDefaultId?: string;
	slideMasters: PptxSlideMaster[];
	/** Theme parts discovered in the package (inspector THEME card). */
	themeOptions: PptxThemeOption[];
	notesMaster?: PptxNotesMaster;
	handoutMaster?: PptxHandoutMaster;
	hasMacros: boolean;
	notesCanvasSize?: CanvasSize;
	/** Blob URLs created during the load; revoke them when replacing/destroying. */
	blobUrls: string[];
	/**
	 * Write-protection verifier from `p:modifyVerifier` (`presentation.xml`).
	 * Feeds `readOnlyRecommendation`: its presence means editing requires a
	 * password this viewer never asks for.
	 */
	modifyVerifier?: PptxModifyVerifier;
	/**
	 * Deck-level compatibility warnings (`data.warnings`, distinct from each
	 * slide's own `warnings`): unmodelled markup, lossy save fallbacks, etc.
	 * reported by core's `PptxCompatibilityService`. Feeds
	 * `compatibilityWarningToasts` alongside every slide's `warnings`.
	 */
	warnings: PptxCompatibilityWarning[];
}

export interface LoadPresentationOptions {
	/** Preserve the source separately on recovery. */
	recoveryCopy?: boolean;
	/** Bound the expanded archive for embedded viewers. */
	maxUncompressedBytes?: number;
	/**
	 * The host `limits` option, passed to `PptxHandler.load` as is: unset keeps
	 * the core defaults. A deck over a limit rejects with a load-limit error
	 * (see `pptxLoadErrorMessage`).
	 */
	limits?: PptxLoadLimits;
	/**
	 * Trust Center > "Allow external content" (default false, matching core's
	 * own SSRF/privacy-safe default). When false, `PptxHandler.getImageData`
	 * silently drops `http(s)://` image references instead of fetching them.
	 */
	allowExternalImages?: boolean;
	/**
	 * Called as soon as core has parsed the slides (`PptxHandlerLoadOptions.onSlidesParsed`),
	 * before the rest of the deck loads and its media and pictures resolve, so a
	 * host can start work that needs only the slides (the deck's webfont
	 * download, `prepareDeckWebfonts`) while they do.
	 */
	onSlidesParsed?: PptxHandlerLoadOptions['onSlidesParsed'];
	/**
	 * Let a long deck open for editing while the rest of it parses: `blobUrls` collects the URLs,
	 * and once `opened` says so the pictures and media are left to the slides that arrived. When a
	 * load fails after that, `handler` and the URLs are the caller's to keep or to free.
	 */
	early?: { blobUrls: string[]; opened(): boolean; handler?: PptxHandler } | undefined;
	/** Paint read-only previews using the same archive that will back the editor. */
	onSlideLoaded?: (
		handler: PptxHandler,
		progress: Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0],
	) => void | Promise<void>;
}

export async function loadPresentation(
	buffer: ArrayBuffer,
	options?: LoadPresentationOptions,
): Promise<LoadedPresentation> {
	const handler = new PptxHandler();
	const early = options?.early;
	if (early) early.handler = handler;
	const blobUrls = early?.blobUrls ?? [];
	const onSlideLoaded = options?.onSlideLoaded;
	let earlyMedia:
		| {
				slides: readonly PptxSlide[];
				urls: Promise<Map<string, string>>;
		  }
		| undefined;
	try {
		const parsed = await handler.load(buffer, {
			recoveryCopy: options?.recoveryCopy,
			allowExternalImages: options?.allowExternalImages,
			maxUncompressedBytes: options?.maxUncompressedBytes,
			limits: options?.limits,
			onSlidesParsed: (progress) => {
				options?.onSlidesParsed?.(progress);
				if (early?.opened()) return;
				// Embedded media can inflate while the handler finishes the rest of the deck.
				const urls = resolveMediaUrls(handler, progress.slides, blobUrls);
				void urls.catch(() => undefined);
				earlyMedia = { slides: progress.slides, urls };
			},
			editableSlides: Boolean(early),
			...(onSlideLoaded && { onSlideLoaded: (progress) => onSlideLoaded(handler, progress) }),
		});

		const getImageData = (path: string): Promise<string | undefined> => handler.getImageData(path);
		if (earlyMedia && earlyMedia.slides !== parsed.slides) {
			// Portable JSON loads a blank archive first, then replaces its slides with the imported ones.
			await earlyMedia.urls.catch(() => undefined);
			revokeBlobUrls(blobUrls);
			blobUrls.length = 0;
		}
		const loadedSlides = early?.opened() ? [] : parsed.slides;
		const mediaDataUrls = await (earlyMedia?.slides === parsed.slides
			? earlyMedia.urls
			: resolveMediaUrls(handler, loadedSlides, blobUrls));
		const imageResolvedSlides = await resolveImageUrls(handler, loadedSlides);
		const tableCellResolvedSlides = await resolveTableCellImageUrls(
			imageResolvedSlides,
			getImageData,
		);
		const tableStyleMap = await resolveTableStyleImageUrls(parsed.tableStyleMap, getImageData);
		const resolved = await resolveTextFillBlipUrls(tableCellResolvedSlides, getImageData);
		const slides = early?.opened() ? parsed.slides : resolved;
		// A deck with charts draws them on its first paint (`chart-engine.ts`).
		if (deckHasPptxCharts(slides)) await loadPptxChartEngine().catch(() => undefined);

		return {
			handler,
			slides,
			sections: parsed.sections ?? [],
			presentationProperties: parsed.presentationProperties ?? {},
			viewProperties: parsed.viewProperties,
			headerFooter: parsed.headerFooter ?? {},
			firstSlideNumber: parsed.firstSlideNumber,
			coreProperties: parsed.coreProperties,
			appProperties: parsed.appProperties,
			customProperties: parsed.customProperties ?? [],
			customShows: parsed.customShows ?? [],
			modernCommentAuthors: parsed.modernCommentAuthors ?? [],
			commentAuthors: parsed.commentAuthors ?? [],
			embeddedFonts: parsed.embeddedFonts ?? [],
			signatures: parsed.signatures,
			isPasswordProtected: parsed.isPasswordProtected ?? false,
			canvasSize: {
				width: parsed.width ?? DEFAULT_CANVAS_WIDTH,
				height: parsed.height ?? DEFAULT_CANVAS_HEIGHT,
			},
			mediaDataUrls,
			colorScheme: parsed.theme?.colorScheme,
			fontScheme: parsed.theme?.fontScheme,
			formatScheme: parsed.theme?.formatScheme,
			themeName: parsed.theme?.name,
			tagCollections: parsed.tags ?? [],
			tableStyleMap,
			tableStylesDefaultId: parsed.tableStylesDefaultId,
			slideMasters: parsed.slideMasters ?? [],
			themeOptions: parsed.themeOptions ?? [],
			notesMaster: parsed.notesMaster,
			handoutMaster: parsed.handoutMaster,
			hasMacros: parsed.hasMacros ?? false,
			modifyVerifier: parsed.modifyVerifier,
			warnings: parsed.warnings ?? [],
			slideSize:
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
			notesCanvasSize:
				typeof parsed.notesWidthEmu === 'number' &&
				typeof parsed.notesHeightEmu === 'number' &&
				parsed.notesWidthEmu > 0 &&
				parsed.notesHeightEmu > 0
					? {
							width: Math.round(parsed.notesWidthEmu / 9525),
							height: Math.round(parsed.notesHeightEmu / 9525),
						}
					: undefined,
			blobUrls,
		};
	} catch (error) {
		if (early?.opened()) throw error;
		// On a late load failure, release every URL made by media work that was already in flight.
		await earlyMedia?.urls.catch(() => undefined);
		revokeBlobUrls(blobUrls);
		handler.dispose();
		throw error;
	}
}

/** Revoke every `blob:` URL in the list (safe for data: URLs, which are skipped). */
export function revokeBlobUrls(urls: Iterable<string>): void {
	for (const url of urls) {
		if (url.startsWith('blob:')) {
			URL.revokeObjectURL(url);
		}
	}
}
