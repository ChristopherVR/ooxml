import {
	buildSaveSlides,
	compatibilityWarningToasts,
	createProgressiveSlidePreview,
	isRecoveredPresentation,
	describeFontEmbedding,
	partitionTemplateElements,
	pptxLoadErrorMessage,
	prefetchDeckWebfonts,
	prepareDeckWebfonts,
	readOnlyRecommendation,
	reduceReadOnlySession,
	resolveAuthoredCustomShowId,
	resolveGoogleFontsCss2Base,
	resolveInitialSlideIndex,
	signatureLoadNotice,
	signatureStatusView,
} from 'ooxml-ui/pptx';
import type {
	CollabLoadOrigin,
	IncompleteDeckCopy,
	ProgressiveAssets,
	ProgressiveDeckController,
	ProgressiveRewrite,
} from 'ooxml-ui/pptx';
import type { PptxDeckSettings, PptxEmbeddedFont, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { EncryptedFileError } from 'pptx-viewer-core';

import type { EditorController } from './editor';
import { seedDeckViewPreferences } from './editor';
import type { Translator } from './i18n';
import type { LoadedPresentation, LoadPresentationOptions, PptxViewerSource } from './load';
import { loadPresentation, resolveSourceToBuffer, revokeBlobUrls } from './load';
import type { Store, ViewerState } from './state';
import { readOnlySessionFields, readOnlySessionOf } from './state/read-only-session';
import type { PptxViewerOptions } from './types';
import { VANILLA_GOOGLE_FONTS_LINK_ID } from './webfonts';

export interface LoadingControllerDeps {
	options: PptxViewerOptions;
	store: Store<ViewerState>;
	getTranslator(): Translator;
	getRoot?: () => HTMLElement | undefined;
	getEditor(): EditorController | undefined;
	/**
	 * Called synchronously right before a successfully parsed deck is committed
	 * to the store. The store notifies subscribers synchronously, so this is the
	 * only point where a collaboration session can suppress publishing the
	 * about-to-land slides into the shared doc ahead of the adoption check in
	 * `onContentApplied` (late-joiner bootstrap protection).
	 */
	onContentApplying?: (origin: CollabLoadOrigin) => void;
	/** A collaboration session runs or is configured: a room must never see part of a deck. */
	isCollaborating?: () => boolean;
	/** Called synchronously right after a parsed deck was applied to the store. */
	onContentApplied?: (origin: CollabLoadOrigin) => void;
	/**
	 * The CSS2 base the load waits on for its webfonts (host `googleFonts`,
	 * else Trust Center > "Download fonts"), `null` when downloads are off.
	 * Read per load; omitted resolves the host `googleFonts` option alone.
	 */
	getGoogleFontsBase?: () => string | null;
	/**
	 * The viewer's host fonts (the `fonts` option), whose `ready` a load awaits (bounded) before
	 * the deck is shown. Read per load.
	 */
	getHostFonts?: () => { readonly ready: Promise<unknown> } | null | undefined;
	/** Trust Center > "Open documents in Protected View" (same lazy-read reason). */
	shouldOpenProtectedView?: () => boolean;
	/** The whole presentation has loaded. */
	onLoaded?: () => void;
	/**
	 * Apply the editable state a completed load resolves to, through the
	 * central editable gate (`PptxViewer.setEditable`), so Protected View
	 * cannot desync the store's `editable` flag from the editor controller's
	 * own mirrored one.
	 */
	setEditableForLoad?: (editable: boolean) => void;
	/** The document the viewer renders into, where the loader injects the webfont `<link>`. */
	doc?: Document;
	/** The document's name and storage, for a copy of a deck that did not finish loading. */
	getCopyTarget?: () => Pick<IncompleteDeckCopy, 'sourceName' | 'storage'>;
	/** The UI locale, for the signature load notice's wording. */
	getLocale?: () => string | undefined;
}

/** What a deck brings besides its slides; nothing but its size and theme while it still parses. */
type DeckContent = Partial<LoadedPresentation> & Pick<LoadedPresentation, 'canvasSize'>;

export interface LoadOptions {
	/**
	 * Skip Protected View for this load even if Trust Center has it on: for
	 * restoring the SAME document (AutoRecover crash recovery, Version History),
	 * not for opening one, which is what Protected View gates.
	 */
	skipProtectedView?: boolean;
}

export interface LoadingController {
	/**
	 * @param origin - `bootstrap` for the deck the host mounted the viewer with;
	 *   `user` (the default) for one opened during the session, which a
	 *   collaboration room must not silently replace.
	 */
	load(
		source: PptxViewerSource,
		origin?: CollabLoadOrigin,
		loadOptions?: LoadOptions,
	): Promise<void>;
	/** The slides to install when an edit asks for `next` (`ProgressiveDeckController`). */
	acceptSlides(current: PptxSlide[], next: PptxSlide[]): PptxSlide[];
	/**
	 * What a save waits for: the rest of a deck that opened early, `undefined` when nothing is
	 * missing. Rejects when that load fails.
	 */
	whenDeckLoaded(): Promise<void> | undefined;
	/** Dispose the current handler + Blob URLs (before replacing or on destroy). */
	releaseLoaded(): void;
	getHandler(): PptxHandler | null;
	/**
	 * Adopt a handler produced by an IN-SESSION document mutation that returns
	 * a fresh `PptxHandler` rather than patching the existing one (Slide
	 * Master view CRUD's `applyMasterViewCrudAction`, which reloads a new ZIP
	 * built from the current archive). Disposes the previous handler unless
	 * `keepPrevious` (a master command and a slide paste keep it, since the
	 * slides on screen still show its pictures); leaves Blob URLs, the load
	 * token and the deck load alone, since this is not a new document.
	 */
	setHandler(next: PptxHandler, keepPrevious?: boolean): void;
	/** Invalidate any in-flight load so it discards its result on resolution. */
	invalidate(): void;
}

/**
 * Owns the `.pptx` load lifecycle (fetch/parse, stale-load token, handler +
 * Blob URL disposal). Extracted from `PptxViewer` so the class stays under
 * the file-size budget; holds its own private mutable state rather than
 * reaching back into the viewer instance.
 */
export function createLoadingController(deps: LoadingControllerDeps): LoadingController {
	const { options, store } = deps;
	let handler: PptxHandler | null = null;
	let blobUrls: string[] = [];
	let loadToken = 0;
	/** The rules of the deck on screen, when it opened before all of it had parsed. */
	let progressive: ProgressiveDeckController | null = null;

	/** Another document replaces the one that opened early, or it failed with nothing edited. */
	function dropProgressive(): void {
		const deck = progressive;
		progressive = null;
		if (deck && !deck.getSnapshot().complete) {
			deck.drop();
			deps.getEditor()?.reset();
			store.set({ slides: [], templateElementsBySlideId: {}, currentSlide: 0 });
		}
		store.set({ deckLoading: false });
	}

	function releaseLoaded(): void {
		revokeBlobUrls(blobUrls);
		revokeBlobUrls(store.get().mediaDataUrls.values());
		blobUrls = [];
		handler?.dispose();
		handler = null;
	}

	/** What the user may change while the slides load: set once, when the deck opens. */
	function settingsFields(settings: PptxDeckSettings) {
		return {
			...seedDeckViewPreferences(store.get(), settings.viewProperties),
			sections: settings.sections ?? [],
			presentationProperties: settings.presentationProperties ?? {},
			viewProperties: settings.viewProperties,
			headerFooter: settings.headerFooter ?? {},
			coreProperties: settings.coreProperties,
			appProperties: settings.appProperties,
			customProperties: settings.customProperties ?? [],
			customShows: settings.customShows ?? [],
			// Custom-show ids belong to the document that defined them, so the
			// previous deck's active show must not survive into this one.
			//
			// `p:showPr/p:custShow/@id` is authored intent: a deck saved with
			// "Set Up Slide Show > Custom show" plays that subset. It was parsed
			// and then ignored, so the radio was decorative and an authored deck
			// played in full. Seeded per load, so a manual pick made afterwards
			// still wins for the rest of the session.
			activeCustomShowId:
				resolveAuthoredCustomShowId(
					settings.presentationProperties ?? {},
					settings.customShows ?? [],
				) ?? null,
		};
	}

	/** The other store fields a loaded deck sets, but for its slides, their media and the view on them. */
	function deckFields(loaded: DeckContent) {
		// `p:modifyVerifier` (a password-protected deck) or `docProps/custom.xml`
		// "Mark as Final" both ask to open read-only, independent of Trust
		// Center's Protected View above (which only gates a freshly opened file,
		// not host bootstrap content). The lock is part of the viewer's
		// effective editable state until "Edit anyway" lifts it, so it never
		// overrides what the host asked for.
		const recommendation = readOnlyRecommendation({
			modifyVerifier: loaded.modifyVerifier,
			customProperties: loaded.customProperties,
		});
		// A signed deck opens with a notice of its signature state on top of the stack.
		const signatureNotice = signatureLoadNotice(
			signatureStatusView(loaded.signatures, deps.getLocale?.()),
		);
		const compatToasts = [
			...(signatureNotice ? [signatureNotice] : []),
			...compatibilityWarningToasts([
				...(loaded.warnings ?? []),
				...(loaded.slides ?? []).flatMap((slide) => slide.warnings ?? []),
			]),
		];
		return {
			readOnlyRecommendation: recommendation.kind === null ? null : recommendation,
			modifyVerifier: loaded.modifyVerifier ?? undefined,
			compatToasts,
			firstSlideNumber: loaded.firstSlideNumber,
			modernCommentAuthors: loaded.modernCommentAuthors ?? [],
			commentAuthors: loaded.commentAuthors ?? [],
			embeddedFonts: loaded.embeddedFonts ?? [],
			// The File > Fonts toggle describes what save would write for THIS
			// deck, so it is reseeded per load: on when the deck carries embedded
			// fonts (save keeps them), off when there is nothing to keep.
			embedFonts: describeFontEmbedding((loaded.embeddedFonts ?? []).map((font) => font.name))
				.initialEnabled,
			signatures: loaded.signatures,
			isPasswordProtected: loaded.isPasswordProtected ?? false,
			slideMasters: loaded.slideMasters ?? [],
			themeOptions: loaded.themeOptions ?? [],
			notesMaster: loaded.notesMaster,
			notesCanvasSize: loaded.notesCanvasSize,
			handoutMaster: loaded.handoutMaster,
			hasMacros: loaded.hasMacros ?? false,
			handoutSlidesPerPage: loaded.handoutMaster?.slidesPerPage ?? 4,
			canvasSize: loaded.canvasSize,
			// The EMU `p:sldSz`, which is the only form a save can persist.
			slideSize: loaded.slideSize,
			colorScheme: loaded.colorScheme,
			fontScheme: loaded.fontScheme,
			formatScheme: loaded.formatScheme,
			themeName: loaded.themeName,
			tagCollections: loaded.tagCollections ?? [],
			tableStyleMap: loaded.tableStyleMap,
			tableStylesDefaultId: loaded.tableStylesDefaultId,
			tableStylesToDelete: [],
		};
	}

	/** Show a deck that replaces the one on screen. */
	function install(
		loaded: DeckContent,
		view: Pick<
			ViewerState,
			'slides' | 'templateElementsBySlideId' | 'mediaDataUrls' | 'currentSlide'
		> &
			Partial<ViewerState>,
		origin: CollabLoadOrigin,
		loadOptions: LoadOptions | undefined,
	): void {
		deps.onContentApplying?.(origin);
		// Trust Center > "Open documents in Protected View": a freshly-opened
		// deck (not the host's own bootstrap content, and not a same-document
		// restore) starts read-only until "Enable Editing" is clicked, but only
		// when the host permits editing at all - there is nothing to protect on
		// a viewer already locked to read-only by `options.editable: false`.
		const protectedView =
			origin === 'user' &&
			!loadOptions?.skipProtectedView &&
			options.editable === true &&
			(deps.shouldOpenProtectedView?.() ?? false);
		// A new deck starts a new session; a password check still running is dropped.
		const readOnlySession = readOnlySessionFields(
			reduceReadOnlySession(readOnlySessionOf(store.get()), { type: 'reset' }),
		);
		store.set({
			...deckFields(loaded),
			...settingsFields(loaded),
			...readOnlySession,
			protectedView,
			// A new presentation asks again, as PowerPoint does.
			externalContentEnabled: false,
			externalContentBarClosed: false,
			masterViewTab: 'slides',
			masterViewTarget: null,
			loading: false,
			deckLoad: store.get().deckLoad + 1,
			fontProgress: null,
			...view,
		});
		// Goes through the central editable gate (store flag + the editor
		// controller's own mirrored flag), not a bare store patch, so
		// interaction gating and the store agree on whether editing is live.
		deps.setEditableForLoad?.(protectedView ? false : options.editable === true);
		deps.onContentApplied?.(origin);
	}

	/** Slides of a deck that opened early arrived; `parts` once the load finished. */
	function absorb(
		rewrite: ProgressiveRewrite,
		assets: ProgressiveAssets,
		parts?: ReturnType<typeof deckFields> & Partial<ViewerState>,
	): void {
		if (assets.mediaUrls.size > 0) {
			store.set({ mediaDataUrls: new Map([...store.get().mediaDataUrls, ...assets.mediaUrls]) });
		}
		deps.getEditor()?.absorbArrival(rewrite, assets, parts);
	}

	async function load(
		source: PptxViewerSource,
		origin: CollabLoadOrigin = 'user',
		loadOptions?: LoadOptions,
	): Promise<void> {
		const token = ++loadToken;
		dropProgressive();
		const loadBlobUrls: string[] = [];
		const earlyLoad: NonNullable<LoadPresentationOptions['early']> = {
			blobUrls: loadBlobUrls,
			opened: () => progressive !== null,
		};
		const preview = createProgressiveSlidePreview({
			getRoot: () => deps.getRoot?.(),
			isCurrent: () => token === loadToken,
			translate: deps.getTranslator(),
			initialSlide: options.initialSlide,
			source,
			onPartialLoad: (state) => options.onPartialLoad?.(state),
			editor: {
				blobUrls: loadBlobUrls,
				allowed: () => Boolean(deps.getEditor()) && !deps.isCollaborating?.(),
				isBusy: () =>
					store.get().interactionActive ||
					store.get().deckStyleHeld ||
					(deps.getEditor()?.hasActivePointerInteraction() ?? false),
				isEdited: () => store.get().dirty,
				copy: () => {
					const state = store.get();
					return {
						slides: buildSaveSlides(state.slides, state.templateElementsBySlideId),
						settings: state,
						intent: {
							password: state.presentationPassword,
							passwordProtected: state.presentationPassword !== null,
						},
						...deps.getCopyTarget?.(),
					};
				},
				open(opening) {
					releaseLoaded();
					blobUrls = loadBlobUrls;
					progressive = opening.controller;
					install(
						{
							...opening.settings,
							canvasSize: { width: opening.width, height: opening.height },
							colorScheme: opening.theme?.colorScheme,
							fontScheme: opening.theme?.fontScheme,
							formatScheme: opening.theme?.formatScheme,
							themeName: opening.theme?.name,
						},
						{
							slides: opening.slides,
							templateElementsBySlideId: opening.templates,
							mediaDataUrls: new Map(opening.mediaUrls),
							currentSlide: opening.activeSlideIndex,
							deckLoading: true,
						},
						origin,
						loadOptions,
					);
				},
				fill: absorb,
			},
		});
		deps.getEditor()?.reset();
		store.set({ loading: true, fontProgress: null, error: null });
		try {
			const buffer = await resolveSourceToBuffer(source);
			// ── The deck's Google Fonts webfonts ─────
			// Started as soon as core has parsed the slides (`onSlidesParsed`), so the
			// download runs while the rest of the deck loads and media resolves;
			// awaited before the deck is shown, which it holds back only briefly (see
			// deck-webfont-readiness.ts). Nothing after that point changes slide text,
			// so these slides name the same faces (and stylesheet) as the committed ones.
			const doc = deps.doc ?? (typeof document === 'undefined' ? undefined : document);
			let webfonts: Promise<unknown> | undefined;
			const startWebfonts = (
				slides: readonly PptxSlide[],
				embeddedFonts: readonly PptxEmbeddedFont[],
			): void => {
				if (token !== loadToken || !doc) {
					return;
				}
				webfonts = prepareDeckWebfonts({
					document: doc,
					linkId: VANILLA_GOOGLE_FONTS_LINK_ID,
					slides: partitionTemplateElements([...slides]).slides,
					embeddedFonts,
					// `null` means off, so no `??` fallback here.
					googleFontsBase: deps.getGoogleFontsBase
						? deps.getGoogleFontsBase()
						: resolveGoogleFontsCss2Base(options.googleFonts),
					hostFonts: deps.getHostFonts?.(),
					onProgress: (progress) => {
						if (token === loadToken) {
							store.set({ fontProgress: progress });
						}
					},
				});
			};
			// Start the stylesheet for the fonts the deck declares from its bytes, before parsing even
			// reaches the slides (`prefetchDeckWebfonts`); `startWebfonts` then adds the exact one.
			if (doc) {
				prefetchDeckWebfonts({
					document: doc,
					linkId: VANILLA_GOOGLE_FONTS_LINK_ID,
					bytes: buffer,
					googleFontsBase: deps.getGoogleFontsBase
						? deps.getGoogleFontsBase()
						: resolveGoogleFontsCss2Base(options.googleFonts),
				});
			}
			// The model keeps the deck's linked addresses; the stage decides per viewer what is
			// fetched (`linkedContent`), so Enable Content only redraws.
			const loaded = await loadPresentation(buffer, {
				recoveryCopy: isRecoveredPresentation(source),
				allowExternalImages: true,
				limits: options.limits,
				onSlidesParsed: ({ slides, embeddedFonts }) => startWebfonts(slides, embeddedFonts),
				early: earlyLoad,
				onSlideLoaded: preview.show,
			});
			// A JSON document is imported without the slide hook.
			if (!webfonts) {
				startWebfonts(loaded.slides, loaded.embeddedFonts);
			}
			const partition = partitionTemplateElements(loaded.slides);
			await webfonts;
			if (token !== loadToken) {
				revokeBlobUrls(loaded.blobUrls);
				loaded.handler.dispose();
				return;
			}
			const early = await preview.settle(loaded.slides).catch((error: unknown) => {
				// Superseded while it waited for a gesture.
				loaded.handler.dispose();
				throw error;
			});
			if (token !== loadToken) {
				revokeBlobUrls(loaded.blobUrls);
				loaded.handler.dispose();
				return;
			}
			if (early) {
				handler = loaded.handler;
				// The view, selection and undo steps made meanwhile stay as they are.
				absorb(early.rewrite, early.assets, { ...deckFields(loaded), deckLoading: false });
				early.controller.finish();
			} else {
				releaseLoaded();
				handler = loaded.handler;
				blobUrls = loaded.blobUrls;
				install(
					loaded,
					{
						slides: partition.slides,
						templateElementsBySlideId: partition.templateElementsBySlideId,
						mediaDataUrls: loaded.mediaDataUrls,
						currentSlide: resolveInitialSlideIndex(options.initialSlide, partition.slides.length),
					},
					origin,
					loadOptions,
				);
			}
			deps.onLoaded?.();
			options.onLoad?.({
				slideCount: store.get().slides.length,
				canvasSize: loaded.canvasSize,
			});
		} catch (error) {
			const release = (): void => earlyLoad.handler?.dispose();
			// An edited deck stays open, unsaveable: `deckLoading` stays set and its controller failed.
			const kept = await preview.keep(release);
			if (!kept) {
				release();
				if (token !== loadToken) {
					return;
				}
				dropProgressive();
			}
			const t = deps.getTranslator();
			const message =
				error instanceof EncryptedFileError
					? t('pptx.security.currentlyProtected')
					: pptxLoadErrorMessage(error, t);
			store.set({ loading: false, fontProgress: null, ...(!kept && { error: message }) });
			options.onError?.(message, error);
		} finally {
			preview.dispose();
		}
	}

	return {
		load,
		releaseLoaded,
		getHandler: () => handler,
		acceptSlides: (current, next) => progressive?.acceptSlides(current, next) ?? next,
		whenDeckLoaded: () =>
			!progressive || progressive.getSnapshot().complete
				? undefined
				: progressive.whenComplete(() => undefined),
		setHandler: (next, keepPrevious = false) => {
			if (!keepPrevious) {
				handler?.dispose();
			}
			handler = next;
		},
		invalidate: () => {
			loadToken++;
			progressive?.drop();
		},
	};
}
