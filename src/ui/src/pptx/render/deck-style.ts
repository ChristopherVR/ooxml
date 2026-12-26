/**
 * Design galleries applied to the deck state, and the hover preview of the same results.
 *
 * Every binding holds the same four pieces of state a Design gallery changes: the slides, the
 * master/layout elements drawn behind them, the theme and its colour map. {@link previewGalleryResult}
 * computes the state a result would produce without touching the handler, {@link commitGalleryResult}
 * writes it to the handler too, and {@link createGalleryPreviewController} shows a preview over
 * the live state and puts the original back, never recording history.
 *
 * @module render/deck-style
 */
import type {
	BackgroundStyleApplication,
	BackgroundStyleScope,
	PptxElement,
	PptxSlide,
	PptxTheme,
	PptxThemeColorScheme,
	PptxThemeFontScheme,
	PptxThemeFormatScheme,
	StyleReferenceReResolution,
} from 'ooxml-core/pptx';

import { rebaseSlides } from './collaboration-reconcile';
import type { RibbonGalleryApplyResult } from './ribbon-galleries/gallery-types';
import { queueThemeWrite } from './theme-history';
import { withColors, withFonts, withName } from './theme-updates';

/** The state a Design gallery changes. */
export interface DeckStyleState {
	slides: PptxSlide[];
	templateElementsBySlideId: Record<string, PptxElement[]>;
	theme: PptxTheme | undefined;
	themeColorMap: Record<string, string> | undefined;
}

/** Where a "selected slides" background style lands. */
export interface DeckStyleTarget {
	/** Ids of the slides the thumbnail panel has selected (the active slide when none). */
	selectedSlideIds: readonly string[];
}

/** The handler operations the Design galleries need (the `PptxHandler` has all of them). */
export interface DeckStyleHandler {
	applyTheme(
		colorScheme: PptxThemeColorScheme,
		fontScheme: PptxThemeFontScheme,
		themeName?: string,
	): Promise<void>;
	updateThemeColorScheme(colorScheme: PptxThemeColorScheme): Promise<void>;
	updateThemeFontScheme(fontScheme: PptxThemeFontScheme): Promise<void>;
	applyThemeEffectScheme(id: string): Promise<PptxThemeFormatScheme | undefined>;
	applyThemeFormatSchemeXml(fmtSchemeXml: string): Promise<PptxThemeFormatScheme | undefined>;
	reResolveThemeStyleReferences(
		slides: readonly PptxSlide[],
		templateElementsBySlideId: Readonly<Record<string, PptxElement[]>>,
		effectSchemeId?: string,
	): StyleReferenceReResolution;
	applyBackgroundStyleToSlides(
		slides: readonly PptxSlide[],
		templateElementsBySlideId: Readonly<Record<string, PptxElement[]>>,
		index: number,
		scope: BackgroundStyleScope,
	): BackgroundStyleApplication | undefined;
	commitMasterBackgroundStyle(index: number): Promise<boolean>;
}

function backgroundScope(scope: 'all' | 'selected', target: DeckStyleTarget): BackgroundStyleScope {
	return scope === 'all' ? { kind: 'all' } : { kind: 'slides', slideIds: target.selectedSlideIds };
}

/**
 * The state `result` produces from `base`, computed without changing the handler (a preview), or
 * `undefined` when the result changes nothing a preview can show (an element patch, a command).
 */
export function previewGalleryResult(
	result: RibbonGalleryApplyResult,
	base: DeckStyleState,
	handler: DeckStyleHandler | null | undefined,
	target: DeckStyleTarget,
): DeckStyleState | undefined {
	switch (result.kind) {
		case 'theme':
			return withName(
				withFonts(withColors(base, result.colorScheme), result.fontScheme),
				result.name,
			);
		case 'themeColorScheme':
			return withColors(base, result.colorScheme);
		case 'themeFontScheme':
			return withFonts(base, result.fontScheme);
		case 'themeEffects': {
			if (!handler || !result.schemeId) {
				return undefined;
			}
			const out = handler.reResolveThemeStyleReferences(
				base.slides,
				base.templateElementsBySlideId,
				result.schemeId,
			);
			return {
				...base,
				slides: out.slides,
				templateElementsBySlideId: out.templateElementsBySlideId,
			};
		}
		case 'backgroundStyle': {
			const out = handler?.applyBackgroundStyleToSlides(
				base.slides,
				base.templateElementsBySlideId,
				result.styleIndex,
				backgroundScope(result.scope, target),
			);
			return out && { ...base, ...out };
		}
		case 'sequence': {
			let state: DeckStyleState | undefined;
			for (const step of result.steps) {
				state = previewGalleryResult(step, state ?? base, handler, target) ?? state;
			}
			return state;
		}
		default:
			return undefined;
	}
}

/**
 * A Design gallery result that commits through {@link DeckStyleHost.commit}: the Themes, Colors
 * and Fonts picks, the effect and background picks and a variant's sequence of them. The commit
 * settles the hover preview first, re-resolves from the state the preview started from (a binding
 * whose last render still shows the preview would re-resolve from the previewed theme and change
 * nothing), writes only what the pick changes into the handler and records one undo step, so every
 * binding routes these through it rather than by a path of its own.
 */
export function commitsThroughDeckStyle(result: RibbonGalleryApplyResult): boolean {
	switch (result.kind) {
		case 'theme':
		case 'themeColorScheme':
		case 'themeFontScheme':
		case 'themeEffects':
		case 'backgroundStyle':
		case 'sequence':
			return true;
		default:
			return false;
	}
}

/**
 * Write `result` to the handler (the theme part, the master) and return the state it produces
 * from `base`, or `undefined` when there is nothing for the deck state to take. Theme part writes
 * go on the handler's theme write queue (`render/theme-history`), so a save asked for while one
 * runs waits for it.
 */
export async function commitGalleryResult(
	result: RibbonGalleryApplyResult,
	base: DeckStyleState,
	handler: DeckStyleHandler | null | undefined,
	target: DeckStyleTarget,
): Promise<DeckStyleState | undefined> {
	if (!handler) {
		return undefined;
	}
	switch (result.kind) {
		case 'theme': {
			await queueThemeWrite(handler, () =>
				handler.applyTheme(result.colorScheme, result.fontScheme, result.name),
			);
			return previewGalleryResult(result, base, handler, target);
		}
		case 'themeColorScheme':
			await queueThemeWrite(handler, () => handler.updateThemeColorScheme(result.colorScheme));
			return previewGalleryResult(result, base, handler, target);
		case 'themeFontScheme':
			await queueThemeWrite(handler, () => handler.updateThemeFontScheme(result.fontScheme));
			return previewGalleryResult(result, base, handler, target);
		case 'themeEffects': {
			const scheme = await queueThemeWrite(handler, async () => {
				if (result.schemeId) {
					return handler.applyThemeEffectScheme(result.schemeId);
				}
				if (result.fmtSchemeXml) {
					return handler.applyThemeFormatSchemeXml(result.fmtSchemeXml);
				}
				return undefined;
			});
			if (!scheme) {
				return undefined;
			}
			const out = handler.reResolveThemeStyleReferences(
				base.slides,
				base.templateElementsBySlideId,
			);
			return {
				...base,
				slides: out.slides,
				templateElementsBySlideId: out.templateElementsBySlideId,
				theme: { ...base.theme, formatScheme: scheme },
			};
		}
		case 'backgroundStyle': {
			const out = handler.applyBackgroundStyleToSlides(
				base.slides,
				base.templateElementsBySlideId,
				result.styleIndex,
				backgroundScope(result.scope, target),
			);
			if (!out) {
				return undefined;
			}
			if (result.scope === 'all') {
				await handler.commitMasterBackgroundStyle(result.styleIndex);
			}
			return { ...base, ...out };
		}
		case 'sequence': {
			let state: DeckStyleState | undefined;
			for (const step of result.steps) {
				state = (await commitGalleryResult(step, state ?? base, handler, target)) ?? state;
			}
			return state;
		}
		default:
			return undefined;
	}
}

/** What a binding gives the preview controller. */
export interface GalleryPreviewAdapter {
	/** The live state. */
	read(): DeckStyleState;
	/**
	 * Show `state` over the live state without recording an undo step, marking the deck dirty,
	 * autosaving or sending it to collaborators.
	 */
	show(state: DeckStyleState): void;
	/**
	 * `true` before the first `show` of a preview, `false` after the original is back. `deck` is the
	 * real deck for as long as the preview shows: a binding saves and publishes that one, and gives
	 * it what the room sends.
	 */
	hold?(on: boolean, deck?: HeldDeck): void;
}

/** The real deck behind a hover preview. */
export interface HeldDeck {
	readonly slides: PptxSlide[];
	readonly templateElementsBySlideId: Record<string, PptxElement[]>;
	/**
	 * The room changed the deck to `next`. The preview is computed again from it and shown: its own
	 * fields never mix with what a collaborator set, which would come back when it ends.
	 */
	adopt(next: Partial<Pick<DeckStyleState, 'slides' | 'templateElementsBySlideId'>>): void;
	/** End the preview: a command that finished waiting writes to the real deck. */
	end(): void;
}

export interface GalleryPreviewController {
	/**
	 * Show `state` (computed from {@link GalleryPreviewController.base}); `undefined` ends the preview.
	 * `redraw` computes it again when the room changes the deck; without it the preview then goes.
	 */
	preview(
		state: DeckStyleState | undefined,
		redraw?: (base: DeckStyleState) => DeckStyleState | undefined,
	): void;
	/** Put the original back. */
	end(): void;
	/**
	 * Stop previewing before a commit and return the state the commit starts from: the original
	 * when a preview was showing, else `undefined` (read the live state).
	 */
	settle(): DeckStyleState | undefined;
	/** The state a preview is computed from: the original while one shows, else the live state. */
	base(): DeckStyleState;
	/** The original while a preview shows (what collaboration and autosave must keep seeing). */
	held(): DeckStyleState | undefined;
	readonly active: boolean;
}

/** Show previews over the live state and restore it afterwards. */
export function createGalleryPreviewController(
	adapter: GalleryPreviewAdapter,
): GalleryPreviewController {
	let original: DeckStyleState | undefined;
	let shown: readonly PptxSlide[] = [];
	/** Every deck this preview put on screen (a binding may still read an earlier one). */
	let own = new Set<readonly PptxSlide[]>();
	let redraw: (base: DeckStyleState) => DeckStyleState | undefined = () => undefined;
	const show = (state: DeckStyleState): void => {
		shown = state.slides;
		own.add(shown);
		adapter.show(state);
		// Vue hands back a proxy of what it was given.
		own.add(adapter.read().slides);
	};
	/** The original with what else changed on screen since the preview began: those edits stay. */
	const current = (): DeckStyleState | undefined => {
		const live = original && adapter.read().slides;
		if (original && live && !own.has(live)) {
			original = { ...original, slides: rebaseSlides(shown, original.slides, live) };
			shown = live;
			own.add(live);
		}
		return original;
	};
	const held: HeldDeck = {
		get slides() {
			return (current() ?? adapter.read()).slides;
		},
		get templateElementsBySlideId() {
			return (current() ?? adapter.read()).templateElementsBySlideId;
		},
		adopt(next) {
			if (original) {
				original = { ...original, ...next };
				show(redraw(original) ?? original);
			}
		},
		end: () => controller.end(),
	};
	const controller: GalleryPreviewController = {
		preview(state, compute = () => undefined) {
			if (!state) {
				this.end();
				return;
			}
			redraw = compute;
			if (!original) {
				original = adapter.read();
				own = new Set([original.slides]);
				adapter.hold?.(true, held);
			}
			show(state);
		},
		end() {
			const restore = current();
			if (!restore) {
				return;
			}
			original = undefined;
			adapter.show(restore);
			adapter.hold?.(false);
		},
		settle() {
			const was = current();
			this.end();
			return was;
		},
		base() {
			return current() ?? adapter.read();
		},
		held() {
			return current();
		},
		get active() {
			return original !== undefined;
		},
	};
	return controller;
}

/**
 * The theme, colour map and active slide a gallery is built from. While a hover preview shows
 * these are the original deck's, not the previewed one, so the tiles stay put under the pointer
 * and a pick means what its tile showed.
 */
export function galleryDeckView(
	held: DeckStyleState | undefined,
	live: {
		theme: PptxTheme | undefined;
		themeColorMap: Record<string, string> | undefined;
		activeSlide: PptxSlide | null | undefined;
	},
): {
	theme: PptxTheme | undefined;
	themeColorMap: Record<string, string> | undefined;
	activeSlide: PptxSlide | null | undefined;
} {
	if (!held) {
		return live;
	}
	return {
		theme: held.theme,
		themeColorMap: held.themeColorMap,
		activeSlide: held.slides.find((slide) => slide.id === live.activeSlide?.id) ?? live.activeSlide,
	};
}

/**
 * For a watcher that runs after the fact (a Svelte or Angular effect) and cannot be paused
 * across a hover preview: tells an edit from the preview showing and from the original coming
 * back. `key` identifies the document (the identities of the slide and template stores).
 */
export function createPreviewEditGuard(): {
	isEdit(key: readonly unknown[], held: boolean): boolean;
} {
	let committed: readonly unknown[] | undefined;
	let base: readonly unknown[] | undefined;
	let sawHeld = false;
	const same = (a: readonly unknown[] | undefined, b: readonly unknown[] | undefined): boolean =>
		a !== undefined && b !== undefined && a.length === b.length && a.every((v, i) => v === b[i]);
	return {
		isEdit(key, held) {
			if (held) {
				if (!sawHeld) {
					sawHeld = true;
					base = committed;
				}
				return false;
			}
			if (sawHeld) {
				sawHeld = false;
				const restored = same(key, base);
				base = undefined;
				if (restored) {
					return false;
				}
			}
			committed = key;
			return true;
		},
	};
}

/** What a binding gives {@link createDeckStyleHost}; read afresh on every call. */
export interface DeckStyleHostOptions extends GalleryPreviewAdapter {
	handler(): DeckStyleHandler | null | undefined;
	selectedSlideIds(): readonly string[];
	/** Take a committed state into the binding: its state, an undo step and the dirty flag. */
	apply(state: DeckStyleState): void;
}

export interface DeckStyleHost {
	/** Show what `result` would do (hover); `null` or an unpreviewable result ends the preview. */
	preview(result: RibbonGalleryApplyResult | null): void;
	/** Put the live state back (the pointer left the tiles or the gallery closed). */
	endPreview(): void;
	/**
	 * Stop previewing before the binding commits by its own path; the state is back to what it was.
	 * Returns the state a preview started from, when one was showing.
	 */
	settle(): DeckStyleState | undefined;
	/** Commit `result`; resolves `false` when nothing could take it. */
	commit(result: RibbonGalleryApplyResult): Promise<boolean>;
	/** The original while a preview shows. */
	held(): DeckStyleState | undefined;
}

/**
 * The preview and commit halves of the Design galleries over a binding's state. `options` is
 * called on every use, so a framework that rebuilds its closures per render passes a getter.
 */
export function createDeckStyleHost(options: () => DeckStyleHostOptions): DeckStyleHost {
	const controller = createGalleryPreviewController({
		read: () => options().read(),
		show: (state) => options().show(state),
		hold: (on, deck) => options().hold?.(on, deck),
	});
	const target = (): DeckStyleTarget => ({ selectedSlideIds: options().selectedSlideIds() });
	return {
		preview(result) {
			const compute = (base: DeckStyleState): DeckStyleState | undefined =>
				result ? previewGalleryResult(result, base, options().handler(), target()) : undefined;
			controller.preview(compute(controller.base()), compute);
		},
		endPreview: () => controller.end(),
		settle: () => controller.settle(),
		held: () => controller.held(),
		async commit(result) {
			const previewed = options().read().slides;
			const base = controller.settle() ?? options().read();
			const next = await commitGalleryResult(result, base, options().handler(), target());
			if (!next) {
				return false;
			}
			// A collaborator's change that arrived while the theme part was written stays.
			const live = options().read().slides;
			const room = live === base.slides || live === previewed ? undefined : live;
			options().apply(
				room ? { ...next, slides: rebaseSlides(base.slides, next.slides, room) } : next,
			);
			return true;
		},
	};
}
