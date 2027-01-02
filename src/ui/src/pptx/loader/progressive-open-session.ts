/**
 * Opening a long deck for editing while the rest of it parses.
 *
 * `createProgressiveSlidePreview` hands the parser's slides to one of these once a deck is long
 * enough (`PROGRESSIVE_OPEN_MIN_SLIDES`). The session resolves each slide's pictures and media,
 * opens the editor at the first slide to show with placeholders for the rest, and fills those in
 * batches. The rules it keeps are `createProgressiveDeckController`'s; the binding only installs
 * what it is given (`ProgressiveOpenHost`). Loaded with the first long deck.
 *
 * @module loader/progressive-open-session
 */
import { cloneSlide } from 'ooxml-core/pptx';
import type {
	PptxDeckSettings,
	PptxElement,
	PptxHandler,
	PptxHandlerLoadOptions,
	PptxSlide,
} from 'ooxml-core/pptx';

import type { Translator } from '../i18n/translator';
import {
	createProgressiveDeckController,
	fillPendingSlides,
	markMissingSlides,
	pendingSlide,
	settlePendingSlides,
} from '../render/controller/progressive-deck-controller';
import type { ProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import { sessionFor } from '../render/session-record';
import { partitionTemplateElements } from '../render/template-editing';
import type { IncompleteDeckCopy } from './incomplete-deck-copy';
import { resolveTableCellImageUrls, resolveTextFillBlipUrls } from './lazy-image-resolution';
import { attachProgressiveChrome } from './progressive-chrome';
import { sameSettings } from './progressive-edits';
import { progressiveRecovery } from './progressive-recovery';
import { resolveImageUrls } from './resolve-image-urls';
import { resolveMediaUrls } from './resolve-media-urls';

type SlideProgress = Parameters<NonNullable<PptxHandlerLoadOptions['onSlideLoaded']>>[0];

/** Slides the first batch after the opening waits for; later batches grow with the deck. */
const FIRST_BATCH = 8;
/** How often a finished load looks again whether a gesture it waits for has ended. */
const BUSY_POLL_MS = 50;

/** What came in since the last batch, besides the slides themselves. */
export interface ProgressiveAssets {
	/** Master and layout shapes of the new slides, by slide id. */
	templates: Record<string, PptxElement[]>;
	/** Playable media and sound URLs of the new slides, by archive path. */
	mediaUrls: ReadonlyMap<string, string>;
}

/** The deck as it opens: parsed slides in place, placeholders for the rest. */
export interface ProgressiveOpening extends ProgressiveAssets {
	controller: ProgressiveDeckController;
	/** These edits survived a refresh. The presentation is unsaved. */
	recovered?: boolean;
	slides: PptxSlide[];
	activeSlideIndex: number;
	width: number;
	height: number;
	theme: SlideProgress['theme'];
	/**
	 * The file's sections, custom shows and other deck-wide settings the user may change from now
	 * on. The binding installs them here and not again when the load finishes.
	 */
	settings: PptxDeckSettings;
}

/**
 * Brings any list of the deck's slides up to date: the live one, or with `stored` one kept in an
 * undo snapshot, which gets copies of the new slides so that it shares nothing with the live deck.
 */
export type ProgressiveRewrite = (slides: readonly PptxSlide[], stored?: boolean) => PptxSlide[];

export interface ProgressiveOpenHost {
	/**
	 * Whether this load may open early. Check again at installation: a room may have joined
	 * while the first slide's media was resolving, and must never see part of a deck.
	 */
	allowed(): boolean;
	/** Mount the editor. Its package handler stays unset until the load has finished. */
	open(opening: ProgressiveOpening): void;
	/** Apply `rewrite` to the live slides and to every undo snapshot, with no undo step. */
	fill(rewrite: ProgressiveRewrite, assets: ProgressiveAssets): void;
	/** A drag, resize or similar gesture is running: nothing is installed under it. */
	isBusy?(): boolean;
	/**
	 * Every edit made so far is what the host shows and would save. Yes without it, for a host whose
	 * state changes at once; React renders an edit later.
	 */
	isShown?(): boolean;
	/** The user has changed something in the deck that opened, or is typing in it. */
	isEdited(): boolean;
	/** The live AutoRecover policy and edit rights, before the whole-deck save gate. */
	sessionRecovery?(): boolean;
	/** The edited deck, for a copy of the slides that loaded once the load has failed. */
	copy?(): IncompleteDeckCopy;
}

/** What the finished load still has to install over an editor that is already in use. */
export interface ProgressiveResult {
	controller: ProgressiveDeckController;
	rewrite: ProgressiveRewrite;
	assets: ProgressiveAssets;
}

export interface ProgressiveOpenSession {
	/** Take the next parsed slide. */
	arrive(progress: SlideProgress): Promise<void>;
	/**
	 * After `load()` resolved: wait for a running gesture and return the last batch, or
	 * `undefined` when the editor never opened. The binding installs it together with the rest of
	 * the loaded deck, publishes the handler and then calls `controller.finish()`.
	 */
	settle(loaded: readonly PptxSlide[]): Promise<ProgressiveResult | undefined>;
	/**
	 * `load()` rejected, or what follows it did. True when the user had edited the deck: it stays
	 * open as an incomplete one, with a notice, and the binding stays in its loading state and
	 * keeps `release` for the controller to call. False: the binding empties the editor.
	 */
	keep(release: () => void): Promise<boolean>;
	/** The load ended. Unless it finished, waiting commands are dropped. */
	dispose(): void;
}

interface SessionOptions {
	handler: PptxHandler;
	source?: unknown;
	host: ProgressiveOpenHost;
	getRoot(): HTMLElement | null | undefined;
	translate: Translator;
	total: number;
	/** The slide the editor opens on. */
	first: number;
	/** Collects the Blob URLs this load creates. */
	blobUrls: string[];
	/** Throws once the load is superseded. */
	checkCurrent(): void;
}

export function createProgressiveOpenSession(options: SessionOptions): ProgressiveOpenSession {
	const { handler, host, total, first, blobUrls, checkCurrent } = options;
	let recovery: ReturnType<typeof progressiveRecovery>;
	const controller = createProgressiveDeckController(
		total,
		() => recovery?.request(),
		() => isEditingText(options.getRoot()),
		() => host.isShown?.() !== false,
	);
	let templates: Record<string, PptxElement[]> = {};
	let mediaUrls = new Map<string, string>();
	/** Parsed, but not handed to the binding yet: `controller.arrived` holds what it shows. */
	let waiting: Array<[number, PptxSlide]> = [];
	const copies = new Map<number, PptxSlide>();
	let opened = false;
	let settled = false;
	/** The deck-wide settings the binding was given, to see whether the user changed any. */
	let given: PptxDeckSettings = {};

	const takeAssets = (): ProgressiveAssets => {
		const assets = { templates, mediaUrls };
		templates = {};
		mediaUrls = new Map();
		for (const [index, slide] of waiting) controller.arrive(index, slide);
		waiting = [];
		return assets;
	};
	const arrivedFor = (stored: boolean | undefined): ReadonlyMap<number, PptxSlide> => {
		if (!stored) return controller.arrived;
		for (const [index, slide] of controller.arrived) {
			if (!copies.has(index)) copies.set(index, cloneSlide(slide));
		}
		return copies;
	};
	const fill: ProgressiveRewrite = (slides, stored) => [
		...fillPendingSlides(slides, arrivedFor(stored)),
	];

	const idle = async (): Promise<void> => {
		while (host.isBusy?.()) {
			await new Promise((resolve) => setTimeout(resolve, BUSY_POLL_MS));
			checkCurrent();
		}
	};
	const hasEdits = () =>
		Boolean(recovery?.draft) ||
		host.isEdited() ||
		isTyping(options.getRoot()) ||
		Boolean(host.copy && !sameSettings(host.copy().settings, given));

	return {
		async arrive({ slide, index, width, height, theme, outline }) {
			const media = await resolveMediaUrls(handler, [slide], blobUrls);
			const url = (path: string) => handler.getImageData(path);
			let slides = await resolveImageUrls(handler, [slide]);
			slides = await resolveTableCellImageUrls(slides, url);
			slides = await resolveTextFillBlipUrls(slides, url);
			checkCurrent();
			const split = partitionTemplateElements(slides);
			const content = split.slides[0];
			if (!content) return;
			if (!recovery?.draft?.templates[content.id])
				Object.assign(templates, split.templateElementsBySlideId);
			for (const [path, value] of media) mediaUrls.set(path, value);
			waiting.push([index, content]);
			if (opened) {
				// Every batch makes the binding compare its deck, so they grow with it.
				const enough = Math.max(FIRST_BATCH, controller.arrived.size / 2);
				if (waiting.length >= enough && !host.isBusy?.()) {
					const assets = takeAssets();
					host.fill(fill, assets);
				}
				return;
			}
			if (index < first || !host.allowed()) return;
			opened = true;
			const assets = takeAssets();
			recovery = progressiveRecovery(
				options.source,
				handler,
				host,
				controller,
				outline,
				width,
				height,
			);
			const draft = recovery?.draft;
			const pending = placeholders(total, outline);
			const initial = draft?.apply(pending) ?? pending;
			given = outline?.settings ?? {};
			host.open({
				...assets,
				controller,
				...(draft && { recovered: true, templates: { ...assets.templates, ...draft.templates } }),
				settings: draft?.settings ?? given,
				slides: fill(initial),
				activeSlideIndex: Math.min(first, initial.length - 1),
				width,
				height,
				theme,
			});
			// A binding can rebuild its chrome while installing the editor.
			const root = options.getRoot();
			recovery?.watch(root);
			if (root) {
				attachProgressiveChrome(root, controller, options.translate, async () => {
					const { saveIncompleteDeckCopy } = await import('./incomplete-deck-copy');
					const copy = host.copy?.();
					if (!copy) return;
					const picked = !copy.storage && sessionFor(options.source)?.fileName;
					return saveIncompleteDeckCopy(handler, picked ? { ...copy, sourceName: picked } : copy);
				});
			}
		},
		async settle(loaded) {
			if (!opened) return undefined;
			await idle();
			// The reader skips an absent slide part. Treat that like a parse failure here:
			// a completed edit must never turn the surviving slides into the entire file.
			const parsed = controller.arrived.size + waiting.length;
			if (parsed < total && hasEdits()) {
				throw new Error(options.translate('pptx.viewer.deckIncomplete', { loaded: parsed, total }));
			}
			// Include the last keystrokes before the normal AutoRecover timer takes over.
			recovery?.capture();
			settled = true;
			const assets = takeAssets();
			return {
				controller,
				assets,
				rewrite: (slides, stored) => settlePendingSlides(slides, arrivedFor(stored), loaded),
			};
		},
		async keep(release) {
			// Failed already: another deck has replaced this one, and the host answers for that.
			const { complete, failed } = controller.getSnapshot();
			if (!opened || complete || failed) return false;
			try {
				// A gesture that is still running ends in an edit.
				await idle();
			} catch {
				return false;
			}
			if (!hasEdits()) return false;
			const assets = takeAssets();
			controller.keep(release);
			host.fill((slides, stored) => markMissingSlides(fill(slides, stored)), assets);
			recovery?.request();
			return true;
		},
		dispose() {
			// Once settled the binding owns the ending: it calls `finish()` when the deck is installed.
			if (!settled) controller.fail();
		},
	};
}

/** A stand-in for every slide, with the ids and the section the deck gives it. */
function placeholders(total: number, outline: SlideProgress['outline']): PptxSlide[] {
	const sections = new Map<string, { sectionId: string; sectionName: string }>();
	for (const { id, name, slideIds } of outline?.settings.sections ?? []) {
		for (const slideId of slideIds) sections.set(slideId, { sectionId: id, sectionName: name });
	}
	return Array.from({ length: total }, (_, index) => {
		const ids = outline?.slides[index];
		return pendingSlide(
			index,
			ids && { sectionId: undefined, sectionName: undefined, ...ids, ...sections.get(ids.slideId) },
		);
	});
}

/**
 * Text of the deck itself is being typed: on a slide, or the speaker notes. A field of the chrome,
 * such as the Find bar's, is none of it.
 */
function isEditingText(root: HTMLElement | null | undefined): boolean {
	if (!root) return false;
	const field = root.ownerDocument.activeElement;
	return (
		root.querySelector('[data-inline-editor]') !== null ||
		(root.contains(field) &&
			(field instanceof HTMLTextAreaElement ||
				(field instanceof HTMLElement && field.isContentEditable)))
	);
}

/** Text may be waiting in a field that hands it over only when the user leaves it. */
function isTyping(root: HTMLElement | null | undefined): boolean {
	const field = root?.ownerDocument.activeElement;
	return (
		root?.contains(field ?? null) === true &&
		(field instanceof HTMLTextAreaElement ||
			field instanceof HTMLInputElement ||
			(field instanceof HTMLElement && field.isContentEditable))
	);
}
