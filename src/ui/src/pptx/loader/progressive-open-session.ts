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
import type { PptxElement, PptxHandler, PptxHandlerLoadOptions, PptxSlide } from 'ooxml-core/pptx';

import type { Translator } from '../i18n/translator';
import {
	createProgressiveDeckController,
	fillPendingSlides,
	pendingSlide,
	settlePendingSlides,
} from '../render/controller/progressive-deck-controller';
import type { ProgressiveDeckController } from '../render/controller/progressive-deck-controller';
import { partitionTemplateElements } from '../render/template-editing';
import { resolveTableCellImageUrls, resolveTextFillBlipUrls } from './lazy-image-resolution';
import { attachProgressiveChrome } from './progressive-chrome';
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
	slides: PptxSlide[];
	activeSlideIndex: number;
	width: number;
	height: number;
	theme: SlideProgress['theme'];
}

/**
 * Brings any list of the deck's slides up to date: the live one, or with `stored` one kept in an
 * undo snapshot, which gets copies of the new slides so that it shares nothing with the live deck.
 */
export type ProgressiveRewrite = (slides: readonly PptxSlide[], stored?: boolean) => PptxSlide[];

export interface ProgressiveOpenHost {
	/**
	 * Whether this load may open early, asked once. A viewer in a collaboration room, or one
	 * told to join it, answers no: a room must never see part of a deck.
	 */
	allowed(): boolean;
	/** Mount the editor. Its package handler stays unset until the load has finished. */
	open(opening: ProgressiveOpening): void;
	/** Apply `rewrite` to the live slides and to every undo snapshot, with no undo step. */
	fill(rewrite: ProgressiveRewrite, assets: ProgressiveAssets): void;
	/** A drag, resize or similar gesture is running: nothing is installed under it. */
	isBusy?(): boolean;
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
	/** The load ended. Unless it finished, waiting commands are dropped. */
	dispose(): void;
}

interface SessionOptions {
	handler: PptxHandler;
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
	const controller = createProgressiveDeckController(total);
	let templates: Record<string, PptxElement[]> = {};
	let mediaUrls = new Map<string, string>();
	/** Parsed, but not handed to the binding yet: `controller.arrived` holds what it shows. */
	let waiting: Array<[number, PptxSlide]> = [];
	const copies = new Map<number, PptxSlide>();
	let opened = false;
	let settled = false;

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

	return {
		async arrive({ slide, index, width, height, theme }) {
			const media = await resolveMediaUrls(handler, [slide], blobUrls);
			const url = (path: string) => handler.getImageData(path);
			let slides = await resolveImageUrls(handler, [slide]);
			slides = await resolveTableCellImageUrls(slides, url);
			slides = await resolveTextFillBlipUrls(slides, url);
			checkCurrent();
			const split = partitionTemplateElements(slides);
			const content = split.slides[0];
			if (!content) return;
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
			if (index < first) return;
			opened = true;
			const assets = takeAssets();
			host.open({
				...assets,
				controller,
				slides: fill(Array.from({ length: total }, (_, position) => pendingSlide(position))),
				activeSlideIndex: first,
				width,
				height,
				theme,
			});
			const root = options.getRoot();
			if (root) attachProgressiveChrome(root, controller, options.translate);
		},
		async settle(loaded) {
			if (!opened) return undefined;
			while (host.isBusy?.()) {
				await new Promise((resolve) => setTimeout(resolve, BUSY_POLL_MS));
				checkCurrent();
			}
			settled = true;
			const assets = takeAssets();
			return {
				controller,
				assets,
				rewrite: (slides, stored) => settlePendingSlides(slides, arrivedFor(stored), loaded),
			};
		},
		dispose() {
			// Once settled the binding owns the ending: it calls `finish()` when the deck is installed.
			if (!settled) controller.fail();
		},
	};
}
