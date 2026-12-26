/**
 * Keep Slides Updated around a slide show, the same in every binding: what the running show tells
 * the live changes, and what the controls of the setting read and do. `show-updates` decides when a
 * version may be shown; `live-document-controller` creates one of these.
 *
 * The controls are elements: the box on the Slide Show tab and in Set Up Slide Show, and the
 * buttons of the slide show toolbar and Presenter View. They find the viewer they are in with
 * {@link watchLiveShow}, so no binding passes them anything.
 *
 * @module render/controller/live-show
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { ViewerOptionsStore } from '../options/viewer-options-store';
import { showUpdateNotice, type LiveSlideShow } from '../show-updates';

/** The slides around a version that is shown during a slide show. */
export interface ShowDeckChange {
	readonly before: readonly PptxSlide[];
	readonly now: readonly PptxSlide[];
	/**
	 * Where the show goes on when it was at `index`: at the same slide, or at the next one it would
	 * have shown when that is gone.
	 */
	slideAt(index: number): number;
	/** Where the slide at `index` is now; undefined when it is gone. */
	place(index: number): number | undefined;
}

/** A slide show that runs in the viewer, as the binding has it. */
export interface RunningShow {
	/** What the slide on screen is drawn in. */
	stage(): Element | null;
	/** The `id` of the slide on screen; undefined on the black slide at the end. */
	slideId(): string | undefined;
	/**
	 * The slides this show runs through, in its order: a custom show, a range or all that are not
	 * hidden. Without it, all of them.
	 */
	order?(): readonly number[];
	/** Ends the show as its own End button does. */
	end?(): void;
	/** The show is over and only asks what becomes of its ink. */
	isOver?(): boolean;
	/** Something moves that is no CSS animation, or a stroke is being drawn. */
	isMoving?(): boolean;
	/**
	 * Called right before the slides change, in the same task: hand the deck to the audience window,
	 * move the ink, and go on at `change.slideAt(index)`.
	 */
	changing(change: ShowDeckChange): void;
}

/** What the controls of Keep Slides Updated show, in the language of the viewer. */
export interface LiveShowView {
	readonly label: string;
	/** What the setting does, or why it cannot be changed. */
	readonly hint: string;
	readonly isChecked: boolean;
	readonly isEnabled: boolean;
	/** A newer version waits. Without `update`, only the end of the show can bring it. */
	readonly notice?: { readonly text: string; readonly update?: string } | undefined;
}

export interface LiveShowSource {
	view(): LiveShowView;
	setKeepUpdated(isKept: boolean): void;
	/** Shows the version that waits, as soon as nothing moves. */
	updateShow(): void;
}

type Options = Pick<ViewerOptionsStore, 'getOptions' | 'setValue' | 'isLocked' | 'subscribe'>;

export interface LiveShowDeps {
	root(): Element | null;
	options(): Options | undefined;
	translate(key: string): string;
	/** The live changes of the open presentation, and whether a room owns the slides. */
	state(): {
		readonly isShared: boolean;
		readonly status?: { readonly state: string; readonly waiting: boolean } | undefined;
		readonly canUpdateShow?: boolean | undefined;
	};
	updateShow(): void;
}

export interface LiveShow extends LiveShowSource {
	/** The show for the live changes; undefined while none runs. */
	running(): LiveSlideShow | undefined;
	/** The show itself, as the binding has it. */
	current(): RunningShow | undefined;
	start(show: RunningShow): () => void;
	/**
	 * Tells the running show that `now` is about to take the place of `before`, and gives the
	 * `slideAt` that all of the viewer goes on with.
	 */
	changing(change: Omit<ShowDeckChange, 'place'>): ShowDeckChange['slideAt'];
	/** Anything it reads may have changed: the controls look again. */
	changed(): void;
	/** The viewer is gone, until {@link changed} is called again. */
	stop(): void;
}

const GROUP = 'advanced';
const SETTING = 'slideShowKeepUpdated';

interface Entry extends LiveShowSource {
	contains(node: Node): boolean;
}
const viewers = new Set<Entry>();
const watchers = new Set<() => void>();
const tellWatchers = (): void => [...watchers].forEach((look) => look());

const parentOf = (node: Node): Node | null =>
	node.parentNode ?? (node instanceof ShadowRoot ? node.host : null);
function isWithin(root: Element | null | undefined, node: Node | null): boolean {
	for (let at = node; root && at; at = parentOf(at)) if (at === root) return true;
	return false;
}

/**
 * Keeps `show` up to date with the viewer that `element` is in, until the returned function is
 * called. An element outside of every viewer, as in a dialog at the end of the page, belongs to the
 * viewer when there is only one.
 */
export function watchLiveShow(
	element: Element,
	show: (source: LiveShowSource | undefined) => void,
): () => void {
	const look = (): void => {
		const own = [...viewers].find((viewer) => viewer.contains(element));
		show(own ?? (viewers.size === 1 ? [...viewers][0] : undefined));
	};
	watchers.add(look);
	look();
	return () => void watchers.delete(look);
}

/** Whether no effect or transition of the slide runs. One that never ends does not count. */
export function isStageAtRest(stage: Element | null): boolean {
	const page = stage?.ownerDocument;
	if (typeof page?.getAnimations !== 'function') return true;
	return !page.getAnimations().some((animation) => {
		// The chrome around a slide fades with CSS transitions; a slide never uses one.
		if (animation.playState !== 'running' || 'transitionProperty' in animation) return false;
		const effect = animation.effect as KeyframeEffect | null;
		return (
			!!effect?.target &&
			effect.getComputedTiming().endTime !== Infinity &&
			isWithin(stage, effect.target)
		);
	});
}

/** `change` for a show that runs through the slides `order` of the old deck. */
function showDeckChange(
	{ before, now, slideAt }: Omit<ShowDeckChange, 'place'>,
	order: readonly number[],
): ShowDeckChange {
	const places = new Map(now.map(({ id }, index) => [id, index]));
	const place = (index: number): number | undefined => {
		const slide = before[index];
		return slide && places.get(slide.id);
	};
	/** Still there, and not hidden by this change. */
	const isShown = (index: number): boolean => {
		const at = place(index);
		return at !== undefined && (!now[at]?.hidden || before[index]?.hidden === true);
	};
	return {
		before,
		now,
		place,
		slideAt(index) {
			const same = place(index);
			if (same !== undefined) return same;
			// A hidden slide the presenter jumped to is not in the order: go by its place in the deck.
			const step = order.indexOf(index);
			const later = order.filter((other, at) => (step < 0 ? other > index : at > step));
			const earlier = order.filter((other, at) => (step < 0 ? other < index : at < step));
			const next = [...later, ...earlier.reverse()].find(isShown);
			return (next === undefined ? undefined : place(next)) ?? slideAt(index);
		},
	};
}

const isStagePlaying = (stage: Element | null): boolean =>
	[...(stage?.querySelectorAll<HTMLMediaElement>('video, audio') ?? [])].some(
		(media) => !media.paused && !media.ended,
	);

export function createLiveShow(deps: LiveShowDeps): LiveShow {
	let current: RunningShow | undefined;
	let unsubscribe: (() => void) | undefined;
	let shown = '';

	const isKept = (): boolean => deps.options()?.getOptions().advanced[SETTING] !== false;
	const source: LiveShowSource = {
		view() {
			const { isShared, status, canUpdateShow } = deps.state();
			const options = deps.options();
			const isLocked = options?.isLocked(GROUP, SETTING) ?? false;
			const isLive = options !== undefined && status !== undefined && status.state !== 'off';
			const hint = isShared
				? 'pptx.slideShow.keepUpdatedShared'
				: !status || !options
					? 'pptx.slideShow.keepUpdatedUnavailable'
					: !isLive
						? 'pptx.slideShow.keepUpdatedAutoSave'
						: isLocked
							? 'pptx.options.lockedByHost'
							: 'pptx.slideShow.keepUpdatedHint';
			const notice = current && status && showUpdateNotice({ status, canUpdateShow });
			return {
				label: deps.translate('pptx.slideShow.keepUpdated'),
				hint: deps.translate(hint),
				isChecked: isShared || (isLive && isKept()),
				isEnabled: isLive && !isShared && !isLocked,
				...(notice && {
					notice:
						notice === 'canUpdate'
							? {
									text: deps.translate('pptx.slideShow.updateWaiting'),
									update: deps.translate('pptx.slideShow.updateSlides'),
								}
							: { text: deps.translate('pptx.slideShow.updateAfterShow') },
				}),
			};
		},
		setKeepUpdated(value) {
			if (source.view().isEnabled) deps.options()?.setValue(GROUP, SETTING, value);
		},
		updateShow: deps.updateShow,
	};
	const entry: Entry = {
		...source,
		contains: (node) => isWithin(deps.root(), node) || isWithin(current?.stage(), node),
	};
	const changed = (): void => {
		unsubscribe ??= deps.options()?.subscribe(changed);
		const isNew = !viewers.has(entry);
		viewers.add(entry);
		// This runs after every render of a viewer; the controls only hear of what they show.
		const now = JSON.stringify([source.view(), !!deps.root(), !!current?.stage()]);
		if (!isNew && now === shown) return;
		shown = now;
		tellWatchers();
	};
	return {
		...source,
		running() {
			const show = current;
			if (!show) return undefined;
			const stage = show.stage();
			return {
				isKeptUpdated: isKept(),
				isAtRest: !show.isMoving?.() && isStageAtRest(stage),
				slideId: show.slideId(),
				isPlaying: isStagePlaying(stage),
			};
		},
		current: () => current,
		start(show) {
			current = show;
			changed();
			return () => {
				if (current !== show) return;
				current = undefined;
				if (viewers.has(entry)) changed();
			};
		},
		changing(change) {
			if (!current) return change.slideAt;
			// The order is that of the old deck, and is read before anything of it changes.
			const own = showDeckChange(change, current.order?.() ?? [...change.before.keys()]);
			current.changing(own);
			return own.slideAt;
		},
		changed,
		stop() {
			unsubscribe?.();
			unsubscribe = undefined;
			if (viewers.delete(entry)) tellWatchers();
		},
	};
}
