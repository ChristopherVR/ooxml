/**
 * The open Design Ideas pane: keeps the ideas in step with the slide on screen and applies picks.
 *
 * Ideas are always made from the slide as it was before the first pick, so a second pick replaces
 * the first one instead of cropping a cropped picture. Each pick is one undo step of the viewer;
 * undoing it brings the slide back to a content this session knows, and the ideas stay.
 *
 * Work waits until the slide rests, runs in small pieces and ends as soon as the slide changes.
 * Loaded when the pane first opens (`render/controller/designer-controller`).
 *
 * @module designer/designer-session
 */
import type { PptxElement } from 'ooxml-core/pptx';
import {
	MAX_DESIGN_PICTURES,
	MIN_PICTURE_SIDE,
	type DesignInput,
	type NoDesignReason,
} from 'ooxml-core/pptx/designer';

import { sameValue } from '../ai/deck-delta';
import type { DesignerHost, DesignerView } from '../render/controller/designer-controller';
import { isEditorTextInputTarget } from '../render/editor-key-target';
import { focusSlidePane } from '../render/slide-keyboard-focus';
import {
	askDesignProvider,
	findDesignIdeas,
	readPictureSizes,
	renderDesignPreview,
	type ShownIdea,
} from './designer-ideas';
import { defineDesignerPane } from './designer-pane';
import { watchOtherPanes } from './designer-place';
import { loadDesignerText, type DesignerText } from './designer-text';

export interface DesignerSession {
	/** Something of the view changed. */
	update(): void;
	end(): void;
}

/** How long an edited slide has to rest before it gets new ideas, ms. */
const REST_MS = 1_000;
/** The same for a slide that just came on screen, so that paging through slides starts no work. */
const ARRIVE_MS = 150;
const FIRST_IDEAS = 6;
/** Contents of slides whose ideas are kept, for an undo or the way back to a slide. */
const MAX_RUNS = 12;

/** The ideas for one slide as it was at one time. */
interface Run {
	slideId: string;
	/** All that ideas depend on besides the slide's own elements. */
	context: readonly unknown[];
	/** The elements before any pick. */
	base: readonly PptxElement[];
	/** The last elements known to be {@link base} or one of the ideas, and which. */
	seen: readonly PptxElement[];
	appliedId?: string | undefined;
	/** {@link ideas} are for this content. Until then they are the ones that were on show. */
	isFound: boolean;
	/** The provider was asked too. */
	isComplete: boolean;
	ideas: readonly ShownIdea[];
	reason?: NoDesignReason | undefined;
	hasProviderFailed: boolean;
	isExpanded: boolean;
	/** By idea id. One of an earlier content stays until the new one is drawn. */
	previews: Map<string, { idea: ShownIdea; source: string | undefined }>;
}

const sameItems = (a: readonly unknown[], b: readonly unknown[]): boolean =>
	a === b || (a.length === b.length && a.every((item, index) => sameValue(item, b[index])));

/** What a save writes back to an element. No change of the slide: autosave runs at any time. */
const SAVED = { rawXml: undefined, shapeId: undefined };
const sameElements = (a: readonly PptxElement[], b: readonly PptxElement[]): boolean =>
	a === b ||
	(a.length === b.length &&
		a.every(
			(item, index) =>
				item === b[index] || sameValue({ ...item, ...SAVED }, { ...b[index], ...SAVED }),
		));

const shownIdeas = ({ ideas, isExpanded }: Run): readonly ShownIdea[] =>
	isExpanded ? ideas : ideas.slice(0, FIRST_IDEAS);

/** Whether `run` still fits the slide; notes which of its ideas is on it. */
function isCurrent(run: Run, context: readonly unknown[], elements: readonly PptxElement[]) {
	if (!sameItems(run.context, context)) return false;
	if (run.seen === elements) return true;
	const applied = run.isFound
		? run.ideas.find((idea) => sameElements(idea.elements, elements))
		: undefined;
	if (!applied && !sameElements(run.base, elements)) return false;
	run.seen = elements;
	run.appliedId = applied?.id;
	return true;
}

/** `close` is for the user's own closing, `makeRoom` for another pane that opened. */
export function startDesignerSession(
	host: DesignerHost,
	close: () => void,
	makeRoom: () => void = close,
): DesignerSession {
	defineDesignerPane();
	const pane = document.createElement('pptx-ui-designer-pane');
	const opener = document.activeElement;
	/** Newest last. */
	let runs: Run[] = [];
	let current: Run | undefined;
	let slideId: string | undefined;
	let text: DesignerText | undefined;
	/** The language asked for last; `text` is in it, or on its way. */
	let locale: string | undefined;
	let work: AbortController | undefined;
	let timer: ReturnType<typeof setTimeout> | undefined;
	/** Picked while its slide was being looked at anew: applied when it is offered again. */
	let waiting: string | undefined;
	/** The slide whose ideas, or lack of them, were announced; not again after every edit. */
	let announced: string | undefined;
	let isEnded = false;
	let unwatch: (() => void) | undefined;

	const stop = (): void => {
		clearTimeout(timer);
		timer = undefined;
		work?.abort();
		work = undefined;
	};

	const contextOf = (view: DesignerView): unknown[] => {
		const { slide, templates, slideCount, canvasSize, themeColorMap } = view;
		const options = host.options();
		return [
			templates ?? [],
			canvasSize.width,
			canvasSize.height,
			themeColorMap,
			slideCount === 1,
			slide?.backgroundColor,
			slide?.backgroundGradient,
			slide?.backgroundImage,
			slide?.backgroundPattern,
			// Not the object: a host may write its options anew for every render.
			options?.provider?.name,
			options?.hasOnlyProviderIdeas,
		];
	};

	/** Why the slide gets no ideas now, whatever is on it. */
	const obstacle = (view: DesignerView): 'readOnly' | 'othersHere' | undefined => {
		if (!view.canEdit) return 'readOnly';
		return view.isShared ? 'othersHere' : undefined;
	};

	const statusOf = (blocked: ReturnType<typeof obstacle>): string | undefined => {
		const { t } = text!;
		if (blocked) return t(blocked);
		if (!current || current.ideas.length > 0) return undefined;
		if (!current.isFound) return t('loading');
		return t(current.reason ?? 'noFit', { count: MAX_DESIGN_PICTURES, size: MIN_PICTURE_SIDE });
	};

	const show = (): void => {
		if (!text) return;
		const { t, lang } = text;
		const view = host.view();
		const blocked = obstacle(view);
		const run = blocked ? undefined : current;
		const shown = run ? shownIdeas(run) : [];
		const count = run?.ideas.length ?? 0;
		const provider = host.options()?.provider?.name;
		const tell = (key: 'sent' | 'providerFailed') =>
			provider === undefined ? undefined : t(key, { provider });
		pane.view = {
			lang,
			title: t('title'),
			closeLabel: host.translate('pptx.common.close'),
			listLabel: t('ideas'),
			moreLabel: shown.length < count ? t('more') : undefined,
			isBusy: run !== undefined && !run.isFound,
			status: statusOf(blocked),
			disclosure: tell('sent'),
			failure: run?.hasProviderFailed ? tell('providerFailed') : undefined,
			ratio: view.canvasSize.width / view.canvasSize.height || 16 / 9,
			ideas: shown.map((idea, index) => {
				const name = t(idea.family);
				return {
					id: idea.id,
					name,
					label: t('position', { name, index: index + 1, count }),
					isApplied: idea.id === run?.appliedId,
					preview: run?.previews.get(idea.id)?.source,
				};
			}),
		};
	};

	/** Draws the previews of the ideas on show, one at a time, the first ones first. */
	const drawPreviews = async (run: Run, view: DesignerView, signal: AbortSignal): Promise<void> => {
		const { slide, templates, canvasSize, themeColorMap } = view;
		for (const idea of shownIdeas(run)) {
			if (!slide || run.previews.get(idea.id)?.idea === idea) continue;
			const elements = [...(templates ?? []), ...idea.elements];
			const source = await renderDesignPreview(slide, elements, canvasSize, themeColorMap);
			if (signal.aborted) return;
			run.previews.set(idea.id, { idea, source });
			show();
		}
	};

	const apply = (run: Run, idea: ShownIdea): void => {
		if (run.appliedId === idea.id) return;
		host.apply(run.slideId, [...idea.elements]);
		pane.announce(text!.t('applied'));
		update();
	};

	const found = (run: Run, ideas: readonly ShownIdea[]): void => {
		run.ideas = ideas;
		run.isFound = true;
		show();
		const count = ideas.length;
		const news = `${count > 0} ${run.slideId}`;
		if (announced !== news) {
			announced = news;
			pane.announce(count > 0 ? text!.t('found', { count }) : statusOf(undefined)!);
		}
		const picked = ideas.find((idea) => idea.id === waiting);
		waiting = undefined;
		// Not under the hands of somebody who went on to write.
		if (picked && !isEditorTextInputTarget(document.activeElement)) apply(run, picked);
	};

	/** Finds the ideas of `run`, ours first and then those of the host's provider. */
	const find = async (run: Run, view: DesignerView, signal: AbortSignal): Promise<void> => {
		if (run.isComplete) return drawPreviews(run, view, signal);
		const { slide, templates, canvasSize, themeColorMap, slideCount } = view;
		const { provider, hasOnlyProviderIdeas } = host.options() ?? {};
		const sizes = await readPictureSizes(run.base, signal);
		if (signal.aborted) return;
		const input: DesignInput = {
			slide: { ...slide, elements: [...run.base] },
			templateElements: templates,
			...canvasSize,
			themeColorMap,
			pictureSize: ({ id }) => sizes.get(id),
			hasColorVariants: slideCount === 1,
			language: host.locale(),
		};
		if (!run.isFound && !(provider && hasOnlyProviderIdeas)) {
			const { ideas, reason } = await findDesignIdeas(input, signal);
			if (signal.aborted) return;
			run.reason = reason;
			found(run, ideas);
			await drawPreviews(run, view, signal);
		}
		if (provider) {
			const plans = await askDesignProvider(provider, input, signal);
			if (signal.aborted) return;
			run.hasProviderFailed = plans === undefined;
			const { ideas, reason } = await findDesignIdeas(input, signal, plans ?? []);
			if (signal.aborted) return;
			run.reason = reason;
			// After ours, so that nothing moves under the pointer.
			found(run, run.isFound ? [...run.ideas, ...ideas] : ideas);
		}
		run.isComplete = true;
		await drawPreviews(run, view, signal);
	};

	const start = (run: Run, view: DesignerView, delayMs: number): void => {
		stop();
		timer = setTimeout(() => {
			timer = undefined;
			work = new AbortController();
			const { signal } = work;
			find(run, view, signal).catch(() => {
				// An answer of a provider that cannot even be read, say. Never an endless search.
				if (signal.aborted) return;
				run.isComplete = true;
				if (run.isFound) show();
				else found(run, []);
			});
		}, delayMs);
	};

	/** Starts over for the slide as it is now, once it rests. */
	const restart = (id: string, view: DesignerView): void => {
		const elements = view.slide?.elements ?? [];
		// An edit of the slide on screen; what was on offer stays in place until the new ideas come.
		const before = current?.slideId === id ? current : undefined;
		const run: Run = {
			slideId: id,
			context: contextOf(view),
			base: elements,
			seen: elements,
			isFound: false,
			isComplete: false,
			ideas: before?.ideas ?? [],
			hasProviderFailed: false,
			isExpanded: before?.isExpanded ?? false,
			previews: new Map(before?.previews),
		};
		runs = [...runs.filter((other) => other.isFound), run].slice(-MAX_RUNS);
		current = run;
		const rest = before ? REST_MS : ARRIVE_MS;
		start(run, view, waiting === undefined ? rest : 0);
	};

	const update = (): void => {
		if (host.locale() !== locale) void loadText();
		if (!text) return;
		place();
		const view = host.view();
		const id = view.slide?.id;
		if (id !== slideId) {
			stop();
			waiting = undefined;
			current = undefined;
			slideId = id;
		}
		if (id === undefined || !view.slide || obstacle(view)) {
			stop();
			return show();
		}
		const { elements } = view.slide;
		const context = contextOf(view);
		const isFit = (run: Run): boolean => run.slideId === id && isCurrent(run, context, elements);
		const run = current && isFit(current) ? current : [...runs].reverse().find(isFit);
		if (!run) restart(id, view);
		else {
			if (run !== current) stop();
			current = run;
			// Leaving the slide or an obstacle ended its work.
			if (!timer && !work) start(run, view, 0);
		}
		show();
	};

	const loadText = async (): Promise<void> => {
		const wanted = host.locale();
		locale = wanted;
		const loaded = await loadDesignerText(wanted);
		if (locale !== wanted || isEnded) return;
		text = loaded;
		update();
	};

	/** Puts the pane in the editor body, also after the viewer built that anew. */
	const place = (): void => {
		const root = host.root();
		const body = root?.querySelector<HTMLElement>('[data-pptx-chrome="body"]') ?? root;
		if (!body || pane.parentElement === body) return;
		unwatch?.();
		body.append(pane);
		unwatch = watchOtherPanes(pane, makeRoom);
	};

	pane.addEventListener('designer-pick', (event) => {
		const { id } = event.detail;
		// The click may have ended an edit of the text, which the viewer has not told yet.
		update();
		const idea = current?.ideas.find((candidate) => candidate.id === id);
		if (!current || !idea || obstacle(host.view())) return;
		if (current.isFound) return apply(current, idea);
		// Made for the new text first. A provider numbers its ideas, so its next answer may have
		// another one in this place.
		waiting = idea.family === 'provider' ? undefined : id;
		start(current, host.view(), 0);
	});
	pane.addEventListener('designer-more', () => {
		if (!current) return;
		current.isExpanded = true;
		show();
		// Beside the work that runs: a provider that has not answered yet is not asked twice.
		if (work) void drawPreviews(current, host.view(), work.signal);
	});
	pane.addEventListener('designer-close', close);
	pane.addEventListener('designer-leave', () => void focusSlidePane(pane));

	place();
	void loadText().then(() => {
		if (!pane.isConnected) return;
		// Not when the user went on to something else while this loaded.
		const active = document.activeElement;
		if (active === opener || active === document.body) pane.focusTitle();
	});

	return {
		update,
		end() {
			isEnded = true;
			stop();
			unwatch?.();
			const hadFocus = Boolean(pane.shadowRoot?.activeElement);
			pane.remove();
			if (!hadFocus) return;
			if (opener instanceof HTMLElement && opener.isConnected && opener !== document.body)
				opener.focus({ preventScroll: true });
			else focusSlidePane(host.root());
		},
	};
}
