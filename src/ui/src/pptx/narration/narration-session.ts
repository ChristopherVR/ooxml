/**
 * Recording a narration from the first dialog to the slides. Loaded when the command first runs
 * (`render/controller/narration-controller`).
 *
 * @module narration/narration-session
 */
import { createEditorId } from 'ooxml-core/pptx';
import { roomSpace } from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { applyNarrations } from 'ooxml-core/pptx/editor/render/narration';
import { containsNarration } from 'ooxml-core/pptx/editor/render/slide-operations';

import { focusRibbonCommand, questionsAnswered } from '../coach/after-show';
import type { Microphone } from '../coach/microphone';
import { createMicrophoneRequest } from '../coach/microphone-request';
import type { NarrationHost, NarrationStart } from '../render/controller/narration-controller';
import { narrationIcon } from './narration-icon';
import {
	defineNarrationResult,
	type NarrationResultView,
	type PptxUiNarrationResult,
} from './narration-result';
import { clock, recordShow, type RecordedShow } from './narration-show';
import { narrateSlides, type NarratedSlide } from './narration-sounds';
import {
	defineNarrationStart,
	type NarrationStartView,
	type PptxUiNarrationStart,
} from './narration-start';
import { loadNarrationText, type NarrationText } from './narration-text';

/** Nobody leaves the page with a recording that is on no slide yet without being asked. */
function askBeforeLeaving(view: Window): () => void {
	const ask = (event: BeforeUnloadEvent): void => event.preventDefault();
	view.addEventListener('beforeunload', ask);
	return () => view.removeEventListener('beforeunload', ask);
}

/** The dialog before the show; the microphone once the person starts, or `undefined`. */
function setUp(
	host: NarrationHost,
	root: HTMLElement,
	text: NarrationText,
	view: Window & typeof globalThis,
	signal: AbortSignal,
	failure: 'noShow' | undefined,
): Promise<Microphone | undefined> {
	if (signal.aborted) return Promise.resolve(undefined);
	defineNarrationStart(view.customElements);
	const dialog = root.ownerDocument.createElement(
		'pptx-ui-narration-start',
	) as PptxUiNarrationStart;
	const show = (change: Partial<NarrationStartView>): void => {
		dialog.view = { ...(dialog.view as NarrationStartView), ...change };
	};
	// The browser may even out the level and take away the noise: this is meant to be heard.
	const request = createMicrophoneRequest(view, () => dialog.isConnected, show, {});
	return new Promise((resolve) => {
		const end = (microphone?: Microphone): void => {
			signal.removeEventListener('abort', abort);
			if (!microphone) request.drop();
			dialog.remove();
			resolve(microphone);
		};
		const abort = (): void => end();
		dialog.addEventListener('narration-close', () => end());
		dialog.addEventListener('narration-start', () => {
			if (dialog.view?.isBusy) return;
			if (!view.MediaRecorder || !view.OfflineAudioContext) return show({ failure: 'unsupported' });
			void request.ask().then((microphone) => microphone && end(microphone));
		});
		signal.addEventListener('abort', abort);
		dialog.view = { text, isShared: roomSpace(host.slides()) !== undefined, failure };
		root.append(dialog);
	});
}

/** What the dialog says about the slides, in the order of the presentation. */
function describe(
	host: NarrationHost,
	text: NarrationText,
	narrated: readonly NarratedSlide[],
): NarrationResultView['slides'] {
	const slides = host.slides();
	const places = new Map(slides.map(({ id }, index) => [id, index]));
	const room = roomSpace(slides);
	let left = room && !room.hostStoresFiles ? room.left : Infinity;
	return narrated
		.map((slide) => ({ slide, at: places.get(slide.id) }))
		.sort((one, other) => (one.at ?? Infinity) - (other.at ?? Infinity))
		.map(({ slide: { shownMs, sound, problem }, at }) => {
			if (at === undefined) return { label: clock(shownMs), problem: text.t('gone') };
			// The bytes of the file, not its text, go to the others.
			const size = sound ? (sound.dataUrl.length * 3) / 4 : 0;
			const isTooLarge = size > left;
			if (!isTooLarge) left -= size;
			const keepsOld = problem === 'noSound' && containsNarration(slides[at]!.elements);
			const told = isTooLarge ? 'tooLarge' : keepsOld ? 'noSoundKept' : problem;
			return {
				label: text.t('slide', { number: at + 1, time: clock(shownMs) }),
				problem: told && text.t(told),
			};
		});
}

/** Shows what was recorded, and puts it on the slides unless the person says no. */
async function keepOrDiscard(
	host: NarrationHost,
	root: HTMLElement,
	text: NarrationText,
	view: Window & typeof globalThis,
	{ slides: recorded, isCutShort }: RecordedShow,
	signal: AbortSignal,
): Promise<void> {
	defineNarrationResult(view.customElements);
	const page = root.ownerDocument;
	const dialog = page.createElement('pptx-ui-narration-result') as PptxUiNarrationResult;
	const show = (change: Partial<NarrationResultView>): void => {
		dialog.view = { ...(dialog.view as NarrationResultView), ...change };
	};
	const count = recorded.length;
	const progress = (done: number): string => text.t('preparing', { done, count });
	dialog.view = {
		text,
		progress: count ? progress(0) : undefined,
		notice: isCutShort ? text.t('lost') : undefined,
		slides: [],
		isBusy: false,
	};
	const own = new AbortController();
	const abort = (): void => own.abort();
	signal.addEventListener('abort', abort);
	if (signal.aborted) abort();
	let decide = (_isKept: boolean): void => undefined;
	/** The person wants to keep it before it is ready. */
	let isAgreed = false;
	const isKept = new Promise<boolean>((resolve) => {
		decide = resolve;
		dialog.addEventListener('narration-keep', () => {
			// A shared session may have become one that this person only follows.
			if (count && !host.canEdit()) return show({ notice: text.t('readOnly') });
			if (!dialog.view?.progress) return resolve(true);
			isAgreed = true;
			show({ isBusy: true });
		});
		dialog.addEventListener('narration-discard', () => {
			abort();
			resolve(false);
		});
		own.signal.addEventListener('abort', () => resolve(false));
	});
	root.append(dialog);
	try {
		const narrated = await narrateSlides(recorded, view, own.signal, (done) =>
			show({ progress: progress(done) }),
		);
		if (!own.signal.aborted) {
			const slides = describe(host, text, narrated);
			show({ progress: undefined, slides, isBusy: false });
			// What went wrong has to be read first.
			if (isAgreed && host.canEdit() && !slides.some(({ problem }) => problem)) decide(true);
		}
		if (!(await isKept) || own.signal.aborted) return;
		const now = host.slides();
		if (!now.some(({ id }) => narrated.some((slide) => slide.id === id))) return;
		host.commitSlides(
			applyNarrations(now, new Map(narrated.map((slide) => [slide.id, slide])), {
				canvasSize: host.canvasSize(),
				name: text.t('narration'),
				icon: narrationIcon(page),
				makeId: () => createEditorId('media'),
			}),
		);
	} finally {
		signal.removeEventListener('abort', abort);
		dialog.remove();
	}
}

export async function recordNarration(
	host: NarrationHost,
	root: HTMLElement,
	from: NarrationStart,
	signal: AbortSignal,
): Promise<void> {
	const page = root.ownerDocument;
	const view = page.defaultView;
	if (!view) return;
	const text = await loadNarrationText(host.locale());
	let failure: 'noShow' | undefined;
	while (!signal.aborted) {
		const microphone = await setUp(host, root, text, view, signal, failure);
		if (!microphone) break;
		const mayLeave = askBeforeLeaving(view);
		try {
			const earlier = new Set(
				host
					.slides()
					.filter(
						({ transition, elements }) =>
							transition?.advanceAfterMs !== undefined || containsNarration(elements),
					)
					.map(({ id }) => id),
			);
			const show = await recordShow(
				host,
				root,
				text,
				from,
				microphone,
				(id) => earlier.has(id),
				signal,
			);
			await questionsAnswered(page, signal);
			if (signal.aborted) return;
			if (show) {
				await keepOrDiscard(host, root, text, view, show, signal);
				break;
			}
			failure = 'noShow';
		} finally {
			// Whatever went wrong, nothing goes on recording.
			microphone.stop();
			mayLeave();
		}
	}
	if (signal.aborted) return;
	focusRibbonCommand(
		root,
		from === 'current' ? 'record.record.fromCurrent' : 'record.record.fromBeginning',
	);
}
