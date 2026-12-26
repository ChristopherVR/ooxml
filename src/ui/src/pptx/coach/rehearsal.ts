/**
 * A rehearsal while its slide show runs: measures the sound, hears the words, shows the tips, and
 * ends with the show. Numbers and single words are all it keeps, until its report is closed.
 *
 * @module coach/rehearsal
 */
import {
	createCoachSession,
	createSoundAnalyzer,
	type CoachReport,
	type CoachTip,
} from 'ooxml-core/speech';

import type { CoachHost } from '../render/controller/coach-controller';
import { areCaptionsListening } from '../render/presentation-subtitles';
import type { RunningShow } from '../render/controller/live-show';
import { defineCoachBar, type CoachBarView, type PptxUiCoachBar } from './coach-bar';
import type { Rehearsal } from './coach-setup';
import type { CoachText } from './coach-text';
import { followShow, placeShowBar } from './follow-show';
import { slideParagraphs } from './slide-paragraphs';
import { listenForWords } from './words';

const LOOK_MS = 200;
const TIP_MS = 6000;

const tipText = ({ t }: CoachText, { kind, word = '', suggestion }: CoachTip): string =>
	kind === 'wording' && suggestion
		? t('wordingSuggestion', { word, suggestion })
		: t(kind, { word });

/** Starts the show; `undefined` when none came up or the viewer is gone. */
export function runRehearsal(
	host: CoachHost,
	root: HTMLElement,
	text: CoachText,
	{ language, showsTips, source, provider, microphone }: Rehearsal,
	signal: AbortSignal,
): Promise<CoachReport | undefined> {
	if (signal.aborted) return Promise.resolve(undefined);
	const page = root.ownerDocument;
	const slides = host.slides();
	const places = new Map(slides.map(({ id }, index) => [id, index]));
	const { pace, fillers, wording } = host.options() ?? {};
	const sound = createSoundAnalyzer(microphone.sampleRate);
	const coach = createCoachSession({
		language,
		slides: slideParagraphs(slides),
		sound,
		hasRecognition: source !== 'none',
		pace,
		fillers,
		wording,
	});
	defineCoachBar(page.defaultView?.customElements);
	const bar = page.createElement('pptx-ui-coach-bar') as PptxUiCoachBar;
	const show = (change: Partial<CoachBarView>): void => {
		const before = bar.view as CoachBarView;
		const isSame = Object.entries(change).every(
			([key, value]) => before[key as keyof CoachBarView] === value,
		);
		if (!isSame) bar.view = { ...before, ...change };
	};
	bar.view = { text, isPaused: false, canPause: true, notice: undefined, tip: undefined };

	/** Time without the breaks; it stands still until the show is there. */
	let past = 0;
	let since: number | undefined;
	const now = (): number => past + (since === undefined ? 0 : performance.now() - since);
	let stopWords: (() => void) | undefined;
	let stopSound: (() => void) | undefined;
	let hasLostWords = source === 'none';
	let failure: string | undefined;
	let tipUntil = 0;
	/** The speaker takes a break. */
	let takesBreak = false;
	let hasMicrophone = true;

	const listen = (): void => {
		since = performance.now();
		stopSound = microphone.subscribe((samples) => sound.push(samples));
		if (hasLostWords) return;
		stopWords = listenForWords({
			source,
			language,
			provider,
			sound: microphone,
			now,
			onPhrase: (phrase) => coach.hear(phrase),
			onFailure() {
				hasLostWords = true;
				failure ??= text.t('wordsStopped');
			},
		});
	};
	const rest = (): void => {
		past = now();
		since = undefined;
		stopSound?.();
		stopWords?.();
		stopSound = stopWords = undefined;
	};
	/**
	 * Listens unless there is a reason not to. A hidden page is one: nobody sees there that it
	 * listens, and its slow timers would lose most of the sound.
	 */
	const update = (): void => {
		const listens = hasMicrophone && !takesBreak && page.visibilityState !== 'hidden';
		if (hasMicrophone) microphone.mute(!listens);
		if (listens && since === undefined) listen();
		else if (!listens && since !== undefined) rest();
		show({ isPaused: !listens, canPause: hasMicrophone, ...(!listens && { tip: undefined }) });
	};
	const pause = (): void => {
		takesBreak = !takesBreak;
		update();
	};
	const look = (running: RunningShow): void => {
		placeShowBar(page, bar);
		const id = running.slideId();
		// A slide that Keep Slides Updated brought in counts, but has no text to compare with.
		if (id !== undefined && !places.has(id)) places.set(id, slides.length + places.size);
		const index = id === undefined ? undefined : places.get(id);
		if (index !== undefined) coach.showSlide(index);
		show({ notice: areCaptionsListening() ? text.t('captionsOn') : failure });
		if (since === undefined) return;
		const at = now();
		const tip = showsTips ? coach.tip(at) : undefined;
		if (tip) {
			tipUntil = at + TIP_MS;
			show({ tip: tipText(text, tip) });
		} else if (at > tipUntil) show({ tip: undefined });
	};

	return new Promise((resolve) => {
		let hasStarted = false;
		microphone.onLost = () => {
			failure = text.t('noMicrophone');
			hasMicrophone = false;
			if (hasStarted) update();
			microphone.stop();
		};
		bar.addEventListener('coach-pause', pause);
		bar.addEventListener('coach-stop', () => host.live.runningShow()?.end?.());
		followShow({
			root,
			signal,
			live: host.live,
			everyMs: LOOK_MS,
			startShow: () => host.startShow(),
			onStart() {
				hasStarted = true;
				page.addEventListener('visibilitychange', update);
				update();
			},
			onLook: look,
			onEnd(how) {
				page.removeEventListener('visibilitychange', update);
				rest();
				const report = how === 'over' ? coach.report(now()) : undefined;
				bar.remove();
				microphone.stop();
				resolve(report);
			},
		});
	});
}
