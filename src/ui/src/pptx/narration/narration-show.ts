/**
 * The slide show that is recorded: the bar over it, the breaks, and what may go wrong on the way.
 * Whatever ends the show, what was recorded until then is what it gives back.
 *
 * @module narration/narration-show
 */
import { defineCoachBar, type CoachBarView, type PptxUiCoachBar } from '../coach/coach-bar';
import { followShow, placeShowBar } from '../coach/follow-show';
import type { Microphone } from '../coach/microphone';
import type { NarrationHost, NarrationStart } from '../render/controller/narration-controller';
import { areCaptionsListening } from '../render/presentation-subtitles';
import { markRecordingShow } from '../render/recording-show';
import type { NarrationText } from './narration-text';
import { createSlideRecorder, type RecordedSlide } from './slide-recorder';

/** Often enough that the first word of a slide is not on the one before. */
const LOOK_MS = 50;
/** A microphone that is on hears more than this even in a silent room. */
export const SILENCE = 0.002;
const QUIET_MS = 8000;

export interface RecordedShow {
	readonly slides: readonly RecordedSlide[];
	/** The microphone went away before the end. */
	readonly isCutShort: boolean;
}

export const clock = (ms: number): string => {
	const seconds = Math.round(ms / 1000);
	const minutes = Math.floor(seconds / 60);
	const pad = (value: number): string => String(value).padStart(2, '0');
	return minutes < 60
		? `${minutes}:${pad(seconds % 60)}`
		: `${Math.floor(minutes / 60)}:${pad(minutes % 60)}:${pad(seconds % 60)}`;
};

/** Runs the show from `from`; `undefined` when none came up or the viewer is gone. */
export function recordShow(
	host: NarrationHost,
	root: HTMLElement,
	text: NarrationText,
	from: NarrationStart,
	microphone: Microphone,
	hasEarlier: (id: string) => boolean,
	signal: AbortSignal,
): Promise<RecordedShow | undefined> {
	const page = root.ownerDocument;
	const view = page.defaultView;
	if (signal.aborted || !view) return Promise.resolve(undefined);
	const recorder = createSlideRecorder(microphone.stream, view, hasEarlier);
	defineCoachBar(view.customElements);
	const bar = page.createElement('pptx-ui-coach-bar') as PptxUiCoachBar;
	const show = (change: Partial<CoachBarView>): void => {
		const before = bar.view as CoachBarView;
		const isSame = Object.entries(change).every(
			([key, value]) => before[key as keyof CoachBarView] === value,
		);
		if (!isSame) bar.view = { ...before, ...change };
	};
	bar.view = {
		text,
		isPaused: false,
		canPause: true,
		isRecording: true,
		notice: undefined,
		tip: undefined,
	};
	let takesBreak = false;
	let hasMicrophone = true;
	let hasStarted = false;
	let hasHeard = false;
	const stopHearing = microphone.subscribe((samples) => {
		hasHeard ||= samples.some((sample) => Math.abs(sample) > SILENCE);
		if (hasHeard) stopHearing();
	});
	/** Nobody sees on a hidden page that it records. */
	const update = (): void => {
		const isOn = hasMicrophone && !takesBreak && page.visibilityState !== 'hidden';
		if (hasMicrophone) microphone.mute(!isOn);
		recorder.record(isOn);
		show({ isPaused: !isOn, canPause: hasMicrophone });
	};
	const look = (id: string | undefined): void => {
		recorder.show(id);
		placeShowBar(page, bar);
		const { slide, total } = recorder.times();
		show({
			time: text.t('time', { slide: clock(slide), total: clock(total) }),
			notice: !hasMicrophone
				? text.t('lost')
				: areCaptionsListening()
					? text.t('captionsOn')
					: !hasHeard && total > QUIET_MS
						? text.t('quiet')
						: undefined,
		});
	};
	return new Promise((resolve) => {
		microphone.onLost = () => {
			hasMicrophone = false;
			if (hasStarted) update();
			microphone.stop();
		};
		bar.addEventListener('coach-pause', () => {
			takesBreak = !takesBreak;
			update();
		});
		bar.addEventListener('coach-stop', () => host.live.runningShow()?.end?.());
		markRecordingShow(page, true);
		followShow({
			root,
			signal,
			live: host.live,
			everyMs: LOOK_MS,
			startShow: () => host.startShow(from),
			onStart() {
				hasStarted = true;
				page.addEventListener('visibilitychange', update);
				update();
			},
			onLook: (running) => look(running.slideId()),
			onEnd(how) {
				page.removeEventListener('visibilitychange', update);
				markRecordingShow(page, false);
				bar.remove();
				const slides = recorder.finish();
				microphone.stop();
				if (how !== 'over') return resolve(undefined);
				void slides.then((recorded) => resolve({ slides: recorded, isCutShort: !hasMicrophone }));
			},
		});
	});
}
