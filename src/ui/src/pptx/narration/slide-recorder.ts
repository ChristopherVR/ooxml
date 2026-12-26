/**
 * Records the microphone slide by slide while a show runs. Every visit to a slide is a recording of
 * its own, so none has to be cut later.
 *
 * @module narration/slide-recorder
 */

/** A slide shown for less was only passed on the way to another: what it had is worth more. */
const PASSING_MS = 1000;

export interface RecordedSlide {
	readonly id: string;
	/** How long the slide was shown, without the breaks, ms. */
	readonly shownMs: number;
	/** What the browser recorded, in a format of its own choice; empty when it recorded nothing. */
	readonly parts: readonly Blob[];
}

export interface SlideRecorder {
	/** The slide on screen; `undefined` on the black slide at the end. */
	show(id: string | undefined): void;
	/** Records, or takes a break. The time of a slide stands still meanwhile. */
	record(isRecording: boolean): void;
	/** How long the slide on screen, and everything so far, was recorded, ms. */
	times(): { slide: number; total: number };
	/** Ends the recording; the slides in the order they were first shown. */
	finish(): Promise<RecordedSlide[]>;
}

interface Take {
	readonly id: string;
	recorder: MediaRecorder | undefined;
	readonly parts: Blob[];
	past: number;
	since: number | undefined;
	/** The browser handed over the last of the sound. */
	readonly done: Promise<void>;
}

export function createSlideRecorder(
	stream: MediaStream,
	view: Window & typeof globalThis,
	/** The slide has a time or a narration that a visit in passing must not replace. */
	hasEarlier: (id: string) => boolean,
): SlideRecorder {
	const takes = new Map<string, Take>();
	const pending: Promise<void>[] = [];
	let take: Take | undefined;
	let shown: string | undefined;
	let isOn = false;
	let total = 0;

	const now = (): number => view.performance.now();
	const lengthOf = ({ past, since }: Take): number =>
		past + (since === undefined ? 0 : now() - since);

	const begin = (id: string): void => {
		const parts: Blob[] = [];
		let recorder: MediaRecorder | undefined;
		let isDone = (): void => undefined;
		const done = new Promise<void>((resolve) => (isDone = resolve));
		try {
			recorder = new view.MediaRecorder(stream);
			recorder.addEventListener('dataavailable', ({ data }) => {
				if (data.size) parts.push(data);
			});
			recorder.addEventListener('stop', () => isDone());
			recorder.addEventListener('error', () => isDone());
			// In pieces, so that what was said so far is here whatever happens to the recorder.
			recorder.start(1000);
		} catch {
			recorder = undefined;
			isDone();
		}
		take = { id, recorder, parts, past: 0, since: now(), done };
	};
	const end = (): void => {
		if (!take) return;
		const own = take;
		take = undefined;
		own.past = lengthOf(own);
		own.since = undefined;
		total += own.past;
		if (own.recorder && own.recorder.state !== 'inactive') own.recorder.stop();
		pending.push(own.done);
		if (own.past < PASSING_MS && (takes.has(own.id) || hasEarlier(own.id))) return;
		takes.set(own.id, own);
	};
	return {
		show(id) {
			if (id === shown) return;
			end();
			shown = id;
			if (isOn && id !== undefined) begin(id);
		},
		record(isRecording) {
			if (isRecording === isOn) return;
			isOn = isRecording;
			if (!take) {
				if (isOn && shown !== undefined) begin(shown);
				return;
			}
			const { recorder } = take;
			if (isOn) {
				take.since = now();
				if (recorder?.state === 'paused') recorder.resume();
			} else {
				take.past = lengthOf(take);
				take.since = undefined;
				if (recorder?.state === 'recording') recorder.pause();
			}
		},
		times() {
			const slide = take ? lengthOf(take) : 0;
			return { slide, total: total + slide };
		},
		async finish() {
			end();
			await Promise.all(pending);
			return [...takes.values()].map(({ id, past, parts }) => ({ id, shownMs: past, parts }));
		},
	};
}
