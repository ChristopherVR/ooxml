/** Live captions: what still listens after they are turned off, or once the browser refuses. */
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { createPresenterCaptions } from './presenter-captions';

class Recognition extends EventTarget {
	static made: Recognition[] = [];
	onresult: ((event: unknown) => void) | null = null;
	onerror: ((event: unknown) => void) | null = null;
	onend: (() => void) | null = null;
	start = vi.fn();
	stop = vi.fn();
	constructor() {
		super();
		Recognition.made.push(this);
	}
}
const heard = (transcript: string) => ({ resultIndex: 0, results: [[{ transcript }]] });

beforeEach(() => {
	Recognition.made = [];
	vi.stubGlobal('SpeechRecognition', Recognition);
});
afterEach(() => {
	vi.unstubAllGlobals();
});

function setup() {
	const emit = vi.fn();
	const captions = createPresenterCaptions({
		doc: document,
		getTranslator: () => (key) => key,
		emit,
	});
	captions.toggle();
	return { captions, emit, first: Recognition.made[0]! };
}

it('shows no late caption and does not listen again once captions are off', () => {
	const { captions, emit, first } = setup();
	const { onend, onresult } = first;
	captions.toggle();
	emit.mockClear();
	onresult!(heard('Late'));
	onend!();
	captions.toggle();
	onend!();
	expect(first.start).toHaveBeenCalledOnce();
	expect(emit.mock.calls).toEqual([[{ subtitlesVisible: true, caption: '' }]]);
	captions.dispose();
	expect(Recognition.made[1]!.stop).toHaveBeenCalledOnce();
});

it('says that the microphone is refused, and does not ask again', () => {
	const { captions, emit, first } = setup();
	const { onend } = first;
	first.onerror!({ error: 'not-allowed' });
	onend!();
	expect(first.start).toHaveBeenCalledOnce();
	expect(emit).toHaveBeenLastCalledWith({
		subtitlesVisible: true,
		caption: 'pptx.record.microphoneFailed',
	});
	captions.dispose();
});

it('goes on after an error that passes', () => {
	vi.useFakeTimers();
	try {
		const { captions, emit, first } = setup();
		first.onerror!({ error: 'no-speech' });
		first.onend!();
		vi.advanceTimersByTime(250);
		expect(first.start).toHaveBeenCalledTimes(2);
		// It said "not supported" here, in the audience window too.
		expect(emit).toHaveBeenCalledOnce();
		captions.dispose();
	} finally {
		vi.useRealTimers();
	}
});
