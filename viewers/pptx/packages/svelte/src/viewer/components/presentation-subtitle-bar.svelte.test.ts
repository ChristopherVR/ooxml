/** Live captions: what still listens after they are turned off, or once the browser refuses. */
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { ViewerOptionsState } from '../state/viewer-options.svelte';
import PresentationSubtitleBar from './PresentationSubtitleBar.svelte';

let options: ViewerOptionsState;
vi.mock(import('../state/viewer-options-context'), () => ({ useViewerOptions: () => options }));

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
	options = new ViewerOptionsState({ persist: false });
	vi.stubGlobal('SpeechRecognition', Recognition);
});
afterEach(() => {
	options.dispose();
	vi.unstubAllGlobals();
});

function show(oncaption = vi.fn()) {
	const target = document.createElement('div');
	const props = $state({ enabled: true, oncaption });
	const bar = mount(PresentationSubtitleBar, { target, props });
	flushSync();
	return { bar, oncaption, props, target };
}

it('leaves an old session ended when captions are turned off and on again', () => {
	const { bar, oncaption, props } = show();
	const [first] = Recognition.made;
	const { onend, onresult } = first!;
	props.enabled = false;
	flushSync();
	props.enabled = true;
	flushSync();
	onresult!(heard('Late'));
	onend!();
	expect(oncaption).not.toHaveBeenCalled();
	expect(first!.start).toHaveBeenCalledOnce();
	expect(first!.stop).toHaveBeenCalledOnce();
	unmount(bar);
	expect(Recognition.made[1]!.stop).toHaveBeenCalledOnce();
});

it('says that the microphone is refused, and does not ask again', () => {
	const { bar, target } = show();
	const [only] = Recognition.made;
	const { onend } = only!;
	const listening = target.textContent;
	only!.onerror!({ error: 'not-allowed' });
	onend!();
	flushSync();
	expect(only!.start).toHaveBeenCalledOnce();
	expect(target.textContent).not.toBe(listening);
	unmount(bar);
});
