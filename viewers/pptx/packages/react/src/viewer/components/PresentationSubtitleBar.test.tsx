// @vitest-environment happy-dom
/** Live captions: what still listens after they are turned off, or once the browser refuses. */
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import { act, render } from '../render.test-support';
import { PresentationSubtitleBar } from './PresentationSubtitleBar';

vi.mock(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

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

it('leaves an old session ended when captions are turned off and on again', () => {
	const onCaptionChange = vi.fn();
	const bar = (visible: boolean) => (
		<PresentationSubtitleBar visible={visible} onCaptionChange={onCaptionChange} />
	);
	const { rerender, unmount } = render(bar(true));
	const [first] = Recognition.made;
	const { onend, onresult } = first!;
	rerender(bar(false));
	rerender(bar(true));
	onresult!(heard('Late'));
	onend!();
	expect(onCaptionChange).not.toHaveBeenCalled();
	expect(first!.stop).toHaveBeenCalledOnce();
	expect(first!.start).toHaveBeenCalledOnce();
	expect(Recognition.made).toHaveLength(2);
	unmount();
	expect(Recognition.made[1]!.stop).toHaveBeenCalledOnce();
});

it('goes on listening when only the receiver of the captions is another one', () => {
	const { rerender, unmount } = render(
		<PresentationSubtitleBar visible onCaptionChange={vi.fn()} />,
	);
	const onCaptionChange = vi.fn();
	rerender(<PresentationSubtitleBar visible onCaptionChange={onCaptionChange} />);
	expect(Recognition.made).toHaveLength(1);
	act(() => Recognition.made[0]!.onresult!(heard('Welcome')));
	expect(onCaptionChange).toHaveBeenCalledWith('Welcome');
	unmount();
});

it('says that the microphone is refused, and does not ask again', () => {
	const { container, unmount } = render(<PresentationSubtitleBar visible />);
	const [only] = Recognition.made;
	const { onend } = only!;
	act(() => {
		only!.onerror!({ error: 'not-allowed' });
		onend!();
	});
	expect(only!.start).toHaveBeenCalledOnce();
	expect(container.textContent).toBe('pptx.record.microphoneFailed');
	unmount();
});
