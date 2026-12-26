import { mount } from '@vue/test-utils';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PresentationSubtitleBar from './PresentationSubtitleBar.vue';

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

describe('presentationSubtitleBar', () => {
	afterEach(() => {
		// Clean up any injected SpeechRecognition stub.
		delete (window as unknown as Record<string, unknown>).SpeechRecognition;
		delete (window as unknown as Record<string, unknown>).webkitSpeechRecognition;
	});

	it('renders nothing when not visible', () => {
		const wrapper = mount(PresentationSubtitleBar, { props: { visible: false } });
		expect(wrapper.find('.pptx-vue-subtitle-bar').exists()).toBeFalsy();
	});

	it('shows the unsupported message when SpeechRecognition is absent', () => {
		const wrapper = mount(PresentationSubtitleBar, { props: { visible: true } });
		expect(wrapper.find('.pptx-vue-subtitle-text').text()).toContain('not supported');
	});

	it('shows the listening prompt when recognition is supported', () => {
		class StubRecognition {
			continuous = false;
			interimResults = false;
			lang = '';
			onresult: ((event: Event) => void) | null = null;
			onerror: ((event: Event) => void) | null = null;
			onend: (() => void) | null = null;
			start(): void {
				/* no-op */
			}
			stop(): void {
				/* no-op */
			}
		}
		(window as unknown as Record<string, unknown>).SpeechRecognition = StubRecognition;

		const wrapper = mount(PresentationSubtitleBar, { props: { visible: true } });
		expect(wrapper.find('.pptx-vue-subtitle-text').text()).toContain('Listening');
	});

	it('leaves an old session ended when captions are turned off and on again', async () => {
		Recognition.made = [];
		(window as unknown as Record<string, unknown>).SpeechRecognition = Recognition;
		const wrapper = mount(PresentationSubtitleBar, { props: { visible: true } });
		const [first] = Recognition.made;
		const { onend, onresult } = first!;
		await wrapper.setProps({ visible: false });
		await wrapper.setProps({ visible: true });
		onresult!(heard('Late'));
		onend!();
		expect(wrapper.emitted('caption')).toBeUndefined();
		expect(first!.start).toHaveBeenCalledOnce();
		expect(first!.stop).toHaveBeenCalledOnce();
		wrapper.unmount();
		expect(Recognition.made[1]!.stop).toHaveBeenCalledOnce();
	});

	it('says that the microphone is refused, and does not ask again', async () => {
		Recognition.made = [];
		(window as unknown as Record<string, unknown>).SpeechRecognition = Recognition;
		const wrapper = mount(PresentationSubtitleBar, { props: { visible: true } });
		const [only] = Recognition.made;
		const { onend } = only!;
		only!.onerror!({ error: 'not-allowed' });
		onend!();
		await wrapper.vm.$nextTick();
		expect(only!.start).toHaveBeenCalledOnce();
		expect(wrapper.find('.pptx-vue-subtitle-text').text()).toContain('could not be used');
		wrapper.unmount();
	});
});
