import { flushPromises, mount } from '@vue/test-utils';
import type { VueWrapper } from '@vue/test-utils';
import type { PptxPresenterSessionOptions, PresenterSessionChannel } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { defineComponent, ref } from 'vue';

import { usePresenterSession } from './composables/usePresenterSession';
import PowerPointViewer from './PowerPointViewer.vue';

/**
 * Issue #897: the `presenterSession` prop reaches the shared presenter-session controller on
 * both sides, so a viewer in an opaque-origin sandboxed frame can run an audience window over
 * the host's own transport.
 */
async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

function hostChannel(): PresenterSessionChannel & { posted: unknown[] } {
	const posted: unknown[] = [];
	return {
		posted,
		postMessage: (message) => void posted.push(message),
		addEventListener: vi.fn(),
		removeEventListener: vi.fn(),
		close: vi.fn(),
	};
}

let mounted: VueWrapper | undefined;
afterEach(() => {
	mounted?.unmount();
	mounted = undefined;
	window.location.hash = '';
	localStorage.clear();
	vi.restoreAllMocks();
});

async function settle(done: () => boolean): Promise<void> {
	for (let attempt = 0; attempt < 100 && !done(); attempt += 1) {
		await flushPromises();
		await new Promise((resolve) => {
			setTimeout(resolve, 20);
		});
	}
}

describe('presenterSession prop', () => {
	it('audience: loads the deck through loadDeck and listens on the host channel', async () => {
		window.location.hash = '#pptx-audience&nonce=session-1';
		const deck = await sampleDeck();
		const loadDeck = vi.fn(async () => deck);
		const channel = hostChannel();
		const wrapper = mount(PowerPointViewer, {
			props: { content: new Uint8Array(), presenterSession: { loadDeck, channel } },
			attachTo: document.body,
		});
		mounted = wrapper;
		await settle(() => (wrapper.emitted('load')?.length ?? 0) > 0);
		expect(loadDeck).toHaveBeenCalledWith('session-1');
		expect(wrapper.emitted('load')).toHaveLength(1);
		await settle(() => channel.posted.length > 0);
		expect(channel.addEventListener).toHaveBeenCalledWith('message', expect.any(Function));
		expect(channel.posted).toContainEqual(
			expect.objectContaining({ type: 'audience-ready', sessionId: 'session-1' }),
		);
	});

	it('presenter: hands the deck to storeDeck and reports a failed hand-off', async () => {
		const popup = { closed: false, close: vi.fn(), location: { replace: vi.fn() } };
		popup.close.mockImplementation(() => {
			popup.closed = true;
		});
		vi.spyOn(window, 'open').mockReturnValue(popup as unknown as Window);
		const storeDeck = vi.fn(() => Promise.reject(new Error('no storage')));
		const onHandoffError = vi.fn();
		const presenterSession: PptxPresenterSessionOptions = { storeDeck, channel: hostChannel() };
		let openAudience: () => boolean = () => false;
		mounted = mount(
			defineComponent({
				setup() {
					openAudience = usePresenterSession({
						currentSlideIndex: ref(0),
						slideCount: () => 0,
						content: () => new Uint8Array([1, 2]),
						onAudienceSlide: () => undefined,
						onAudienceExit: () => undefined,
						presenterSession,
						onHandoffError,
					}).openAudience;
					return () => null;
				},
			}),
		);
		expect(openAudience()).toBe(true);
		await settle(() => onHandoffError.mock.calls.length > 0);
		expect(storeDeck).toHaveBeenCalledWith(expect.any(String), new Uint8Array([1, 2]), {
			audienceWindow: popup,
		});
		expect(onHandoffError).toHaveBeenCalledWith(expect.objectContaining({ stage: 'store' }));
		expect(popup.close).toHaveBeenCalled();
	});

	it('audience: shows the presenter slide that arrived before its deck had parsed', async () => {
		window.location.hash = '#pptx-audience&nonce=session-2';
		const channel = hostChannel();
		let deliver: (event: MessageEvent) => void = () => undefined;
		channel.addEventListener = vi.fn((_type: string, listener: (event: MessageEvent) => void) => {
			deliver = listener;
		}) as PresenterSessionChannel['addEventListener'];
		const slideCount = ref(0);
		const onAudienceSlide = vi.fn();
		mounted = mount(
			defineComponent({
				setup() {
					usePresenterSession({
						currentSlideIndex: ref(0),
						slideCount: () => slideCount.value,
						content: () => null,
						onAudienceSlide,
						onAudienceExit: () => undefined,
						presenterSession: { channel },
					});
					return () => null;
				},
			}),
		);
		await flushPromises();
		deliver(
			new MessageEvent('message', {
				data: {
					origin: 'pptx-viewer-presenter',
					type: 'presenter-state',
					sessionId: 'session-2',
					snapshot: {
						slideIndex: 5,
						buildStep: 0,
						sequence: 1,
						blackout: 'none',
						paused: false,
						elapsedMs: 0,
					},
				},
			}),
		);
		// The deck has not parsed yet: nothing to show.
		expect(onAudienceSlide).not.toHaveBeenCalled();
		slideCount.value = 7;
		await flushPromises();
		expect(onAudienceSlide).toHaveBeenCalledWith(5);
	});
});
