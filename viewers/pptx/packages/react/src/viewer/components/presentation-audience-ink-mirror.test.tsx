import { PRESENTATION_MESSAGE_ORIGIN } from 'ooxml-ui/pptx';
import type { PresentationSnapshot, PresenterSessionChannel } from 'ooxml-ui/pptx';
// @vitest-environment happy-dom
/**
 * The audience display draws the presenter's laser and ink inside the slide's
 * rendered box. The snapshot holds fractions of the slide, so on a display
 * whose aspect differs from the deck (a letterboxed slide) a mirror laid over
 * the whole display put the dot beside what the presenter pointed at.
 */
import { translationsEn } from 'ooxml-ui/pptx/i18n';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

// oxlint-disable-next-line prefer-ending-with-an-expect
vi.mock<typeof import('react-i18next')>(import('react-i18next'), () => ({
	useTranslation: () => ({
		t: (key: string) => translationsEn[key] ?? key,
		i18n: {
			language: 'en',
			languages: ['en'],
			options: { resources: { en: {} } },
			changeLanguage: () => Promise.resolve(),
		},
	}),
}));

const { PptxHandler } = await import('pptx-viewer-core');
const { PowerPointViewer } = await import('../../index');

async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

let container: HTMLDivElement;
let root: Root;
let listeners: ((event: MessageEvent) => void)[];

function hostChannel(): PresenterSessionChannel {
	return {
		postMessage: vi.fn(),
		addEventListener: (_type: 'message', listener: (event: MessageEvent) => void) => {
			listeners.push(listener);
		},
		removeEventListener: vi.fn(),
		close: vi.fn(),
	};
}

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	listeners = [];
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
	// A square display: a 16:9 slide is letterboxed top and bottom.
	const real = Element.prototype.getBoundingClientRect;
	vi.spyOn(Element.prototype, 'getBoundingClientRect').mockImplementation(function (this: Element) {
		return this.hasAttribute('data-pptx-presentation-stage')
			? DOMRect.fromRect({ x: 0, y: 0, width: 1000, height: 1000 })
			: real.call(this);
	});
});

afterEach(() => {
	act(() => {
		root.unmount();
	});
	container.remove();
	window.location.hash = '';
	vi.restoreAllMocks();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

async function settle(done: () => boolean): Promise<void> {
	for (let attempt = 0; attempt < 100 && !done(); attempt += 1) {
		await act(async () => {
			await new Promise((resolve) => {
				setTimeout(resolve, 20);
			});
		});
	}
}

describe('audience ink and laser mirror', () => {
	it('places the mirror in the letterboxed slide box, not over the display', async () => {
		window.location.hash = '#pptx-audience&nonce=session-1';
		const deck = await sampleDeck();
		await act(async () => {
			root.render(
				<PowerPointViewer
					presenterSession={{ loadDeck: async () => deck, channel: hostChannel() }}
				/>,
			);
		});
		await settle(() => container.querySelector('[data-pptx-presentation-stage]') !== null);
		const snapshot: PresentationSnapshot = {
			slideIndex: 0,
			buildStep: 0,
			sequence: 5,
			blackout: 'black',
			paused: false,
			elapsedMs: 0,
			pointer: { tool: 'laser', x: 0.25, y: 0.75, color: '#ef4444' },
			inkStrokes: [
				{
					id: 's1',
					slideIndex: 0,
					tool: 'pen',
					color: '#ff0000',
					width: 3,
					points: [
						{ x: 0.1, y: 0.1 },
						{ x: 0.9, y: 0.9 },
					],
				},
			],
		};
		await act(async () => {
			for (const listener of listeners) {
				listener(
					new MessageEvent('message', {
						data: {
							origin: PRESENTATION_MESSAGE_ORIGIN,
							type: 'presenter-state',
							sessionId: 'session-1',
							snapshot,
						},
					}),
				);
			}
		});
		await settle(() => container.querySelector('[data-pptx-laser]') !== null);

		const stage = container.querySelector<HTMLElement>('[data-pptx-presentation-stage]')!;
		const slide = stage.querySelector<HTMLElement>('[aria-roledescription="slide"]')!;
		const slideBox = slide.parentElement!;
		// The slide box is letterboxed: narrower than tall would be wrong, offset from the top.
		expect(Number.parseFloat(slideBox.style.top)).toBeGreaterThan(0);
		expect(Number.parseFloat(slideBox.style.height)).toBeLessThan(1000);

		const laser = container.querySelector<HTMLElement>('[data-pptx-laser]')!;
		expect(slideBox.contains(laser)).toBeTruthy();
		expect(laser.style.left).toBe('25%');
		expect(laser.style.top).toBe('75%');
		const ink = container.querySelector('[data-pptx-ink-mirror] path');
		expect(ink && slideBox.contains(ink)).toBeTruthy();
		// The blank screen still covers the whole display, bars included.
		const blackout = container.querySelector('[data-pptx-blackout]')!;
		expect(slideBox.contains(blackout)).toBeFalsy();
	});
});
