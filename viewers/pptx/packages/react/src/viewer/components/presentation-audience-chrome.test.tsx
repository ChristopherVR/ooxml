import type { PresenterSessionChannel } from 'ooxml-ui/pptx';
// @vitest-environment happy-dom
/**
 * Issue #1138: an audience display mirrors the presenter. It mounts no show
 * toolbar or touch controls, its root carries the audience class and attribute,
 * and its end screen neither offers nor acts on "click to exit".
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
const { PresentationEndOverlay } = await import('./PresentationEndOverlay');

async function sampleDeck(): Promise<Uint8Array> {
	const { handler, data } = await PptxHandler.create({ initialSlideCount: 2 });
	try {
		return await handler.save(data.slides);
	} finally {
		handler.dispose();
	}
}

function hostChannel(): PresenterSessionChannel {
	return {
		postMessage: vi.fn(),
		addEventListener: vi.fn(),
		removeEventListener: vi.fn(),
		close: vi.fn(),
	};
}

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	globalThis.IS_REACT_ACT_ENVIRONMENT = true;
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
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

describe('audience display chrome (#1138)', () => {
	it('mirrors the show without the show toolbar or touch controls', async () => {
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
		expect(container.querySelector('[data-pptx-presentation-stage]')).not.toBeNull();
		const viewerRoot = container.querySelector('[data-pptx-viewer]');
		expect(viewerRoot?.hasAttribute('data-pptx-audience')).toBeTruthy();
		expect(viewerRoot?.classList.contains('pptx-audience')).toBeTruthy();
		expect(container.querySelector('[aria-label="Next Slide"]')).toBeNull();
		expect(container.querySelector('[aria-label="End Presentation"]')).toBeNull();
	});
});

describe('PresentationEndOverlay', () => {
	it('offers and runs "click to exit" when it can leave the show', async () => {
		const onExit = vi.fn();
		await act(async () => {
			root.render(<PresentationEndOverlay onExit={onExit} />);
		});
		const button = container.querySelector<HTMLButtonElement>('[data-pptx-end-of-show]');
		expect(button?.textContent).toBe('End of slide show, click to exit.');
		act(() => {
			button?.click();
		});
		expect(onExit).toHaveBeenCalledOnce();
	});

	it('is an inert caption in an audience display', async () => {
		await act(async () => {
			root.render(<PresentationEndOverlay labelKey='pptx.presentation.endOfSlideShowAudience' />);
		});
		const button = container.querySelector<HTMLButtonElement>('[data-pptx-end-of-show]');
		expect(button?.textContent).toBe('End of slide show.');
		expect(button?.disabled).toBeTruthy();
	});
});
