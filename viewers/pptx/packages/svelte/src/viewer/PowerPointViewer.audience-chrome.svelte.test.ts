import type { PresenterSessionChannel } from 'ooxml-ui/pptx';
import { PptxHandler } from 'pptx-viewer-core';
import { flushSync, mount, unmount } from 'svelte';
import { afterEach, describe, expect, it, vi } from 'vitest';

import PresentationEndScreen from './components/PresentationEndScreen.svelte';
import PowerPointViewer from './PowerPointViewer.svelte';
import type { PowerPointViewerProps } from './types';

/**
 * Issue #1138: an audience display mirrors the presenter. It mounts no show
 * toolbar, touch controls or menu, its root carries the audience class and
 * attribute, and its end screen neither offers nor acts on "click to exit".
 */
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

const cleanups: Array<() => void> = [];
afterEach(() => {
	for (const cleanup of cleanups.splice(0)) {
		cleanup();
	}
	window.location.hash = '';
	document.body.replaceChildren();
	localStorage.clear();
	vi.restoreAllMocks();
});

function mountViewer(props: PowerPointViewerProps): void {
	const target = document.createElement('div');
	document.body.append(target);
	const instance = mount(PowerPointViewer, { target, props });
	cleanups.push(() => void unmount(instance));
	flushSync();
}

describe('audience display chrome', () => {
	it('runs the show without the show toolbar or touch controls (#1138)', async () => {
		window.location.hash = '#pptx-audience&nonce=session-1';
		const deck = await sampleDeck();
		const onload = vi.fn();
		mountViewer({
			presenterSession: { loadDeck: async () => deck, channel: hostChannel() },
			onload,
		});
		await vi.waitFor(() => expect(onload).toHaveBeenCalledOnce(), { timeout: 15000 });
		flushSync();
		const root = document.querySelector('.pptx-svelte-viewer');
		// The audience display is in the show...
		expect(root?.classList.contains('pptx-svelte-fullscreen')).toBeTruthy();
		// ...marked for host styling...
		expect(root?.classList.contains('pptx-audience')).toBeTruthy();
		expect(root?.hasAttribute('data-pptx-audience')).toBeTruthy();
		// ...and draws none of the show's own controls.
		expect(document.querySelector('.pptx-svelte-presentation-touch-controls')).toBeNull();
		expect(document.querySelector('.pptx-svelte-present-wrapper')).toBeNull();
	});

	it('marks no audience on an ordinary viewer', () => {
		mountViewer({});
		const root = document.querySelector('.pptx-svelte-viewer');
		expect(root?.classList.contains('pptx-audience')).toBeFalsy();
		expect(root?.hasAttribute('data-pptx-audience')).toBeFalsy();
	});
});

describe('presentationEndScreen', () => {
	function mountEnd(props: { onexit?: () => void; labelKey?: string }): HTMLButtonElement {
		const target = document.createElement('div');
		document.body.append(target);
		const instance = mount(PresentationEndScreen, { target, props });
		cleanups.push(() => void unmount(instance));
		flushSync();
		return target.querySelector<HTMLButtonElement>('[data-pptx-end-of-show]')!;
	}

	it('offers and runs "click to exit" when it can leave the show', () => {
		const onexit = vi.fn();
		const button = mountEnd({ onexit });
		expect(button.textContent?.trim()).toBe('End of slide show, click to exit.');
		button.click();
		expect(onexit).toHaveBeenCalledOnce();
	});

	it('is an inert caption in an audience display', () => {
		const button = mountEnd({ labelKey: 'pptx.presentation.endOfSlideShowAudience' });
		expect(button.textContent?.trim()).toBe('End of slide show.');
		expect(button.disabled).toBeTruthy();
	});
});
