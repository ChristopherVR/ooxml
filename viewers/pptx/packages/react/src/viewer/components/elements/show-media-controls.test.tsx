// @vitest-environment happy-dom
/** A running show offers the media control bar when the deck keeps Show Media Controls on. */
import type { MediaPptxElement } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { ElementRenderer } from '../ElementRenderer';
import type { ElementRendererProps } from './element-renderer-types';
import { ShowMediaControlsContext } from './show-media-controls-context';

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	vi.spyOn(HTMLMediaElement.prototype, 'play').mockResolvedValue();
	vi.spyOn(HTMLMediaElement.prototype, 'pause').mockImplementation(() => {});
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
	vi.restoreAllMocks();
});

const video = {
	id: 'v1',
	type: 'media',
	x: 0,
	y: 0,
	width: 100,
	height: 100,
	mediaType: 'video',
	mediaData: 'data:video/mp4;base64,AAAA',
} as MediaPptxElement;

function present(showMediaControls: boolean): HTMLElement | null {
	const props = {
		element: video,
		presenting: true,
		canInteract: false,
		isSelected: true,
		mediaDataUrls: new Map<string, string>(),
		zIndex: 0,
		opacity: 1,
	} as unknown as ElementRendererProps;
	act(() => {
		root.render(
			<ShowMediaControlsContext.Provider value={showMediaControls}>
				<ElementRenderer {...props} />
			</ShowMediaControlsContext.Provider>,
		);
	});
	return container.querySelector<HTMLElement>('[data-pptx-media-bar]');
}

describe('show media controls (React)', () => {
	it('offers the bar in a show, at rest until the pointer is over the clip', () => {
		const bar = present(true);
		expect(bar?.hidden).toBe(true);
		const host = bar!.parentElement!;
		host.getBoundingClientRect = () => ({ left: 0, right: 100, top: 0, bottom: 100 }) as DOMRect;
		act(() => {
			document.dispatchEvent(new MouseEvent('pointermove', { clientX: 50, clientY: 50 }));
		});
		expect(bar?.hidden).toBe(false);
	});

	it('offers none when the deck turns the option off', () => {
		expect(present(false)).toBeNull();
	});
});
