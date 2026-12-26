// @vitest-environment happy-dom
/** Slide Show > Record, from the ribbon to the viewer. */
import React, { act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import {
	SlideShowSection,
	type SlideShowSectionProps,
} from '../components/toolbar/SlideShowSection';
import { NarrationProvider } from './useNarration';

const props = {
	mode: 'edit',
	onSetMode: () => undefined,
	presentationProperties: {},
	onPresentationPropertiesChange: () => undefined,
} as unknown as SlideShowSectionProps;

let host: HTMLDivElement;
let root: Root;
beforeEach(() => {
	host = document.body.appendChild(document.createElement('div'));
	root = createRoot(host);
});
afterEach(() => {
	act(() => root.unmount());
	host.remove();
});

async function record(narration: ((from: string) => void) | undefined, rehearse: () => void) {
	act(() =>
		root.render(
			<NarrationProvider value={narration}>
				<SlideShowSection {...props} onEnterRehearsalMode={rehearse} />
			</NarrationProvider>,
		),
	);
	const command = host.querySelector<HTMLElement & { updateComplete: Promise<boolean> }>(
		'[data-ribbon-control="slideShow.setUp.record"]',
	);
	await command?.updateComplete;
	command?.shadowRoot?.querySelector('button')?.click();
}

it('records from the current slide, and rehearses where the presentation is only read', async () => {
	const narration = vi.fn();
	const rehearse = vi.fn();
	await record(narration, rehearse);
	expect(narration).toHaveBeenCalledExactlyOnceWith('current');
	expect(rehearse).not.toHaveBeenCalled();
	await record(undefined, rehearse);
	expect(narration).toHaveBeenCalledOnce();
	expect(rehearse).toHaveBeenCalledOnce();
});
