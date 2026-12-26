// @vitest-environment happy-dom
/** Slide Show > Rehearse with Coach, from the ribbon to the viewer. */
import React, { act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';

import {
	SlideShowSection,
	type SlideShowSectionProps,
} from '../components/toolbar/SlideShowSection';
import { CoachProvider } from './useCoach';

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

it('starts what the viewer around the ribbon gives it', async () => {
	const rehearse = vi.fn();
	act(() =>
		root.render(
			<CoachProvider value={rehearse}>
				<SlideShowSection {...props} />
			</CoachProvider>,
		),
	);
	const command = host.querySelector<HTMLElement & { updateComplete: Promise<boolean> }>(
		'[data-ribbon-control="slideShow.setUp.rehearseWithCoach"]',
	);
	await command?.updateComplete;
	command?.shadowRoot?.querySelector('button')?.click();
	expect(rehearse).toHaveBeenCalledOnce();
});
