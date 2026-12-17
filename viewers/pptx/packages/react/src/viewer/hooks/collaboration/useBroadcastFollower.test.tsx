// @vitest-environment happy-dom
/**
 * A broadcast's viewer follows each move of the presenter through the shared
 * `createBroadcastFollower`: it may look back at another slide in between, and
 * stopping a by-hand follow rejoins the presenter (React used to stay put).
 */
import { act, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it } from 'vitest';

import type { CollaborationContextValue } from './types';
import { useBroadcastFollower } from './useBroadcastFollower';

let latest: { slide: number; set: (index: number) => void } = { slide: 0, set: () => {} };

function Harness({ collab, paused }: { collab: CollaborationContextValue; paused?: boolean }) {
	const [slide, setSlide] = useState(0);
	latest = { slide, set: setSlide };
	useBroadcastFollower({
		collab,
		activeSlideIndex: slide,
		setActiveSlideIndex: setSlide,
		slideCount: 5,
		paused: paused ?? false,
	});
	return null;
}

function collabWithOwnerOn(slide: number, role: 'viewer' | 'collaborator' = 'viewer') {
	return {
		config: { role },
		remoteUsers: [
			{ clientId: 2, role: 'collaborator', activeSlideIndex: 4 },
			{ clientId: 1, role: 'owner', activeSlideIndex: slide },
		],
	} as unknown as CollaborationContextValue;
}

afterEach(() => {
	document.body.replaceChildren();
	globalThis.IS_REACT_ACT_ENVIRONMENT = false;
});

describe('useBroadcastFollower', () => {
	it('follows each move, lets the viewer look back, and rejoins after a by-hand follow', () => {
		globalThis.IS_REACT_ACT_ENVIRONMENT = true;
		const host = document.createElement('div');
		document.body.append(host);
		const root = createRoot(host);
		const render = (collab: CollaborationContextValue, paused = false) =>
			act(() => root.render(<Harness collab={collab} paused={paused} />));

		render(collabWithOwnerOn(2));
		expect(latest.slide).toBe(2);
		act(() => latest.set(0));
		render(collabWithOwnerOn(2));
		expect(latest.slide).toBe(0);
		render(collabWithOwnerOn(3));
		expect(latest.slide).toBe(3);

		render(collabWithOwnerOn(1), true);
		expect(latest.slide).toBe(3);
		render(collabWithOwnerOn(1), false);
		expect(latest.slide).toBe(1);
		act(() => root.unmount());
	});

	it('leaves a collaborator free', () => {
		globalThis.IS_REACT_ACT_ENVIRONMENT = true;
		const host = document.createElement('div');
		document.body.append(host);
		const root = createRoot(host);
		act(() => root.render(<Harness collab={collabWithOwnerOn(3, 'collaborator')} />));
		expect(latest.slide).toBe(0);
		act(() => root.unmount());
	});
});
