// @vitest-environment happy-dom
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { startsWithDesktopPanels, useViewerUIState } from './useViewerUIState';

function viewport(width: number, height: number, touch: boolean): void {
	vi.stubGlobal('innerWidth', width);
	vi.stubGlobal('innerHeight', height);
	if (touch) {
		vi.stubGlobal('ontouchstart', null);
	}
}

async function initialPanes() {
	let state!: ReturnType<typeof useViewerUIState>;
	function Harness() {
		state = useViewerUIState();
		return null;
	}
	const root = createRoot(document.createElement('div'));
	try {
		await act(async () => root.render(<Harness />));
		return { slides: state.isSlidesPaneOpen, inspector: state.isInspectorPaneOpen };
	} finally {
		await act(async () => root.unmount());
	}
}

describe('initial side panes on a phone', () => {
	afterEach(() => {
		vi.unstubAllGlobals();
	});

	it('opens both panes on a desktop', async () => {
		viewport(1440, 900, false);
		expect(startsWithDesktopPanels()).toBeTruthy();
		await expect(initialPanes()).resolves.toStrictEqual({ slides: true, inspector: true });
	});

	it('keeps both closed on a portrait phone', async () => {
		viewport(412, 839, true);
		await expect(initialPanes()).resolves.toStrictEqual({ slides: false, inspector: false });
	});

	it('keeps both closed on a landscape phone wider than the mobile breakpoint', async () => {
		// The slides pane opened here once, as a full-screen sheet over the Present button,
		// because the default read the width alone.
		viewport(863, 360, true);
		expect(startsWithDesktopPanels()).toBeFalsy();
		await expect(initialPanes()).resolves.toStrictEqual({ slides: false, inspector: false });
	});
});
