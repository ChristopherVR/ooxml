import { createTableBorderPen } from 'ooxml-ui/pptx';
import type { RibbonGalleryContext } from 'ooxml-ui/pptx';
import { describe, expect, it, vi } from 'vitest';

import { buildRibbonGalleryContext } from '../../../editor/editing-chrome-sync';
import { createInitialViewerState } from '../../../state/viewer-state';
import { createRibbonGalleryHub } from './gallery-hub';

describe('ribbon gallery hub: Recent Colors and the Draw Borders pen', () => {
	it('rebuilds the galleries when Recent Colors change, not for an equal list', () => {
		const hub = createRibbonGalleryHub(vi.fn());
		const refresh = vi.fn();
		hub.register({ refresh, close: vi.fn() });
		const tablePen = createTableBorderPen();
		const ctx = (recentColors: string[]): RibbonGalleryContext => ({
			element: null,
			recentColors,
			tablePen,
		});
		hub.sync(ctx(['#112233']), true);
		const calls = refresh.mock.calls.length;
		hub.sync(ctx(['#112233']), true);
		expect(refresh).toHaveBeenCalledTimes(calls);
		hub.sync(ctx(['#445566', '#112233']), true);
		expect(refresh).toHaveBeenCalledTimes(calls + 1);
		expect(hub.context().tablePen).toBe(tablePen);
	});

	it('adds the colour and pen extras to the context the editor builds', () => {
		const tablePen = createTableBorderPen();
		const rememberColor = vi.fn();
		const context = buildRibbonGalleryContext(
			createInitialViewerState(),
			undefined,
			null,
			undefined,
			{
				recentColors: ['#3A7BD5'],
				rememberColor,
				tablePen,
			},
		);
		expect(context).toMatchObject({ recentColors: ['#3A7BD5'], rememberColor, tablePen });
	});
});
