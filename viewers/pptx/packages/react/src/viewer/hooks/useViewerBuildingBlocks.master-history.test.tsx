// @vitest-environment happy-dom
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, test, vi } from 'vitest';

import type * as EditorHistoryModule from './useEditorHistory';
import { useViewerBuildingBlocks } from './useViewerBuildingBlocks';
import type { ViewerBuildingBlocksResult } from './useViewerBuildingBlocks';

const masterViewOpen = vi.hoisted(() => [] as (boolean | undefined)[]);
vi.mock(import('./useEditorHistory'), async (load) => {
	const original: typeof EditorHistoryModule = await load();
	return {
		...original,
		useEditorHistory: (input) => {
			masterViewOpen.push(input.masterViewOpen);
			return original.useEditorHistory(input);
		},
	};
});
(globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT =
	true;

test('tells the history that a master view is open, so a room turns Undo off there', async () => {
	let latest!: ViewerBuildingBlocksResult;
	function Harness() {
		latest = useViewerBuildingBlocks({ content: null, canEdit: true, autosave: false });
		return null;
	}
	const root = createRoot(document.createElement('div'));
	await act(async () => root.render(<Harness />));
	expect(masterViewOpen.at(-1)).toBe(false);
	await act(async () => latest.toolbarProps.onSetMode('master'));
	expect(masterViewOpen.at(-1)).toBe(true);
	await act(async () => root.unmount());
});
