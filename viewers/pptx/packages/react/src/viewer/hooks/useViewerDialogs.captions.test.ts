// @vitest-environment happy-dom
import type { PptxPresentationProperties } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';

import { act, renderHook } from '../render.test-support';
import { useViewerDialogs } from './useViewerDialogs';
import type { UseViewerDialogsInput } from './useViewerDialogs';

it('leaves nothing to save after live captions are turned on', () => {
	const markDirty = vi.fn();
	let properties: PptxPresentationProperties = {};
	const input = {
		mode: 'edit',
		slides: [],
		customShows: [],
		containerRef: { current: null },
		canvasSize: { width: 960, height: 540 },
		signatures: undefined,
		history: { markDirty },
		setPresentationProperties(next: (prev: PptxPresentationProperties) => typeof properties) {
			properties = next(properties);
		},
	} as unknown as UseViewerDialogsInput;
	const { result, unmount } = renderHook(useViewerDialogs, input);
	act(() => result.current.handleToggleSubtitles());
	expect(properties.showSubtitles).toBe(true);
	expect(markDirty).not.toHaveBeenCalled();
	unmount();
});
