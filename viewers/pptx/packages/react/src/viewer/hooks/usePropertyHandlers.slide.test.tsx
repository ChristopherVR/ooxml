// @vitest-environment happy-dom
import type { PptxSlide } from 'pptx-viewer-core';
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { describe, expect, it, vi } from 'vitest';

import type { PropertyHandlersResult, UsePropertyHandlersInput } from './usePropertyHandlers';
import { usePropertyHandlers } from './usePropertyHandlers';

(globalThis as typeof globalThis & { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT =
	true;

describe('usePropertyHandlers handleUpdateSlide', () => {
	it('drops the loaded picture path when the background picture is removed', async () => {
		let slides = [
			{
				id: 's1',
				elements: [],
				backgroundImage: 'blob:loaded',
				backgroundImagePath: 'ppt/media/image1.png',
			} as unknown as PptxSlide,
		];
		let latest: PropertyHandlersResult | undefined;
		function Harness() {
			latest = usePropertyHandlers({
				slides,
				activeSlideIndex: 0,
				canvasSize: { width: 960, height: 540 },
				ops: {
					updateSlides: (update: (previous: PptxSlide[]) => PptxSlide[]) => {
						slides = update(slides);
					},
				},
				history: { markDirty: vi.fn() },
			} as unknown as UsePropertyHandlersInput);
			return <div />;
		}
		const root = createRoot(document.createElement('div'));
		try {
			await act(async () => root.render(<Harness />));
			act(() => latest!.handleUpdateSlide({ backgroundImage: undefined }));

			expect(slides[0]).not.toHaveProperty('backgroundImagePath');
			expect(slides[0]?.backgroundImage).toBeUndefined();
		} finally {
			await act(async () => root.unmount());
		}
	});
});
