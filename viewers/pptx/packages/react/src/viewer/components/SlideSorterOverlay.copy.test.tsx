import type { PptxUiSlideClipboardElement } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
// @vitest-environment happy-dom
/**
 * #1135: `capabilities.copy: false` removes the Slide Sorter's "Copy slides to
 * system clipboard" (the shared `pptx-ui-slide-clipboard` copy action).
 */
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import type { SlideSorterOverlayProps } from './slide-sorter/types';

vi.mock(import('../i18n/use-translation'), () => ({
	useTranslation: () => ({ t: (key: string) => key }),
}));

const { SlideSorterOverlay } = await import('./SlideSorterOverlay');

let container: HTMLDivElement;
let root: Root;

beforeEach(() => {
	container = document.createElement('div');
	document.body.appendChild(container);
	root = createRoot(container);
});

afterEach(() => {
	act(() => root.unmount());
	container.remove();
});

const slides: PptxSlide[] = ['a', 'b'].map((id, index) => ({
	id,
	rId: id,
	slideNumber: index + 1,
	elements: [],
}));

function render(overrides: Partial<SlideSorterOverlayProps>): PptxUiSlideClipboardElement {
	act(() =>
		root.render(
			<SlideSorterOverlay
				slides={slides}
				activeSlideIndex={0}
				canvasSize={{ width: 960, height: 540 }}
				canEdit
				sectionGroups={[]}
				onSelectSlide={vi.fn()}
				onMoveSlide={vi.fn()}
				onDeleteSlides={vi.fn()}
				onDuplicateSlides={vi.fn()}
				onPasteSlides={vi.fn()}
				onCopySystemSlides={vi.fn(async () => {})}
				onPasteSystemSlides={vi.fn(async () => {})}
				onToggleHideSlides={vi.fn()}
				onClose={vi.fn()}
				{...overrides}
			/>,
		),
	);
	return container.querySelector('pptx-ui-slide-clipboard') as PptxUiSlideClipboardElement;
}

describe('slideSorterOverlay system clipboard', () => {
	it('offers Copy by default', () => {
		expect(render({}).copyAction).toBeTypeOf('function');
	});

	it('removes Copy when copying is off', () => {
		const control = render({ canCopy: false });
		expect(control.copyAction).toBeUndefined();
		expect(control.pasteAction).toBeTypeOf('function');
	});
});
