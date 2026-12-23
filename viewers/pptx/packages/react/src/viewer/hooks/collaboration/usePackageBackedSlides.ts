import { createPackageSlideDisplay } from 'ooxml-ui/pptx';
import type { PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { useEffect, useMemo, useReducer } from 'react';

/** Subscribe the canvas and rail to a paint-only view of the current backing package. */
export function usePackageBackedSlides(
	slides: PptxSlide[],
	handler: Pick<PptxHandler, 'getImageData'> | null,
): PptxSlide[] {
	const display = useMemo(() => (handler ? createPackageSlideDisplay(handler) : null), [handler]);
	const [revision, repaint] = useReducer((value: number) => value + 1, 0);
	useEffect(() => display?.watch(slides, repaint), [display, slides]);
	return useMemo(() => {
		void revision;
		return display?.read(slides) ?? slides;
	}, [display, slides, revision]);
}
