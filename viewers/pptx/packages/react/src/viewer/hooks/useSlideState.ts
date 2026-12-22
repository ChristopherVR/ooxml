import type { ProgressiveDeckController } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { useCallback, useRef, useState } from 'react';
import type { SetStateAction } from 'react';

/**
 * Keep the logical deck current before React renders it. An explicit batch
 * must include earlier queued edits even when React 18 leaves their lane
 * pending during flushSync. Rendering and ordinary history tracking still
 * follow React's normal batching. The ref is also used by live text publishing.
 */
export function useSlideState() {
	const [renderedSlides, setRenderedSlides] = useState<PptxSlide[]>([]);
	const slidesRef = useRef(renderedSlides);
	/** The rules of a deck that opened before all of it had parsed; every write obeys them. */
	const progressiveDeckRef = useRef<ProgressiveDeckController | null>(null);
	const setSlides = useCallback((update: SetStateAction<PptxSlide[]>) => {
		const asked = typeof update === 'function' ? update(slidesRef.current) : update;
		const next = progressiveDeckRef.current?.acceptSlides(slidesRef.current, asked) ?? asked;
		slidesRef.current = next;
		setRenderedSlides(next);
	}, []);
	return { slides: renderedSlides, setSlides, slidesRef, progressiveDeckRef };
}
