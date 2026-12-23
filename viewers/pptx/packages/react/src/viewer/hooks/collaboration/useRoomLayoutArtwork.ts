import type { RoomLayoutSource } from 'ooxml-ui/pptx';
import { createRoomLayoutArtwork } from 'ooxml-ui/pptx';
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { useCallback, useEffect, useRef, useState } from 'react';
import type { Dispatch, SetStateAction } from 'react';

type TemplateMap = Record<string, PptxElement[]>;

export interface RoomLayoutArtworkInput {
	slides: PptxSlide[];
	templateElementsBySlideId: TemplateMap;
	setSlides: Dispatch<SetStateAction<PptxSlide[]>>;
	/** The open deck's handler, which reads a layout's artwork from the file. */
	handlerRef?: { readonly current: RoomLayoutSource | null };
	/** Change the kept layout and master shapes, without an undo step. */
	updateTemplateElements?: (update: (map: TemplateMap) => TemplateMap) => void;
}

/**
 * `setSlides` for the room's slides: once they are rendered, a slide with a layout that is new here
 * gets that layout's pictures and shapes (`createRoomLayoutArtwork`).
 */
export function useRoomLayoutArtwork(
	input: RoomLayoutArtworkInput,
): Dispatch<SetStateAction<PptxSlide[]>> {
	const latest = useRef(input);
	latest.current = input;
	const [artwork] = useState(() =>
		createRoomLayoutArtwork({
			getHandler: () => latest.current.handlerRef?.current,
			getSlides: () => latest.current.slides,
			getTemplateElements: () => latest.current.templateElementsBySlideId,
			updateTemplateElements: (update) => latest.current.updateTemplateElements?.(update),
		}),
	);
	const { slides, setSlides } = input;
	useEffect(() => artwork.roomChanged(), [artwork, slides]);
	return useCallback(
		(action) => {
			artwork.roomChanging(latest.current.slides);
			setSlides(action);
		},
		[artwork, setSlides],
	);
}
