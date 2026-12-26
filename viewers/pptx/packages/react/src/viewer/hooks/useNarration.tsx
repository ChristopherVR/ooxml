/**
 * Record > From Beginning and From Current Slide: gives the shared controller
 * (`createNarrationController` in `ooxml-ui/pptx`) this viewer, and the ribbon the command.
 */
import { createNarrationController } from 'ooxml-ui/pptx';
import type { NarrationHost, NarrationStart } from 'ooxml-ui/pptx';
import React, { createContext, useContext, useEffect, useRef, useState } from 'react';

type Record = (from: NarrationStart) => void;

export interface UseNarrationInput extends Pick<
	NarrationHost,
	'live' | 'startShow' | 'commitSlides' | 'translate'
> {
	rootRef: React.RefObject<HTMLElement | null>;
	slides: ReturnType<NarrationHost['slides']>;
	canvasSize: ReturnType<NarrationHost['canvasSize']>;
	canEdit: boolean;
	locale: string;
}

const NarrationContext = /* @__PURE__ */ createContext<Record | undefined>(undefined);
export const NarrationProvider = NarrationContext.Provider;

/** What the Record commands do; `otherwise` where no viewer is around the ribbon, or it only reads. */
export const useRecordNarration = (otherwise: (() => void) | undefined): Record => {
	const record = useContext(NarrationContext);
	return (from) => (record ? record(from) : otherwise?.());
};

export function useNarration(input: UseNarrationInput): Record | undefined {
	const latest = useRef(input);
	latest.current = input;
	const [controller] = useState(() =>
		createNarrationController({
			live: input.live,
			root: () => latest.current.rootRef.current,
			slides: () => latest.current.slides,
			canvasSize: () => latest.current.canvasSize,
			canEdit: () => latest.current.canEdit,
			startShow: (from) => latest.current.startShow(from),
			commitSlides: (slides) => latest.current.commitSlides(slides),
			locale: () => latest.current.locale,
			translate: (key) => latest.current.translate(key),
		}),
	);
	useEffect(() => controller.dispose, [controller]);
	return input.canEdit ? controller.start : undefined;
}
