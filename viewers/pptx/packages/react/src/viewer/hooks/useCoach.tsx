/**
 * Slide Show > Rehearse with Coach: gives the shared controller (`createCoachController` in
 * `ooxml-ui/pptx`) this viewer, and the Slide Show tab the command.
 */
import { createCoachController } from 'ooxml-ui/pptx';
import type { CoachHost } from 'ooxml-ui/pptx';
import React, { createContext, useContext, useEffect, useRef, useState } from 'react';

type Rehearse = () => void;

export interface UseCoachInput extends Pick<CoachHost, 'live' | 'startShow' | 'translate'> {
	rootRef: React.RefObject<HTMLElement | null>;
	slides: ReturnType<CoachHost['slides']>;
	options: ReturnType<CoachHost['options']>;
	locale: string;
}

const CoachContext = /* @__PURE__ */ createContext<Rehearse | undefined>(undefined);
export const CoachProvider = CoachContext.Provider;

/** What the command does; undefined in a ribbon without a viewer. */
export const useRehearseWithCoach = (): Rehearse | undefined => useContext(CoachContext);

export function useCoach(input: UseCoachInput): Rehearse {
	const latest = useRef(input);
	latest.current = input;
	const [controller] = useState(() =>
		createCoachController({
			live: input.live,
			root: () => latest.current.rootRef.current,
			slides: () => latest.current.slides,
			startShow: () => latest.current.startShow(),
			options: () => latest.current.options,
			locale: () => latest.current.locale,
			translate: (key) => latest.current.translate(key),
		}),
	);
	useEffect(() => controller.dispose, [controller]);
	return controller.start;
}
