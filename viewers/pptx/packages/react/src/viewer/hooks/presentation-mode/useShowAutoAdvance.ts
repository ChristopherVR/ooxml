import { showAutoAdvanceState, ShowAutoAdvanceTimer, toggleShowAutoAdvance } from 'ooxml-ui/pptx';
import type { ShowAutoAdvanceState, ShowAutoAdvanceTick } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';
import { useCallback, useEffect, useRef, useState } from 'react';

export interface UseShowAutoAdvanceInput {
	/** A show is running. */
	presenting: boolean;
	/** The slide on screen. */
	slide: PptxSlide | undefined;
	/** False is "Advance slides: Manually". */
	useTimings: boolean | undefined;
	endOfShow: boolean;
	/** A rehearsal records timings instead of playing them, so there is nothing to pause. */
	rehearsing: boolean;
}

export interface UseShowAutoAdvanceResult {
	/** The one pending tick of the show. `useSlideNavigation` schedules it. */
	timer: ShowAutoAdvanceTimer;
	/** Bind what a tick does: the navigation is built after this hook. */
	bindAdvance: (advance: ShowAutoAdvanceTick) => void;
	/** The Pause / Resume command's state, `undefined` when there is nothing to pause. */
	state: ShowAutoAdvanceState | undefined;
	/** Pause a timed slide, or resume a paused show (PowerPoint's `S`). */
	toggle: () => void;
}

/** The running show's timed advance and its Pause / Resume command (shared rules and clock). */
export function useShowAutoAdvance(input: UseShowAutoAdvanceInput): UseShowAutoAdvanceResult {
	const { presenting, slide, useTimings, endOfShow, rehearsing } = input;
	const [paused, setPaused] = useState(false);
	const advanceRef = useRef<ShowAutoAdvanceTick>(() => undefined);
	const [timer] = useState(() => new ShowAutoAdvanceTimer(() => advanceRef.current()));

	const context = { slide, useTimings, endOfShow: endOfShow || rehearsing, paused };
	const contextRef = useRef(context);
	contextRef.current = context;

	// Neither a pending tick nor a pause outlives the show.
	useEffect(() => {
		if (!presenting) {
			return;
		}
		return () => {
			timer.schedule(undefined);
			timer.setPaused(false);
			setPaused(false);
		};
	}, [presenting, timer]);

	const toggle = useCallback(() => {
		const next = toggleShowAutoAdvance(contextRef.current);
		timer.setPaused(next);
		setPaused(next);
	}, [timer]);
	const bindAdvance = useCallback((advance: ShowAutoAdvanceTick) => {
		advanceRef.current = advance;
	}, []);

	return {
		timer,
		bindAdvance,
		state: presenting ? showAutoAdvanceState(context) : undefined,
		toggle,
	};
}
