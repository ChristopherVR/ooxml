/**
 * The selection an undo step carries (shared `history-selection`). React learns of most edits
 * after the render that shows them, which may already select something else (a paste), so the
 * selection from before the last document change is kept until that change is recorded.
 */
import type { HistorySelection } from 'ooxml-ui/pptx';
import { useCallback, useRef } from 'react';

import { useIsomorphicLayoutEffect } from './useIsomorphicLayoutEffect';

export interface HistorySelectionInput {
	activeSlideIndex: number;
	selectedElementId: string | null;
	selectedElementIds: string[];
	/** The parts of the document an edit replaces, compared by identity. */
	document: readonly unknown[];
}

export interface HistorySelectionReader {
	/** What the render on screen selects. */
	read(): HistorySelection;
	/** What was selected before a document change that is not recorded yet. */
	before(): HistorySelection | undefined;
	/** The rendered changes have been examined. */
	examined(): void;
}

export function useHistorySelection({
	activeSlideIndex,
	selectedElementId,
	selectedElementIds,
	document,
}: HistorySelectionInput): HistorySelectionReader {
	const selection: HistorySelection = {
		slide: activeSlideIndex,
		// One selected element is the primary alone; the list is for several.
		ids: selectedElementIds.length
			? selectedElementIds
			: selectedElementId
				? [selectedElementId]
				: [],
		primary: selectedElementId,
	};
	const current = useRef(selection);
	const shown = useRef(document);
	const pending = useRef<HistorySelection | undefined>(undefined);
	useIsomorphicLayoutEffect(() => {
		if (document.some((part, index) => part !== shown.current[index])) {
			pending.current ??= current.current;
			shown.current = document;
		}
		current.current = selection;
	});
	const read = useCallback(() => current.current, []);
	const before = useCallback(() => {
		const value = pending.current;
		pending.current = undefined;
		return value;
	}, []);
	const examined = useCallback(() => {
		pending.current = undefined;
	}, []);
	return useRef({ read, before, examined }).current;
}
