import type { PptxAiBridge, PptxAiFocusedTarget } from 'ooxml-ui/pptx/ai/host';
import type { PptxCoreProperties, PptxHandler, PptxTheme } from 'pptx-viewer-core';
import { useCallback, useLayoutEffect } from 'react';
import type { RefObject } from 'react';

import type { EditorHistoryResult } from '../useEditorHistory';
import type { EditorOperationsResult } from '../useEditorOperations';
import type { IOHandlersResult } from '../useIOHandlers';
import type { ViewerState } from '../useViewerState';
import { useAiBridge } from './useAiBridge';

export interface UseViewerAiBridgeInput {
	state: ViewerState;
	history: EditorHistoryResult;
	editorOps: EditorOperationsResult;
	themeHandlers: IOHandlersResult['themeHandlers'];
	activeSlideIndex: number;
	fileName: string | undefined;
	handlerRef: RefObject<PptxHandler | null>;
	/** Changes on every presentation load (and room join) and only then. */
	deckLoad: number;
	/** Focus pinned in the chat; null follows the live selection. */
	pinnedFocus?: PptxAiFocusedTarget[] | null;
	/** Elements picked in the chat's pick mode. */
	pickedFocus?: PptxAiFocusedTarget[] | null;
	onPropertiesChange?: ((updates: Partial<PptxCoreProperties>) => void) | undefined;
	/** Receives the bridge for the handle's `getAiBridge`, which is built before it. */
	bridgeRef: RefObject<PptxAiBridge | null>;
}

/**
 * The AI bridge over the viewer's own state and editing hooks, for `PowerPointViewer` and the
 * building blocks alike. Built unconditionally (cheap, type-only SDK deps): the assistant uses it
 * when the host passes `ai`, and a host's own assistant gets it from the handle.
 */
export function useViewerAiBridge(input: UseViewerAiBridgeInput): PptxAiBridge {
	const { state, history, editorOps, themeHandlers, bridgeRef, onPropertiesChange } = input;

	const applyThemeUpdates = useCallback(
		(updates: Partial<PptxTheme>, previous: PptxTheme | undefined) => {
			if (updates.colorScheme) {
				void themeHandlers.handleUpdateThemeColorScheme(updates.colorScheme, previous?.colorScheme);
			}
			if (updates.fontScheme) {
				void themeHandlers.handleUpdateThemeFontScheme(updates.fontScheme, previous?.fontScheme);
			}
			if (updates.name) {
				void themeHandlers.handleUpdateThemeName(updates.name);
			}
		},
		[themeHandlers],
	);

	const bridge = useAiBridge({
		slides: state.slides,
		activeSlideIndex: input.activeSlideIndex,
		canvasSize: state.canvasSize,
		theme: state.theme,
		fileName: input.fileName,
		selectedElementId: state.selectedElementId,
		selectedElementIds: state.selectedElementIds,
		pinnedFocus: input.pinnedFocus ?? null,
		pickedFocus: input.pickedFocus ?? null,
		handlerRef: input.handlerRef,
		deckLoad: input.deckLoad,
		sections: state.sections,
		customShows: state.customShows,
		setCustomShows: state.setCustomShows,
		presentationProperties: state.presentationProperties,
		customProperties: state.customProperties,
		coreProperties: state.coreProperties,
		appProperties: state.appProperties,
		viewProperties: state.viewProperties,
		tableStyleMap: state.tableStyleMap,
		tableStylesDefaultId: state.tableStylesDefaultId,
		tagCollections: state.tagCollections,
		setCanvasSize: state.setCanvasSize,
		setSections: state.setSections,
		setPresentationProperties: state.setPresentationProperties,
		setCustomProperties: state.setCustomProperties,
		setCoreProperties: (properties) => {
			state.setCoreProperties(properties);
			if (properties) {
				onPropertiesChange?.(properties);
			}
		},
		setAppProperties: state.setAppProperties,
		setViewProperties: state.setViewProperties,
		setTableStyleMap: state.setTableStyleMap,
		setTableStylesDefaultId: state.setTableStylesDefaultId,
		setTagCollections: state.setTagCollections,
		setSlides: state.setSlides,
		setActiveSlideIndex: state.setActiveSlideIndex,
		applySelection: editorOps.ops.applySelection,
		recordSlidesStep: history.recordSlidesCommit,
		markDirty: history.markDirty,
		applyThemeUpdates,
	});
	useLayoutEffect(() => {
		bridgeRef.current = bridge;
	}, [bridge, bridgeRef]);
	return bridge;
}
