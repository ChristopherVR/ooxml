import { ensureMasterViewPart } from 'ooxml-ui/pptx';
import type { MasterViewTab } from 'pptx-viewer-core';

import type { ViewerState } from './state';

/**
 * The patch that shows a master view tab. A deck without that tab's master gets the default one;
 * opening the view is no edit, so nothing here marks the deck as changed.
 */
export function openMasterTab(state: ViewerState, tab: MasterViewTab): Partial<ViewerState> {
	return {
		...ensureMasterViewPart(state, tab, state.notesCanvasSize),
		masterViewTarget: state.masterViewTarget ?? { masterIndex: 0, layoutIndex: null },
		masterViewTab: tab,
		editTemplateMode: true,
		selectedElementId: null,
		selectedElementIds: [],
	};
}

/**
 * Build the state patch for entering or leaving the dedicated master canvas. With a `tab` other
 * than the open one the view moves there instead of closing.
 */
export function toggleMasterView(
	state: ViewerState,
	tab: MasterViewTab = 'slides',
): Partial<ViewerState> | null {
	if (!state.editable) {
		return null;
	}
	const cleared = { selectedElementId: null, selectedElementIds: [] };
	if (state.masterViewTarget ? state.masterViewTab !== tab : tab !== 'slides') {
		return openMasterTab(state, tab);
	}
	if (state.masterViewTarget) {
		return {
			...cleared,
			masterViewTarget: null,
			masterViewTab: 'slides',
			editTemplateMode: false,
		};
	}
	if (state.slideMasters.length > 0) {
		return {
			...cleared,
			masterViewTarget: { masterIndex: 0, layoutIndex: null },
			masterViewTab: 'slides',
			editTemplateMode: true,
		};
	}
	if (state.notesMaster || state.handoutMaster) {
		return {
			...cleared,
			masterViewTarget: { masterIndex: 0, layoutIndex: null },
			masterViewTab: state.notesMaster ? 'notes' : 'handout',
			editTemplateMode: true,
		};
	}
	return { ...cleared, editTemplateMode: !state.editTemplateMode };
}
